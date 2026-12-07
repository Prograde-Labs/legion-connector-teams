import type { ConnectorContext, Tool, ToolContext, ToolResult } from '@legion-collective/core';
import type { IAdaptiveCard } from '@microsoft/teams.cards';
import { MessageActivityInput } from '@microsoft/teams.api';
import {
  accountRequestCard,
  accountRequestStatusCard,
  accountReviewCard,
  readAccountRequestInput,
  readAccountReviewDecision,
} from './account-request-cards.js';
import { matchesAccountReview, sendAccountReview } from './account-request-delivery.js';
import {
  isExpiredAccountRequest,
  isOpenAccountRequest,
  isReviewableAccountRequest,
  type AccountRequest,
  type AccountRequester,
  type AccountReviewDelivery,
} from './account-request-state.js';
import { AccountRequests, type AccountReviewDecision } from './account-requests.js';
import type { BotPool, CardInvokeResponse, TeamsAppLike } from './bot-pool.js';
import type { BotEntry, CollectiveLike } from './directory.js';
import { describeError } from './errors.js';
import { findTeamsActor, readTeamsId } from './identity.js';
import {
  hasUnsupportedChannelType,
  isBotTenant,
  tenantMismatchText,
  type TeamsActivity,
  type TeamsContextLike,
} from './inbound.js';
import type { ResolvedOptions } from './options.js';
import { SerialQueue } from './serialize.js';
import type { StateStore, TeamsState } from './state.js';
import { unsupportedChatText } from './supported-types.js';

export const ACCOUNT_REVIEW_TOOL = 'teams__review_account_request';

/** Let the invoke response land before replacing the card. */
const ACK_SETTLE_MS = 300;

const disabledText = 'Account requests are not enabled for this bot.';
const genericPendingText = 'Your account request is already pending review.';
const invalidReviewText = 'This review card is no longer valid.';
const expiredRequestText = 'This account request is no longer available.';
const deliveryFailureText = 'We could not deliver your request for review.';

export interface AccountRequestActionDeps {
  ctx: ConnectorContext;
  state: TeamsState;
  store: StateStore;
  pool: BotPool;
  options: ResolvedOptions;
  collective: CollectiveLike;
  now?: () => number;
}

export interface AccountRequestActions {
  /** Present only when the feature is active, so inbound falls back to the code text. */
  prompt?: (requester: AccountRequester, suggestedName: string, code: string) => IAdaptiveCard;
  onSubmit(bot: BotEntry, context: TeamsContextLike): Promise<CardInvokeResponse>;
  onRetryDelivery(bot: BotEntry, context: TeamsContextLike): Promise<CardInvokeResponse>;
  onReview(bot: BotEntry, context: TeamsContextLike): Promise<CardInvokeResponse>;
  reviewTool?: Tool;
}

interface VerifiedInvocation {
  requestId: string;
  reviewerId: string;
  decision: AccountReviewDecision;
}

function messageResponse(value: string): CardInvokeResponse {
  return { status: 200, body: { statusCode: 200, type: 'application/vnd.microsoft.activity.message', value } };
}

function cardResponse(card: IAdaptiveCard): CardInvokeResponse {
  return {
    status: 200,
    body: { statusCode: 200, type: 'application/vnd.microsoft.card.adaptive', value: card },
  };
}

function delay(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function actionData(activity: TeamsActivity): Record<string, unknown> {
  const data = activity.value?.action?.data;
  return isRecord(data) ? data : {};
}

function sameOrigin(left: AccountRequester, right: AccountRequester): boolean {
  return left.appId === right.appId && left.conversationId === right.conversationId;
}

/**
 * Channel cards live in a reply thread. The SDK needs the thread conversation
 * id to update the card or post a follow-up into that thread; the bare channel
 * root would miss the card and post at the top level. DMs and group chats use
 * their conversation id directly.
 */
function deliveryTarget(delivery: AccountReviewDelivery): string {
  if (delivery.conversationType !== 'channel') return delivery.conversationId;
  return delivery.threadId ?? delivery.conversationId;
}

function requestStatusText(request: AccountRequest): string {
  switch (request.status) {
    case 'pending':
      return 'Your account request is pending review.';
    case 'reserved':
      return 'Your account request is being approved.';
    case 'creating':
      return 'Your Legion account is being created.';
    case 'created':
      return 'Your Legion account was created and is waiting for pairing.';
    case 'blocked':
      return 'Your account request needs operator attention.';
    case 'approved':
      return 'Account request approved';
    case 'declined':
      return `Account request declined${request.declineReason ? `: ${request.declineReason}` : '.'}`;
    case 'already-paired':
      return 'Account request closed; your Teams identity is already paired.';
  }
}

function requesterStatusCard(request: AccountRequest): IAdaptiveCard {
  return accountRequestStatusCard(requestStatusText(request), canRetryDelivery(request));
}

function canRetryDelivery(request: AccountRequest): boolean {
  return isReviewableAccountRequest(request) && request.reviewDelivery === undefined;
}

function requesterFromActivity(bot: BotEntry, activity: TeamsActivity): AccountRequester | undefined {
  const tenantId = activity.channelData?.tenant?.id?.trim();
  const externalId = readTeamsId(activity.from);
  const conversationId = activity.conversation?.id?.trim();
  if (!tenantId || !externalId || !conversationId) return undefined;
  return { appId: bot.appId, tenantId, externalId, conversationId };
}

function disabledResponse(): CardInvokeResponse {
  return messageResponse(disabledText);
}

export function buildAccountRequestActions(deps: AccountRequestActionDeps): AccountRequestActions {
  const { state, store, collective, ctx, options } = deps;
  const enabled = options.accountRequests !== undefined;
  const service = new AccountRequests({
    state,
    store,
    collective,
    ctx,
    ...(deps.now === undefined ? {} : { now: deps.now }),
  });
  const verifiedInvocations = new WeakMap<object, VerifiedInvocation>();
  const updates = new SerialQueue();

  const appFor = (appId: string, tenantId: string): TeamsAppLike | undefined =>
    deps.pool.getByAppId(appId, tenantId);
  const reviewCard = (request: AccountRequest) => accountReviewCard(request, options.provisionedUserDefaults ?? {});
  const reviewFallbackCard = (request: AccountRequest) => request.status === 'pending'
    ? accountRequestStatusCard('Account request pending review.')
    : reviewCard(request);
  const deliveryFallbackCard = () => accountRequestStatusCard(`${deliveryFailureText} Send a message in this DM for the current status.`);

  function deliveryFailureCard(request: AccountRequest): IAdaptiveCard {
    const current = service.lookup(request.requester);
    if (current?.id !== request.id) return accountRequestStatusCard(expiredRequestText);
    return canRetryDelivery(current)
      ? accountRequestStatusCard(`${deliveryFailureText} Tap Retry delivery.`, true)
      : requesterStatusCard(current);
  }

  async function updateCard(
    app: TeamsAppLike | undefined,
    conversationId: string,
    activityId: string | undefined,
    card: IAdaptiveCard,
    label: string,
    fallback: IAdaptiveCard = card,
  ): Promise<void> {
    if (!app) {
      console.error(`[teams] ${label}: Teams app is not running`);
      return;
    }
    const activity = new MessageActivityInput().addCard('adaptive', card);
    if (activityId) {
      try {
        await app.api.conversations.updateActivity(conversationId, activityId, activity);
        return;
      } catch (error) {
        console.error(`[teams] ${label}: card update failed`, describeError(error));
      }
    }
    try {
      // A follow-up has no recorded review receipt. Keep it informational.
      await app.send(conversationId, new MessageActivityInput().addCard('adaptive', { ...fallback, actions: [] }));
    } catch (error) {
      console.error(`[teams] ${label}: follow-up failed`, describeError(error));
    }
  }

  async function notifyRequester(request: AccountRequest): Promise<void> {
    const { appId, tenantId, conversationId } = request.requester;
    const app = appFor(appId, tenantId);
    if (!app) {
      console.error(`[teams] Account request ${request.id}: requester app is not running`);
      return;
    }
    try {
      await app.send(conversationId, new MessageActivityInput().addCard('adaptive', requesterStatusCard(request)));
    } catch (error) {
      console.error(`[teams] Account request ${request.id}: requester notification failed`, describeError(error));
    }
  }

  function prompt(requester: AccountRequester, suggestedName: string, code: string): IAdaptiveCard {
    try {
      const existing = service.lookup(requester);
      if (existing) {
        return sameOrigin(existing.requester, requester)
          ? requesterStatusCard(existing)
          : accountRequestStatusCard(genericPendingText);
      }
    } catch (error) {
      console.error('[teams] Account request lookup failed', describeError(error));
    }
    return accountRequestCard(suggestedName, code);
  }

  function personalCheck(bot: BotEntry, activity: TeamsActivity): string | undefined {
    if (!isBotTenant(bot, activity)) return tenantMismatchText;
    if (activity.conversation?.conversationType !== 'personal') {
      return 'Account requests are only available in personal chats.';
    }
    return undefined;
  }

  function reviewCheck(bot: BotEntry, activity: TeamsActivity): string | undefined {
    if (!isBotTenant(bot, activity)) return tenantMismatchText;
    const conversationType = activity.conversation?.conversationType;
    if (
      conversationType !== 'personal' &&
      !(conversationType === 'groupChat' && options.groupChats) &&
      !(conversationType === 'channel' && options.channels)
    ) {
      return unsupportedChatText(options);
    }
    if (conversationType === 'channel' && hasUnsupportedChannelType(activity)) {
      return 'Only standard channels are supported.';
    }
    return undefined;
  }

  async function onSubmit(bot: BotEntry, context: TeamsContextLike): Promise<CardInvokeResponse> {
    if (!enabled) return disabledResponse();
    const activity = context.activity;
    const personalError = personalCheck(bot, activity);
    if (personalError) return messageResponse(personalError);
    const requester = requesterFromActivity(bot, activity);
    if (!requester) return messageResponse('Unable to read your Teams identity.');

    const existing = service.lookup(requester);
    if (existing && !sameOrigin(existing.requester, requester)) {
      return cardResponse(accountRequestStatusCard(genericPendingText));
    }
    if (findTeamsActor(collective, requester.externalId)) {
      return cardResponse(existing
        ? requesterStatusCard(existing)
        : accountRequestStatusCard('You are already paired with Legion.'));
    }
    if (existing && existing.status !== 'pending') return cardResponse(requesterStatusCard(existing));
    if (existing?.reviewDelivery) return cardResponse(requesterStatusCard(existing));

    let input: { name: string; note?: string };
    try {
      input = readAccountRequestInput(actionData(activity));
    } catch {
      return messageResponse('Check the submitted account request fields and try again.');
    }

    let request: AccountRequest;
    try {
      request = await service.submit(requester, input);
    } catch {
      return messageResponse('Could not submit the account request.');
    }
    if (!sameOrigin(request.requester, requester)) {
      return cardResponse(accountRequestStatusCard(genericPendingText));
    }
    if (request.status !== 'pending') return cardResponse(requesterStatusCard(request));
    if (request.reviewDelivery) return cardResponse(requesterStatusCard(request));

    const app = appFor(request.requester.appId, request.requester.tenantId);
    const cardActivityId = activity.replyToId;
    void (async () => {
      await delay(ACK_SETTLE_MS);
      try {
        const delivered = await service.deliverReview(
          request.id,
          (current) => sendAccountReview(deps, current),
        );
        await updateCard(
          app, delivered.requester.conversationId, cardActivityId,
          requesterStatusCard(delivered), 'account request delivery',
        );
      } catch (error) {
        console.error(`[teams] Account request ${request.id}: review delivery failed`, describeError(error));
        await updateCard(
          app, request.requester.conversationId, cardActivityId,
          deliveryFailureCard(request), 'account request delivery failure', deliveryFallbackCard(),
        );
      }
    })();

    return cardResponse(accountRequestStatusCard('Submitting your account request…'));
  }

  async function onRetryDelivery(bot: BotEntry, context: TeamsContextLike): Promise<CardInvokeResponse> {
    if (!enabled) return disabledResponse();
    const activity = context.activity;
    const personalError = personalCheck(bot, activity);
    if (personalError) return messageResponse(personalError);
    const requester = requesterFromActivity(bot, activity);
    if (!requester) return messageResponse('Unable to read your Teams identity.');

    const request = service.lookup(requester);
    if (!request) {
      return cardResponse(accountRequestStatusCard(
        findTeamsActor(collective, requester.externalId)
          ? 'You are already paired with Legion.'
          : 'No account request was found for this conversation.',
      ));
    }
    if (!sameOrigin(request.requester, requester)) {
      return cardResponse(accountRequestStatusCard(genericPendingText));
    }
    if (!canRetryDelivery(request)) {
      return cardResponse(requesterStatusCard(request));
    }

    const app = appFor(request.requester.appId, request.requester.tenantId);
    const cardActivityId = activity.replyToId;
    void (async () => {
      await delay(ACK_SETTLE_MS);
      try {
        const delivered = await service.deliverReview(
          request.id,
          (current) => sendAccountReview(deps, current),
        );
        await updateCard(
          app, delivered.requester.conversationId, cardActivityId,
          requesterStatusCard(delivered), 'account request delivery retry',
        );
      } catch (error) {
        console.error(`[teams] Account request ${request.id}: review delivery retry failed`, describeError(error));
        await updateCard(
          app, request.requester.conversationId, cardActivityId,
          deliveryFailureCard(request), 'account request delivery retry failure', deliveryFallbackCard(),
        );
      }
    })();

    return cardResponse(accountRequestStatusCard('Retrying account request delivery…'));
  }

  async function onReview(bot: BotEntry, context: TeamsContextLike): Promise<CardInvokeResponse> {
    if (!enabled) return disabledResponse();
    const activity = context.activity;
    const reviewError = reviewCheck(bot, activity);
    if (reviewError) return messageResponse(reviewError);
    const aadObjectId = readTeamsId(activity.from);
    if (!aadObjectId) return messageResponse('Not registered.');
    const participant = findTeamsActor(collective, aadObjectId);
    // Only a real paired human can act; a group, channel, fallback user, or
    // bot owner identity is never accepted as the reviewer.
    if (participant?.type !== 'user' || (participant.status ?? 'active') !== 'active') {
      return messageResponse('Not registered.');
    }
    const reviewerId = participant.id;

    const data = actionData(activity);
    const requestId = typeof data.requestId === 'string' ? data.requestId.trim() : '';
    if (!requestId) return messageResponse('Missing account request.');
    const rawDecision = data.decision;
    if (rawDecision !== 'approve' && rawDecision !== 'decline') {
      return messageResponse('Invalid review action.');
    }

    const request = Object.hasOwn(state.accountRequests, requestId)
      ? state.accountRequests[requestId]
      : undefined;
    if (!request || isExpiredAccountRequest(request, Date.now(), collective)) {
      return messageResponse(expiredRequestText);
    }
    const delivery = request.reviewDelivery;
    if (!delivery || !matchesAccountReview(delivery, bot, activity)) {
      return messageResponse(invalidReviewText);
    }
    if (!isOpenAccountRequest(request)) {
      return cardResponse(reviewCard(request));
    }
    if (request.status === 'blocked') {
      return messageResponse('This account request is blocked and needs operator attention.');
    }

    let decision: AccountReviewDecision;
    try {
      if (rawDecision === 'approve' && Buffer.byteLength(JSON.stringify(data), 'utf8') > options.maxCardBytes) {
        return messageResponse('Check the review fields and try again.');
      }
      if (request.status !== 'pending') {
        // Retries after creation use the saved reservation, never card inputs.
        if (rawDecision !== 'approve' || !request.creation) {
          return messageResponse('This account request can only retry pairing.');
        }
        decision = {
          action: 'approve',
          name: request.creation.name,
          settings: request.creation.settings,
        };
      } else {
        decision = readAccountReviewDecision(data);
      }
    } catch {
      return messageResponse('Check the review fields and try again.');
    }

    const args = { requestId: request.id, action: decision.action };
    const app = appFor(delivery.appId, delivery.tenantId);
    const targetConversationId = deliveryTarget(delivery);
    const updateKey = `${delivery.appId}:${delivery.conversationId}:${delivery.activityId}`;

    void updates.run(updateKey, async () => {
      // The preceding update can wait on Teams I/O while this sender's pairing changes.
      const actor = findTeamsActor(collective, aadObjectId);
      if (actor?.id !== reviewerId || actor.type !== 'user' || (actor.status ?? 'active') !== 'active') return;
      if (state.accountRequests[request.id]?.reviewDelivery !== delivery) return;

      let result: ToolResult;
      verifiedInvocations.set(args, {
        requestId: request.id,
        reviewerId,
        decision,
      });
      try {
        const call = await ctx.callTool(reviewerId, ACCOUNT_REVIEW_TOOL, args, {
          conversationId: '',
        });
        result = call.result;
      } catch (error) {
        result = { status: 'error', error: describeError(error) };
      } finally {
        verifiedInvocations.delete(args);
      }

      // Always repaint from durable state so an older failed click cannot
      // restore a form after a later successful decision.
      const current = Object.hasOwn(state.accountRequests, request.id)
        ? state.accountRequests[request.id]
        : undefined;
      if (!current || current.reviewDelivery !== delivery) {
        console.error(`[teams] Account request ${request.id}: review receipt changed before completion`);
        return;
      }

      if (result.status === 'success') {
        const changed = (result.data as { changed?: unknown } | undefined)?.changed === true;
        await delay(ACK_SETTLE_MS);
        await updateCard(
          app, targetConversationId, delivery.activityId,
          reviewCard(current), 'account review',
        );
        if (changed) await notifyRequester(current);
        return;
      }

      console.error(
        `[teams] Account request ${request.id}: review failed`,
        describeError(result.error ?? result.status),
      );
      await delay(ACK_SETTLE_MS);
      // Keep the existing card actionable; never echo the core error or the
      // reviewer's submitted values into a shared conversation.
      await updateCard(
        app, targetConversationId, delivery.activityId,
        reviewCard(current), 'account review failure',
        reviewFallbackCard(current),
      );
    });

    return messageResponse(
      request.status !== 'pending'
        ? 'Retrying account pairing…'
        : 'Reviewing account request…',
    );
  }

  const reviewTool: Tool = {
    name: ACCOUNT_REVIEW_TOOL,
    description:
      'Record an approve or decline decision for a Teams account request. ' +
      'Only valid from a verified Teams review card.',
    parameters: {
      type: 'object',
      properties: {
        requestId: { type: 'string', description: 'Account request id from the review card' },
        action: {
          type: 'string', enum: ['approve', 'decline'],
          description: 'Decision recorded by the reviewer',
        },
      },
      required: ['requestId', 'action'],
    },
    async execute(args: unknown, context: ToolContext): Promise<ToolResult> {
      const record = isRecord(args) ? args : undefined;
      const verified = record ? verifiedInvocations.get(record) : undefined;
      if (
        !record || !verified || record.requestId !== verified.requestId ||
        record.action !== verified.decision.action || context.participant?.id !== verified.reviewerId
      ) {
        return {
          status: 'error',
          error: 'Account review must be invoked from a verified Teams review card.',
        };
      }
      // Consume the entry before any work so a replay cannot reuse it.
      verifiedInvocations.delete(record);
      try {
        const { request, changed } = await service.decide(
          verified.requestId, verified.reviewerId, verified.decision,
        );
        return {
          status: 'success',
          data: { requestId: request.id, status: request.status, changed },
        };
      } catch (error) {
        return { status: 'error', error: error instanceof Error ? error.message : String(error) };
      }
    },
  };

  return {
    ...(enabled ? { prompt } : {}),
    onSubmit,
    onRetryDelivery,
    onReview,
    ...(enabled ? { reviewTool } : {}),
  };
}
