// src/connector.ts
import type {
  AnyTool,
  Connector,
  ConnectorContext,
  ConnectorRuntimeDeps,
  DeliveryOutcome,
  ToolResult,
} from '@legion-collective/core';
import { MessageActivityInput } from '@microsoft/teams.api';
import type { IAdaptiveCard } from '@microsoft/teams.cards';
import { handleApprovalAction, sendResumed, type ResumedItem } from './approvals.js';
import {
  buildAccountRequestActions,
  type AccountRequestActions,
} from './account-request-actions.js';
import { BotPool, defaultAppFactory, type CardInvokeResponse, type TeamsAppFactory } from './bot-pool.js';
import {
  bindConversation,
  conversationCard,
  conversationErrorCard,
  listConversations,
  switchedCard,
} from './conversations.js';
import { buildDirectory, type BotEntry } from './directory.js';
import { describeError } from './errors.js';
import {
  findGroupActor,
  findTeamsActor,
  readTeamsId,
  resolveChatParticipant,
} from './identity.js';
import {
  handleInbound,
  hasUnsupportedChannelType,
  isBotTenant,
  tenantMismatchText,
  threadConversationId,
  type TeamsContextLike,
} from './inbound.js';
import { deliverMessage } from './outbound.js';
import { buildResultCard } from './result-card.js';
import { decidedApprovalCard, runningCard, type ApprovalRequest } from './render.js';
import { resolveOptions, type ResolvedOptions, type TeamsConnectorOptions } from './options.js';
import { SerialQueue } from './serialize.js';
import { StateStore, type ConversationType, type TeamsState } from './state.js';
import { unsupportedChatText } from './supported-types.js';
import { buildTeamsTools } from './tools.js';

function messageResponse(value: string): CardInvokeResponse {
  return { status: 200, body: { statusCode: 200, type: 'application/vnd.microsoft.activity.message', value } };
}

function cardResponse(card: IAdaptiveCard): CardInvokeResponse {
  return {
    status: 200,
    body: { statusCode: 200, type: 'application/vnd.microsoft.card.adaptive', value: card },
  };
}

/** Let the invoke response (running-card ack) land before replacing the card. */
const ACK_SETTLE_MS = 300;

/** Longest tool name accepted from an untrusted card action payload. */
const MAX_TOOL_NAME = 128;

/** Longest conversation id or key accepted from an untrusted card payload. */
const MAX_CONVERSATION_VALUE = 256;

function delay(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

export class TeamsConnector implements Connector {
  readonly name = 'teams';
  private ctx?: ConnectorContext;
  private store?: StateStore;
  private state?: TeamsState;
  private pool?: BotPool;
  private accountActions?: AccountRequestActions;
  private rescan?: NodeJS.Timeout;
  private stopping = false;
  private inFlight?: Promise<void>;
  private readonly options: ResolvedOptions;
  private readonly queue = new SerialQueue();

  constructor(
    options: TeamsConnectorOptions,
    private readonly deps: ConnectorRuntimeDeps,
    private readonly appFactory: TeamsAppFactory = defaultAppFactory,
  ) {
    this.options = resolveOptions(options);
  }

  canDeliver(participantId: string): boolean {
    const participant = this.deps.collective.get(participantId);
    if (participant?.identities?.some(
      (identity) =>
        identity.connector === 'teams' ||
        identity.connector === 'teams-group' ||
        (identity.connector === 'teams-channel' && this.options.channels),
    )) return true;
    return this.options.fallbackUserId === participantId;
  }

  async start(ctx: ConnectorContext): Promise<void> {
    if (!this.deps.secrets) {
      throw new Error('Teams connector requires LEGION_SECRETS_KEY (deps.secrets)');
    }
    if (this.options.unknownUserPolicy === 'fallback' && !this.options.fallbackUserId) {
      throw new Error('unknownUserPolicy "fallback" requires fallbackUserId');
    }

    this.stopping = false;
    this.ctx = ctx;
    this.store = new StateStore(this.options.stateDir);
    this.state = await this.store.load();

    const directory = await buildDirectory(this.deps.collective, this.deps.secrets);
    for (const warning of directory.warnings) console.warn(`[teams] ${warning}`);

    this.pool = new BotPool(this.options, this.appFactory, {
      onMessage: (bot, context) => this.onMessage(bot, context),
      onInstall: (bot, context) => this.onInstall(bot, context),
      onConversationUpdate: (bot, context) => this.onInstall(bot, context),
      onApproval: (bot, context, decision) => this.onApproval(bot, context, decision),
      onToolAction: (bot, context) => this.onToolAction(bot, context),
      onConversationAction: (bot, context) => this.onConversationAction(bot, context),
      onAccountRequest: (bot, context) => this.onAccountRequest(bot, context),
      onAccountRequestRetry: (bot, context) => this.onAccountRequestRetry(bot, context),
      onAccountReview: (bot, context) => this.onAccountReview(bot, context),
    });
    this.accountActions = buildAccountRequestActions({
      ctx,
      state: this.state,
      store: this.store,
      pool: this.pool,
      options: this.options,
      collective: this.deps.collective,
    });
    await this.pool.start(directory.bots);

    this.rescan = setInterval(() => void this.rebuild(), this.options.rescanIntervalMs);
    this.rescan.unref?.();
  }

  private async rebuild(): Promise<void> {
    if (this.stopping || this.inFlight || !this.deps.secrets) return;
    this.inFlight = buildDirectory(this.deps.collective, this.deps.secrets)
      .then(async (directory) => {
        if (this.stopping) return;
        for (const warning of directory.warnings) console.warn(`[teams] ${warning}`);
        await this.pool?.reconcile(directory.bots);
      })
      .catch((error) => console.error(`[teams] rebuild failed: ${describeError(error)}`))
      .finally(() => { this.inFlight = undefined; });
    await this.inFlight;
  }

  private queueKeyFor(bot: BotEntry, activity: TeamsContextLike['activity']): string {
    if (activity.conversation?.conversationType === 'groupChat') {
      return `${bot.appId}:${activity.conversation?.id || 'unknown'}`;
    }
    if (activity.conversation?.conversationType === 'channel') {
      return `${bot.appId}:${threadConversationId(activity) || activity.conversation?.id || 'unknown'}`;
    }
    return `${bot.appId}:${readTeamsId(activity.from) || 'unknown'}`;
  }

  private async onMessage(bot: BotEntry, context: TeamsContextLike): Promise<void> {
    const { ctx, state, store } = this;
    if (!ctx || !state || !store) return;
    const key = this.queueKeyFor(bot, context.activity);
    await this.queue.run(key, () => handleInbound(
      {
        bot,
        ctx,
        collective: this.deps.collective,
        state,
        stateStore: store,
        options: this.options,
        ...(this.accountActions?.prompt === undefined
          ? {}
          : { accountRequestPrompt: this.accountActions.prompt }),
      },
      context,
    ));
  }

  private async onInstall(bot: BotEntry, context: TeamsContextLike): Promise<void> {
    if (!this.state || !this.store) return;
    const activity = context.activity;
    if (!isBotTenant(bot, activity)) return;
    if (activity.conversation?.conversationType !== 'personal' || !activity.conversation.id?.trim()) return;
    const aadObjectId = readTeamsId(activity.from);
    if (!aadObjectId) return;
    const participant = findTeamsActor(this.deps.collective, aadObjectId);
    if (!participant) return;
    this.state.conversations[`${bot.appId}:${participant.id}`] = {
      conversationId: activity.conversation.id,
      conversationType: 'personal',
      externalId: aadObjectId,
      tenantId: activity.channelData?.tenant?.id,
      serviceUrl: activity.serviceUrl,
      displayName: activity.from?.name,
      updatedAt: new Date().toISOString(),
    };
    await this.store.save(this.state);
  }

  private async onApproval(
    bot: BotEntry,
    context: TeamsContextLike,
    decision: 'approve' | 'reject',
  ): Promise<CardInvokeResponse> {
    if (!this.ctx) return messageResponse('This bot is not available.');
    if (!isBotTenant(bot, context.activity)) return messageResponse(tenantMismatchText);
    const conversationType = context.activity.conversation?.conversationType;
    if (
      conversationType !== 'personal' &&
      !(conversationType === 'groupChat' && this.options.groupChats) &&
      !(conversationType === 'channel' && this.options.channels)
    ) {
      return messageResponse(unsupportedChatText(this.options));
    }
    if (conversationType === 'channel' && hasUnsupportedChannelType(context.activity)) {
      return messageResponse('Only standard channels are supported.');
    }
    const mentionConversationType: ConversationType | undefined =
      conversationType === 'personal' ||
      conversationType === 'groupChat' ||
      conversationType === 'channel'
        ? conversationType
        : undefined;
    const aadObjectId = readTeamsId(context.activity.from);
    const participant = aadObjectId ? findTeamsActor(this.deps.collective, aadObjectId) : undefined;
    if (!participant) return messageResponse('Not registered.');
    const deciderName = participant.name ?? context.activity.from?.name ?? participant.id;
    const actionData = (context.activity.value?.action?.data ?? {}) as {
      approvalId?: string;
      tool?: string;
      argsText?: string;
      requesterId?: string;
      reason?: string;
    };
    const approvalId = actionData.approvalId;
    if (typeof approvalId !== 'string' || !approvalId.trim()) return messageResponse('Missing approval id.');
    // Card input values are merged into the action data for Action.Execute.
    // Only a rejection carries a reason; ignore anything typed before approving.
    const reason =
      decision === 'reject' && typeof actionData.reason === 'string'
        ? actionData.reason.trim() || undefined
        : undefined;

    // Ack the decision immediately. `approval_response` resumes the agent turn
    // before it returns, which can take several seconds; waiting for it here
    // leaves the Teams client spinning on the pressed button.
    const optimistic = decision === 'approve' ? 'approved' : 'rejected';
    const ctx = this.ctx;
    const app = this.pool?.getByAppId(bot.appId);
    const teamsConversationId = context.activity.conversation?.id;
    const cardActivityId = context.activity.replyToId;
    const send = (activity: MessageActivityInput) => context.send(activity);
    const aiLabel = this.options.aiLabel;

    void (async () => {
      let card: IAdaptiveCard | undefined;
      try {
        const result = await handleApprovalAction({
          ctx,
          userId: participant.id,
          decision,
          approvalId,
          message: reason,
        });
        if (result.status !== 'success') {
          card = decidedApprovalCard({
            tool: actionData.tool,
            argsText: actionData.argsText,
            requesterId: actionData.requesterId,
            outcome: 'error',
            message: `Approval failed: ${result.error ?? result.status}`,
          });
        } else {
          const results = (result.data as {
            results?: Array<{ approvalId?: string; outcome?: string }>;
          } | undefined)?.results;
          const outcome =
            results?.find((entry) => entry.approvalId === approvalId)?.outcome ??
            results?.[0]?.outcome;
          const decided =
            outcome === 'approve'
              ? 'approved'
              : outcome === 'reject'
                ? 'rejected'
                : outcome === 'resume_pending' ||
                    outcome === 'resume_deferred' ||
                    outcome === 'acknowledged' ||
                    outcome === 'already_acknowledged'
                  ? decision === 'approve'
                    ? 'approved'
                    : 'rejected'
                  : undefined;
          if (!decided) {
            card = decidedApprovalCard({
              tool: actionData.tool,
              argsText: actionData.argsText,
              requesterId: actionData.requesterId,
              outcome: 'error',
              message: `Approval failed: ${outcome ?? 'unknown outcome'}`,
            });
          } else if (decided !== optimistic) {
            // The recorded decision differs from the optimistic card the user
            // already sees; correct it in place.
            card = decidedApprovalCard({
              tool: actionData.tool,
              argsText: actionData.argsText,
              requesterId: actionData.requesterId,
              outcome: decided,
              ...(reason === undefined ? {} : { message: reason }),
              decidedBy: deciderName,
            });
          }
          const resumed = (result.data as { resumed?: ResumedItem[] } | undefined)?.resumed;
          if (resumed?.length) {
            try {
              await sendResumed(resumed, send, aiLabel, {
                collective: this.deps.collective,
                conversationType: mentionConversationType,
              });
            } catch (error) {
              console.error('Teams resumed delivery failed', describeError(error));
            }
          }
        }
      } catch (error) {
        card = decidedApprovalCard({
          tool: actionData.tool,
          argsText: actionData.argsText,
          requesterId: actionData.requesterId,
          outcome: 'error',
          message: `Approval failed: ${describeError(error)}`,
        });
      }

      if (!card) return;
      const activity = new MessageActivityInput().addCard('adaptive', card);
      // Teams applies the invoke response after the handler returns; updating
      // immediately can race ahead of it.
      await delay(ACK_SETTLE_MS);
      try {
        if (cardActivityId && teamsConversationId && app) {
          await app.api.conversations.updateActivity(
            teamsConversationId,
            cardActivityId,
            activity,
          );
        } else {
          await send(activity);
        }
      } catch (error) {
        console.error('Teams approval card update failed', describeError(error));
        try {
          await send(activity);
        } catch (sendError) {
          console.error('Teams approval card follow-up failed', describeError(sendError));
        }
      }
    })();

    return cardResponse(
      decidedApprovalCard({
        tool: actionData.tool,
        argsText: actionData.argsText,
        requesterId: actionData.requesterId,
        outcome: optimistic,
        ...(reason === undefined ? {} : { message: reason }),
        decidedBy: deciderName,
      }),
    );
  }

  private async onToolAction(
    bot: BotEntry,
    context: TeamsContextLike,
  ): Promise<CardInvokeResponse> {
    if (!this.ctx || !this.state || !this.pool) {
      return messageResponse('This bot is not available.');
    }
    if (!isBotTenant(bot, context.activity)) return messageResponse(tenantMismatchText);
    const conversationType = context.activity.conversation?.conversationType;
    if (
      conversationType !== 'personal' &&
      !(conversationType === 'groupChat' && this.options.groupChats) &&
      !(conversationType === 'channel' && this.options.channels)
    ) {
      return messageResponse(unsupportedChatText(this.options));
    }
    if (conversationType === 'channel' && hasUnsupportedChannelType(context.activity)) {
      return messageResponse('Only standard channels are supported.');
    }
    const aadObjectId = readTeamsId(context.activity.from);
    const participant = aadObjectId ? findTeamsActor(this.deps.collective, aadObjectId) : undefined;
    if (!participant) return messageResponse('Not registered.');

    const data = (context.activity.value?.action?.data ?? {}) as {
      tool?: unknown;
      args?: unknown;
      resultCard?: unknown;
    };
    const tool = typeof data.tool === 'string' ? data.tool.trim() : '';
    if (!tool) return messageResponse('Missing tool.');
    if (tool.length > MAX_TOOL_NAME) return messageResponse('Invalid tool.');
    if (
      data.args !== undefined &&
      (typeof data.args !== 'object' || data.args === null || Array.isArray(data.args))
    ) {
      return messageResponse('Invalid args.');
    }

    const teamsConversationId = context.activity.conversation?.id;
    if (!teamsConversationId) return messageResponse('Missing conversation.');
    // Channel cards must target and read the same thread key that inbound writes.
    const channelThreadId = conversationType === 'channel'
      ? threadConversationId(context.activity)
      : undefined;
    if (conversationType === 'channel' && !channelThreadId) {
      return messageResponse('Unable to read the channel conversation.');
    }
    const targetConversationId = channelThreadId ?? teamsConversationId;
    const cardActivityId = context.activity.replyToId;
    const app = this.pool.getByAppId(bot.appId);
    if (!app) return messageResponse('Teams app is not running.');

    // Mirror the keys written by inbound/outbound so the clicker continues in
    // the same Legion conversation as their messages.
    let conversationKey: string | undefined;
    if (conversationType === 'groupChat') {
      const group = findGroupActor(this.deps.collective, teamsConversationId);
      conversationKey = group ? `${bot.appId}:${group.id}:${teamsConversationId}` : undefined;
    } else if (conversationType === 'channel') {
      const channelId = context.activity.channelData?.channel?.id?.trim();
      const resolved = resolveChatParticipant({
        collective: this.deps.collective,
        appId: bot.appId,
        aadObjectId,
        conversationId: channelThreadId,
        isGroup: false,
        isChannel: true,
        channelId,
        options: this.options,
      });
      conversationKey = resolved?.key;
    } else {
      conversationKey = `${bot.appId}:${participant.id}`;
    }
    const legionConversationId = conversationKey === undefined
      ? undefined
      : this.state.legionConversations[conversationKey];
    const clicker = { id: participant.id, name: participant.name };
    const args = data.args;
    const resultTemplate = data.resultCard;
    const ctx = this.ctx;
    const maxCardBytes = this.options.maxCardBytes;

    void (async () => {
      try {
        let result: ToolResult;
        try {
          const call = await ctx.callTool(
            participant.id,
            tool,
            args ?? {},
            { conversationId: legionConversationId ?? '' },
          );
          result = call.result;
        } catch (error) {
          result = { status: 'error', error: describeError(error) };
        }

        const card = buildResultCard(
          resultTemplate,
          {
            status: result.status,
            data: result.data,
            error: result.error,
            message: result.message,
            tool,
            args,
            clicker,
          },
          maxCardBytes,
        );

        const activity = new MessageActivityInput().addCard('adaptive', card);
        // Teams applies the ack card after the invoke response returns; updating
        // immediately can race ahead of it, leaving the card stuck on "Running…".
        await delay(ACK_SETTLE_MS);
        if (cardActivityId) {
          try {
            await app.api.conversations.updateActivity(targetConversationId, cardActivityId, activity);
          } catch (error) {
            // Surface the result as a follow-up when the in-place update fails.
            console.error('Teams card update failed', describeError(error));
            await app.send(targetConversationId, activity);
          }
        } else {
          await app.send(targetConversationId, activity);
        }
      } catch (error) {
        // Rendering or delivery failures are logged; the ack already went out.
        console.error('Teams card action result failed', describeError(error));
      }
    })();

    return cardResponse(runningCard(tool));
  }

  private async onConversationAction(
    bot: BotEntry,
    context: TeamsContextLike,
  ): Promise<CardInvokeResponse> {
    if (!this.ctx || !this.state || !this.store || !this.pool) {
      return messageResponse('This bot is not available.');
    }
    if (!isBotTenant(bot, context.activity)) return messageResponse(tenantMismatchText);
    const conversationType = context.activity.conversation?.conversationType;
    if (
      conversationType !== 'personal' &&
      !(conversationType === 'groupChat' && this.options.groupChats) &&
      !(conversationType === 'channel' && this.options.channels)
    ) {
      return messageResponse(unsupportedChatText(this.options));
    }

    const isGroup = conversationType === 'groupChat';
    const isChannel = conversationType === 'channel';
    if (isChannel && hasUnsupportedChannelType(context.activity)) {
      return messageResponse('Only standard channels are supported.');
    }
    const aadObjectId = readTeamsId(context.activity.from);
    // A switch clicker must be a registered human even though listing and
    // binding happen as the channel participant.
    if (isChannel) {
      const clicker = aadObjectId ? findTeamsActor(this.deps.collective, aadObjectId) : undefined;
      if (!clicker) return messageResponse('Not registered.');
    }
    const teamsConversationId = context.activity.conversation?.id?.trim();
    // Channel actions share the thread key inbound writes for the same message.
    const channelThreadId = isChannel ? threadConversationId(context.activity) : undefined;
    if (isChannel && !channelThreadId) {
      return messageResponse('Unable to read the channel conversation.');
    }
    const targetConversationId = isChannel ? channelThreadId : teamsConversationId;
    const channelId = isChannel ? context.activity.channelData?.channel?.id?.trim() : undefined;
    const participant = resolveChatParticipant({
      collective: this.deps.collective,
      appId: bot.appId,
      aadObjectId,
      conversationId: isChannel ? channelThreadId : teamsConversationId,
      isGroup,
      isChannel,
      channelId,
      options: this.options,
    });
    if (!participant) {
      return messageResponse(
        isChannel ? 'This channel is not registered.'
          : isGroup ? 'This group is not registered.'
            : 'Not registered.',
      );
    }

    const data = (context.activity.value?.action?.data ?? {}) as {
      action?: unknown;
      conversationId?: unknown;
      offset?: unknown;
      key?: unknown;
    };
    if (data.action !== 'switch') return messageResponse('Invalid switch payload.');

    const payloadKey = typeof data.key === 'string' ? data.key.trim() : '';
    if (payloadKey.length > MAX_CONVERSATION_VALUE) return messageResponse('Invalid switch payload.');
    if (payloadKey && payloadKey !== participant.key) return messageResponse('Invalid switch payload.');
    const stateKey = payloadKey || participant.key;

    const rawConversationId =
      typeof data.conversationId === 'string' ? data.conversationId.trim() : '';
    if (rawConversationId.length > MAX_CONVERSATION_VALUE) {
      return messageResponse('Invalid switch payload.');
    }
    const conversationId = rawConversationId || undefined;

    const rawOffset = data.offset;
    if (rawOffset !== undefined && (typeof rawOffset !== 'number' || !Number.isFinite(rawOffset))) {
      return messageResponse('Invalid switch payload.');
    }
    const offset = rawOffset === undefined ? undefined : Math.max(0, Math.floor(rawOffset));
    if (conversationId === undefined && offset === undefined) {
      return messageResponse('Invalid switch payload.');
    }
    if (!targetConversationId) return messageResponse('Missing conversation.');

    const app = this.pool.getByAppId(bot.appId);
    if (!app) return messageResponse('Teams app is not running.');

    const cardActivityId = context.activity.replyToId;
    const ctx = this.ctx;
    const state = this.state;
    const store = this.store;
    const queueKey = this.queueKeyFor(bot, context.activity);

    void this.queue.run(queueKey, async () => {
      let card: IAdaptiveCard;
      try {
        const entries = await listConversations(ctx, participant.participantId);
        if (conversationId === undefined) {
          card = conversationCard(entries, state.legionConversations[stateKey], offset ?? 0, stateKey);
        } else {
          const entry = entries.find((candidate) => candidate.id === conversationId);
          if (!entry) {
            card = conversationErrorCard('Conversation not found.');
          } else if (entry.id === state.legionConversations[stateKey]) {
            card = switchedCard(entry, true);
          } else {
            const previous = state.legionConversations[stateKey];
            const previousOwner = state.legionConversationTargets[entry.id];
            const previousOwnedByState =
              previous !== undefined && state.legionConversationTargets[previous] === stateKey;
            bindConversation(state, stateKey, entry.id);
            try {
              await store.save(state);
            } catch (error) {
              if (previous === undefined) {
                delete state.legionConversations[stateKey];
              } else {
                state.legionConversations[stateKey] = previous;
                if (previousOwnedByState) state.legionConversationTargets[previous] = stateKey;
              }
              if (previousOwner === undefined) {
                delete state.legionConversationTargets[entry.id];
              } else {
                state.legionConversationTargets[entry.id] = previousOwner;
              }
              throw error;
            }
            card = switchedCard(entry);
          }
        }
      } catch (error) {
        console.error('Teams switch action failed', describeError(error));
        card = conversationErrorCard('Could not switch conversation.');
      }

      await delay(ACK_SETTLE_MS);
      try {
        const activity = new MessageActivityInput().addCard('adaptive', card);
        if (cardActivityId) {
          try {
            await app.api.conversations.updateActivity(targetConversationId, cardActivityId, activity);
          } catch (error) {
            console.error('Teams card update failed', describeError(error));
            await app.send(targetConversationId, activity);
          }
        } else {
          await app.send(targetConversationId, activity);
        }
      } catch (error) {
        console.error('Teams switch card delivery failed', describeError(error));
      }
    });

    return cardResponse(runningCard('switch'));
  }

  private async onAccountRequest(
    bot: BotEntry,
    context: TeamsContextLike,
  ): Promise<CardInvokeResponse> {
    if (!this.accountActions) return messageResponse('Account requests are not enabled for this bot.');
    return this.accountActions.onSubmit(bot, context);
  }

  private async onAccountRequestRetry(
    bot: BotEntry,
    context: TeamsContextLike,
  ): Promise<CardInvokeResponse> {
    if (!this.accountActions) return messageResponse('Account requests are not enabled for this bot.');
    return this.accountActions.onRetryDelivery(bot, context);
  }

  private async onAccountReview(
    bot: BotEntry,
    context: TeamsContextLike,
  ): Promise<CardInvokeResponse> {
    if (!this.accountActions) return messageResponse('Account requests are not enabled for this bot.');
    return this.accountActions.onReview(bot, context);
  }

  async deliver(message: {
    id: string;
    conversationId: string;
    senderId: string;
    recipientId: string;
    replyTo?: string;
    content: string;
    timestamp: string;
    approvalRequests?: ApprovalRequest[];
  }): Promise<DeliveryOutcome> {
    if (!this.state || !this.store || !this.pool) {
      return { status: 'not-reachable', reason: 'Teams connector is not started' };
    }
    return deliverMessage(
      {
        collective: this.deps.collective,
        state: this.state,
        stateStore: this.store,
        apps: this.pool,
        options: this.options,
      },
      message,
    );
  }

  tools(): AnyTool[] {
    if (!this.pool || !this.state || !this.store) return [];
    const tools: AnyTool[] = buildTeamsTools({
      collective: this.deps.collective,
      pool: this.pool,
      state: this.state,
      store: this.store,
      options: this.options,
    });
    // The review tool is available whenever account requests are enabled,
    // independent of the generic `tools` feature selector.
    if (this.accountActions?.reviewTool) tools.push(this.accountActions.reviewTool);
    return tools;
  }

  async stop(): Promise<void> {
    this.stopping = true;
    if (this.rescan) clearInterval(this.rescan);
    // Rebuild handles and logs failures before this promise settles.
    await this.inFlight;
    await this.pool?.stop();
    this.accountActions = undefined;
    this.ctx = undefined;
  }
}
