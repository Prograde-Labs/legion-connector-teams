import { MessageActivityInput } from '@microsoft/teams.api';
import { accountReviewCard } from './account-request-cards.js';
import type { AccountRequest, AccountReviewDelivery } from './account-request-state.js';
import type { BotEntry } from './directory.js';
import { isBotTenant, threadConversationId, type TeamsActivity } from './inbound.js';
import { resolveConversationTarget, type TeamsToolDeps } from './tool-targets.js';

export async function sendAccountReview(deps: TeamsToolDeps, request: AccountRequest): Promise<AccountReviewDelivery> {
  const destination = deps.options.accountRequests?.reviewDestinationParticipantId;
  if (!destination) throw new Error('Account review destination is not configured');
  const { appId, tenantId } = request.requester;
  const app = deps.pool.getByAppId(appId, tenantId);
  if (!app) throw new Error(`Teams app '${appId}' is not running for the requester tenant`);

  // The card builder fills in the complete tool grants via provisionedUserSettings.
  const card = accountReviewCard(request, deps.options.provisionedUserDefaults ?? {});
  const bytes = Buffer.byteLength(JSON.stringify(card), 'utf8');
  if (bytes > deps.options.maxCardBytes) throw new Error(`card is ${bytes} bytes (max ${deps.options.maxCardBytes})`);

  const target = await resolveConversationTarget(deps, appId, app, {
    participantId: destination,
    exact: { tenantId },
  });
  if (!target.ok) throw new Error(target.error);
  const { conversationId, conversationType } = target.value;
  const sent = await app.send(conversationId, new MessageActivityInput().addCard('adaptive', card));
  const activityId = sent?.id;
  if (typeof activityId !== 'string' || !activityId || activityId.trim() !== activityId) {
    throw new Error('Teams did not return a review card activity ID');
  }

  const delivery = { appId, tenantId, conversationType, conversationId, activityId };
  if (conversationType !== 'channel') return delivery;

  const threadId = threadConversationId({
    conversation: { id: conversationId },
    channelData: { replyChain: { id: activityId } },
  });
  return { ...delivery, channelId: conversationId, threadId };
}

export function matchesAccountReview(delivery: AccountReviewDelivery, bot: BotEntry, activity: TeamsActivity): boolean {
  if (delivery.appId !== bot.appId || delivery.tenantId !== bot.credentials.tenantId ||
      !isBotTenant(bot, activity) || delivery.conversationType !== activity.conversation?.conversationType ||
      delivery.activityId !== activity.replyToId) return false;

  if (delivery.conversationType !== 'channel') return delivery.conversationId === activity.conversation.id;

  const { channel, replyChain } = activity.channelData ?? {};
  return delivery.channelId !== undefined && channel?.id === delivery.channelId &&
    (channel.type === undefined || channel.type === 'standard') &&
    (replyChain?.id === undefined || replyChain.id === delivery.activityId) &&
    typeof activity.conversation.id === 'string' &&
    delivery.threadId !== undefined && threadConversationId(activity) === delivery.threadId;
}
