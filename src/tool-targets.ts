import type { BotPool, TeamsAppLike } from './bot-pool.js';
import type { CollectiveLike, DirectoryParticipant } from './directory.js';
import { describeError } from './errors.js';
import type { ResolvedOptions } from './options.js';
import type { ConversationRecord, ConversationType, StateStore, TeamsState } from './state.js';
import { lookupMessageByActivityId, lookupMessageByLegionId } from './tool-state.js';

export interface TeamsToolDeps {
  collective: CollectiveLike;
  pool: BotPool;
  state: TeamsState;
  store: StateStore;
  options: ResolvedOptions;
}

export type Resolved<T> = { ok: true; value: T } | { ok: false; error: string };

export interface CallerBot {
  appId: string;
  app: TeamsAppLike;
}

function fail<T>(error: string): Resolved<T> {
  return { ok: false, error };
}

function succeed<T>(value: T): Resolved<T> {
  return { ok: true, value };
}

export function resolveCallerBot(deps: TeamsToolDeps, participantId: string): Resolved<CallerBot> {
  const participant = deps.collective.get(participantId);
  const identity = participant?.identities?.find((item) => item.connector === 'teams-bot');
  if (!identity) {
    return fail(`caller '${participantId}' has no Teams bot identity`);
  }

  const appId = identity.externalId;
  if (deps.pool.ownerOf(appId) !== participantId) {
    return fail(`caller '${participantId}' has no live Teams bot`);
  }
  const app = deps.pool.getByAppId(appId);
  if (!app) {
    return fail(`Teams app '${appId}' is not running`);
  }
  return succeed({ appId, app });
}

function conversationForApp(
  state: TeamsState,
  appId: string,
  conversationId: string,
): string | undefined {
  for (const [key, record] of Object.entries(state.conversations)) {
    if (key.startsWith(`${appId}:`) && record.conversationId === conversationId) return key;
  }
  return undefined;
}

function channelIdFromThreadConversationId(conversationId: string): string | undefined {
  const marker = ';messageid=';
  const index = conversationId.toLowerCase().indexOf(marker);
  if (index <= 0) return undefined;
  const channelId = conversationId.slice(0, index).trim();
  return channelId ? channelId : undefined;
}

function channelRecordMatchingChannelId(
  state: TeamsState,
  appId: string,
  channelId: string,
): ConversationRecord | undefined {
  for (const [key, record] of Object.entries(state.conversations)) {
    if (!key.startsWith(`${appId}:`) || record.conversationType !== 'channel') continue;
    if (
      record.channelId === channelId ||
      record.externalId === channelId ||
      record.conversationId === channelId
    ) {
      return record;
    }
  }
  return undefined;
}

function channelRecordForMessage(
  state: TeamsState,
  appId: string,
  conversationId: string,
): ConversationRecord | undefined {
  let fallback: ConversationRecord | undefined;
  for (const [key, record] of Object.entries(state.conversations)) {
    if (!key.startsWith(`${appId}:`) || record.conversationId !== conversationId) continue;
    if (record.conversationType === 'channel') return record;
    if (!fallback) fallback = record;
  }
  if (fallback) return fallback;

  const channelId = channelIdFromThreadConversationId(conversationId);
  return channelId === undefined
    ? undefined
    : channelRecordMatchingChannelId(state, appId, channelId);
}

function isDisabledChannel(
  deps: TeamsToolDeps,
  appId: string,
  conversationId: string,
): boolean {
  if (deps.options.channels) return false;
  const key = conversationForApp(deps.state, appId, conversationId);
  if (key !== undefined) return deps.state.conversations[key]?.conversationType === 'channel';
  const channelId = channelIdFromThreadConversationId(conversationId);
  return channelId !== undefined &&
    channelRecordMatchingChannelId(deps.state, appId, channelId) !== undefined;
}

const channelDisabledError = (conversationId: string): string =>
  `conversation '${conversationId}' is a channel and channels are disabled`;

interface ConversationTarget {
  conversationId: string;
  key?: string;
}

interface ExactConversationTarget extends ConversationTarget {
  conversationType: ConversationType;
}

function nonBlankId(value: unknown): value is string {
  return typeof value === 'string' && value.trim() !== '';
}

async function createPersonalTarget(
  state: TeamsState, app: TeamsAppLike, key: string, externalId: string, tenantId?: string, exact = false,
): Promise<Resolved<ConversationTarget>> {
  try {
    const conversation = await app.api.conversations.create({
      members: [{ id: externalId }],
      tenantId,
      channelData: { tenant: { id: tenantId } },
    });
    if (exact && !nonBlankId(conversation.id)) return fail('Teams did not return a personal conversation ID');
    state.conversations[key] = {
      conversationId: conversation.id,
      conversationType: 'personal',
      externalId,
      tenantId,
      updatedAt: new Date().toISOString(),
    };
    return succeed({ conversationId: conversation.id, key });
  } catch (error) {
    return fail(`Teams conversation creation failed: ${describeError(error)}`);
  }
}

async function resolveExactTarget(
  deps: TeamsToolDeps, appId: string, app: TeamsAppLike, participant: DirectoryParticipant, tenantId: string,
): Promise<Resolved<ExactConversationTarget>> {
  const { id: participantId, identities } = participant;
  if ((participant.status ?? 'active') !== 'active') return fail(`participant '${participantId}' is not active`);
  const identity = identities?.find((item) => item.connector === 'teams-channel') ??
    identities?.find((item) => item.connector === 'teams-group') ??
    identities?.find((item) => item.connector === 'teams');
  if (!identity || !nonBlankId(identity.externalId)) return fail(`participant '${participantId}' has no Teams identity`);

  const { externalId } = identity;
  const conversationType = identity.connector === 'teams-channel' ? 'channel'
    : identity.connector === 'teams-group' ? 'groupChat' : 'personal';
  if (conversationType === 'channel') {
    if (!deps.options.channels) return fail(channelDisabledError(externalId));
    if (externalId.includes(';') || externalId.trim() !== externalId) {
      return fail(`channel identity '${externalId}' is not a top-level channel`);
    }
    // A paired identity alone does not prove the channel is a standard channel the
    // bot has been added to. Require an inbound thread record that explicitly
    // records the standard subtype, this bot's tenant, and the same channel.
    let verifiedStandardThread = false;
    for (const [key, record] of Object.entries(deps.state.conversations)) {
      if (!key.startsWith(`${appId}:`) ||
          (record.channelId !== externalId && record.externalId !== externalId && record.conversationId !== externalId)) {
        continue;
      }
      if (record.channelType !== undefined && record.channelType !== 'standard') {
        return fail(`channel '${externalId}' is not a standard channel`);
      }
      if (record.tenantId !== undefined && record.tenantId !== tenantId) {
        return fail(`stored channel '${externalId}' belongs to another tenant`);
      }
      if ((record.channelId !== undefined && record.channelId !== externalId) ||
          (record.externalId !== undefined && record.externalId !== externalId)) {
        return fail(`stored Teams route for '${participantId}' does not match its destination`);
      }
      if (record.conversationType === 'channel' && record.channelId === externalId &&
          record.externalId === externalId && record.tenantId === tenantId &&
          record.channelType === 'standard' && nonBlankId(record.conversationId) &&
          record.conversationId !== externalId) {
        verifiedStandardThread = true;
      }
    }
    if (!verifiedStandardThread) {
      return fail('Mention the bot in the configured standard Teams channel, then retry delivery.');
    }
  }
  if (conversationType === 'groupChat' && !deps.options.groupChats) {
    return fail(`conversation '${externalId}' is a group chat and group chats are disabled`);
  }

  const prefix = `${appId}:${participantId}`;
  const key = conversationType === 'personal' ? prefix : `${prefix}:${externalId}`;
  const existing = deps.state.conversations[key];
  if (existing) {
    if (existing.conversationType !== conversationType || existing.externalId !== externalId ||
        (existing.tenantId !== undefined && existing.tenantId !== tenantId) ||
        !nonBlankId(existing.conversationId) ||
        (conversationType !== 'personal' && existing.conversationId !== externalId) ||
        (conversationType === 'channel' && existing.channelId !== undefined && existing.channelId !== externalId)) {
      return fail(`stored Teams route for '${participantId}' does not match its destination`);
    }
    return succeed({ conversationId: existing.conversationId, conversationType, key });
  }
  if (conversationType === 'personal') {
    const created = await createPersonalTarget(deps.state, app, key, externalId, tenantId, true);
    return created.ok ? succeed({ ...created.value, conversationType }) : created;
  }

  deps.state.conversations[key] = {
    conversationId: externalId,
    conversationType,
    externalId,
    tenantId,
    ...(conversationType === 'channel' ? { channelId: externalId } : {}),
    updatedAt: new Date().toISOString(),
  };
  return succeed({ conversationId: externalId, conversationType, key });
}

export function resolveConversationTarget(
  deps: TeamsToolDeps, appId: string, app: TeamsAppLike,
  args: { participantId: string; exact: { tenantId: string } },
): Promise<Resolved<ExactConversationTarget>>;
export function resolveConversationTarget(
  deps: TeamsToolDeps, appId: string, app: TeamsAppLike,
  args: { participantId?: string; conversationId?: string },
): Promise<Resolved<ConversationTarget>>;
export async function resolveConversationTarget(
  deps: TeamsToolDeps,
  appId: string,
  app: TeamsAppLike,
  args: { participantId?: string; conversationId?: string; exact?: { tenantId: string } },
): Promise<Resolved<ConversationTarget>> {
  if (args.conversationId !== undefined) {
    if (args.exact) return fail('an exact destination requires a participantId');
    const key = conversationForApp(deps.state, appId, args.conversationId);
    if (!key) {
      return fail(`conversation '${args.conversationId}' does not belong to the caller's bot`);
    }
    if (isDisabledChannel(deps, appId, args.conversationId)) {
      return fail(channelDisabledError(args.conversationId));
    }
    return succeed({ conversationId: args.conversationId, key });
  }

  const participantId = args.participantId;
  if (participantId === undefined) {
    return fail('a participantId or conversationId is required');
  }
  const participant = deps.collective.get(participantId);
  if (!participant) {
    return fail(`participant '${participantId}' not found`);
  }
  if (args.exact) return resolveExactTarget(deps, appId, app, participant, args.exact.tenantId);

  const channel = deps.options.channels
    ? participant.identities?.find((item) => item.connector === 'teams-channel')
    : undefined;
  if (channel) {
    const key = `${appId}:${participantId}:${channel.externalId}`;
    const record = (deps.state.conversations[key] ??= {
      conversationId: channel.externalId,
      conversationType: 'channel',
      externalId: channel.externalId,
      channelId: channel.externalId,
      updatedAt: new Date().toISOString(),
    });
    return succeed({ conversationId: record.conversationId, key });
  }

  const group = participant.identities?.find((item) => item.connector === 'teams-group');
  if (group) {
    const key = `${appId}:${participantId}:${group.externalId}`;
    const record = (deps.state.conversations[key] ??= {
      conversationId: group.externalId,
      conversationType: 'groupChat',
      externalId: group.externalId,
      updatedAt: new Date().toISOString(),
    });
    return succeed({ conversationId: record.conversationId, key });
  }

  const key = `${appId}:${participantId}`;
  const existing = deps.state.conversations[key];
  if (existing) {
    return succeed({ conversationId: existing.conversationId, key });
  }

  const user = participant.identities?.find((item) => item.connector === 'teams');
  if (!user) {
    let variantKey: string | undefined;
    for (const [candidateKey, candidate] of Object.entries(deps.state.conversations)) {
      if (
        candidateKey.startsWith(`${key}:`) &&
        (candidate.conversationType ?? 'personal') === 'personal' &&
        (variantKey === undefined ||
          candidate.updatedAt > (deps.state.conversations[variantKey]?.updatedAt ?? ''))
      ) {
        variantKey = candidateKey;
      }
    }
    const variant = variantKey === undefined ? undefined : deps.state.conversations[variantKey];
    if (variantKey === undefined || !variant) {
      const disabledChannel = !deps.options.channels &&
        participant.identities?.some((item) => item.connector === 'teams-channel');
      return fail(disabledChannel
        ? `participant '${participantId}' is a channel and channels are disabled`
        : `participant '${participantId}' has no Teams identity`);
    }
    return succeed({ conversationId: variant.conversationId, key: variantKey });
  }

  return createPersonalTarget(deps.state, app, key, user.externalId, deps.options.tenantId);
}

export interface ResolveMessageArgs {
  messageId: string;
  conversationId?: string;
  direction?: 'inbound' | 'outbound';
}

function directionMismatch(
  messageId: string,
  actual: 'inbound' | 'outbound',
  expected: 'inbound' | 'outbound',
): string {
  return expected === 'outbound' && actual === 'inbound'
    ? `message '${messageId}' was not sent by the caller's bot`
    : `message '${messageId}' is ${actual}, expected ${expected}`;
}

export function resolveMessageTarget(
  deps: TeamsToolDeps,
  appId: string,
  args: ResolveMessageArgs,
): Resolved<{ conversationId: string; activityId: string }> {
  const legionRecord = lookupMessageByLegionId(deps.state, args.messageId);
  if (legionRecord) {
    if (legionRecord.appId !== appId) {
      return fail(`message '${args.messageId}' belongs to another bot`);
    }
    if (args.direction !== undefined && legionRecord.direction !== args.direction) {
      return fail(directionMismatch(args.messageId, legionRecord.direction, args.direction));
    }
    if (isDisabledChannel(deps, appId, legionRecord.conversationId)) {
      return fail(channelDisabledError(legionRecord.conversationId));
    }
    return succeed({
      conversationId: legionRecord.conversationId,
      activityId: legionRecord.activityId,
    });
  }

  const record = lookupMessageByActivityId(deps.state, args.messageId, appId, args.conversationId);
  if (record) {
    if (args.direction !== undefined && record.direction !== args.direction) {
      return fail(directionMismatch(args.messageId, record.direction, args.direction));
    }
    if (isDisabledChannel(deps, appId, record.conversationId)) {
      return fail(channelDisabledError(record.conversationId));
    }
    return succeed({ conversationId: record.conversationId, activityId: record.activityId });
  }

  if (args.conversationId !== undefined) {
    const key = conversationForApp(deps.state, appId, args.conversationId);
    if (!key) {
      return fail(`conversation '${args.conversationId}' does not belong to the caller's bot`);
    }
    if (isDisabledChannel(deps, appId, args.conversationId)) {
      return fail(channelDisabledError(args.conversationId));
    }
    return succeed({ conversationId: args.conversationId, activityId: args.messageId });
  }

  return fail(`message '${args.messageId}' not found`);
}

function channelParticipantChannelId(
  deps: TeamsToolDeps,
  conversationId: string,
): string | undefined {
  const candidate = channelIdFromThreadConversationId(conversationId) ?? conversationId.trim();
  if (!candidate) return undefined;
  for (const participant of deps.collective.list()) {
    if ((participant.status ?? 'active') === 'retired') continue;
    const identity = participant.identities?.find(
      (item) => item.connector === 'teams-channel' && item.externalId === candidate,
    );
    if (identity) return identity.externalId;
  }
  return undefined;
}

export interface ReplyTarget {
  /** Thread conversation id the reply is delivered to. */
  conversationId: string;
  channelId: string;
}

export function resolveReplyTarget(
  deps: TeamsToolDeps,
  appId: string,
  replyToMessageId: string,
): Resolved<ReplyTarget> {
  const message = resolveMessageTarget(deps, appId, {
    messageId: replyToMessageId,
    direction: 'outbound',
  });
  if (!message.ok) {
    if (message.error.endsWith(' not found')) {
      const other = Object.values(deps.state.messages).find(
        (record) => record.activityId === replyToMessageId && record.appId !== appId,
      );
      if (other) return fail(`message '${replyToMessageId}' belongs to another bot`);
    }
    return message;
  }

  const conversationId = message.value.conversationId.trim();
  const record = channelRecordForMessage(deps.state, appId, conversationId);
  const collectiveChannelId = record === undefined
    ? channelParticipantChannelId(deps, conversationId)
    : undefined;

  if (record === undefined && collectiveChannelId === undefined) {
    return fail(`message '${replyToMessageId}' is not in a standard channel`);
  }
  if (record !== undefined && record.conversationType !== 'channel') {
    return fail(
      `message '${replyToMessageId}' is in a ${record.conversationType} conversation; ` +
      'replies can only target standard channel messages',
    );
  }
  if (record !== undefined && record.channelType !== undefined && record.channelType !== 'standard') {
    return fail(`channel '${record.channelId ?? conversationId}' is not a standard channel`);
  }
  if (!deps.options.channels) {
    return fail(channelDisabledError(conversationId));
  }

  const threadChannelId = channelIdFromThreadConversationId(conversationId);
  if (threadChannelId !== undefined) {
    const recordChannelId = record?.channelId?.trim() ?? collectiveChannelId;
    if (recordChannelId !== undefined && recordChannelId !== threadChannelId) {
      return fail(`message '${replyToMessageId}' does not match its channel route`);
    }
    return succeed({ conversationId, channelId: threadChannelId });
  }

  const channelId = record?.channelId?.trim() ||
    record?.externalId?.trim() ||
    collectiveChannelId ||
    conversationId;
  if (record !== undefined && conversationId !== channelId) {
    return fail(`message '${replyToMessageId}' does not match its channel route`);
  }
  const activityId = message.value.activityId.trim();
  if (!activityId) {
    return fail(`message '${replyToMessageId}' has no Teams activity id`);
  }
  return succeed({
    conversationId: `${channelId};messageid=${activityId}`,
    channelId,
  });
}
