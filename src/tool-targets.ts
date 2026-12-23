import type { BotPool, TeamsAppLike } from './bot-pool.js';
import type { CollectiveLike, DirectoryParticipant } from './directory.js';
import { describeError } from './errors.js';
import type { ResolvedOptions } from './options.js';
import type { ConversationType, StateStore, TeamsState } from './state.js';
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

function conversationTarget(
  conversationId: string,
  key: string | undefined,
  conversationType: ConversationType | undefined,
): ConversationTarget {
  return {
    conversationId,
    ...(key === undefined ? {} : { key }),
    ...(conversationType === undefined ? {} : { conversationType }),
  };
}

function messageTarget(
  deps: TeamsToolDeps,
  appId: string,
  conversationId: string,
  activityId: string,
): { conversationId: string; activityId: string; conversationType?: ConversationType } {
  const key = conversationForApp(deps.state, appId, conversationId);
  const conversationType = key === undefined
    ? undefined
    : deps.state.conversations[key]?.conversationType;
  return {
    conversationId,
    activityId,
    ...(conversationType === undefined ? {} : { conversationType }),
  };
}

function isDisabledChannel(
  deps: TeamsToolDeps,
  appId: string,
  conversationId: string,
): boolean {
  if (deps.options.channels) return false;
  const key = conversationForApp(deps.state, appId, conversationId);
  return key !== undefined && deps.state.conversations[key]?.conversationType === 'channel';
}

const channelDisabledError = (conversationId: string): string =>
  `conversation '${conversationId}' is a channel and channels are disabled`;

interface ConversationTarget {
  conversationId: string;
  key?: string;
  conversationType?: ConversationType;
}

interface ExactConversationTarget extends ConversationTarget {
  conversationType: ConversationType;
}

function nonBlankId(value: unknown): value is string {
  return typeof value === 'string' && value.trim() !== '';
}

async function createPersonalTarget(
  state: TeamsState, app: TeamsAppLike, key: string, externalId: string, tenantId?: string, exact = false,
): Promise<Resolved<ExactConversationTarget>> {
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
    return succeed({ conversationId: conversation.id, key, conversationType: 'personal' });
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
    return createPersonalTarget(deps.state, app, key, externalId, tenantId, true);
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
    return succeed(conversationTarget(
      args.conversationId,
      key,
      deps.state.conversations[key]?.conversationType,
    ));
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
    return succeed(conversationTarget(record.conversationId, key, record.conversationType));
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
    return succeed(conversationTarget(record.conversationId, key, record.conversationType));
  }

  const key = `${appId}:${participantId}`;
  const existing = deps.state.conversations[key];
  if (existing) {
    return succeed(conversationTarget(existing.conversationId, key, existing.conversationType));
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
    return succeed(conversationTarget(variant.conversationId, variantKey, variant.conversationType));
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
): Resolved<{ conversationId: string; activityId: string; conversationType?: ConversationType }> {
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
    return succeed(messageTarget(
      deps,
      appId,
      legionRecord.conversationId,
      legionRecord.activityId,
    ));
  }

  const record = lookupMessageByActivityId(deps.state, args.messageId, appId, args.conversationId);
  if (record) {
    if (args.direction !== undefined && record.direction !== args.direction) {
      return fail(directionMismatch(args.messageId, record.direction, args.direction));
    }
    if (isDisabledChannel(deps, appId, record.conversationId)) {
      return fail(channelDisabledError(record.conversationId));
    }
    return succeed(messageTarget(deps, appId, record.conversationId, record.activityId));
  }

  if (args.conversationId !== undefined) {
    const key = conversationForApp(deps.state, appId, args.conversationId);
    if (!key) {
      return fail(`conversation '${args.conversationId}' does not belong to the caller's bot`);
    }
    if (isDisabledChannel(deps, appId, args.conversationId)) {
      return fail(channelDisabledError(args.conversationId));
    }
    return succeed(messageTarget(deps, appId, args.conversationId, args.messageId));
  }

  return fail(`message '${args.messageId}' not found`);
}
