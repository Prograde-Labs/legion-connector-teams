import type { BotPool, TeamsAppLike } from './bot-pool.js';
import type { CollectiveLike } from './directory.js';
import { describeError } from './errors.js';
import type { ResolvedOptions } from './options.js';
import type { StateStore, TeamsState } from './state.js';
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

export async function resolveConversationTarget(
  deps: TeamsToolDeps,
  appId: string,
  app: TeamsAppLike,
  args: { participantId?: string; conversationId?: string },
): Promise<Resolved<{ conversationId: string; key?: string }>> {
  if (args.conversationId !== undefined) {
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

  try {
    const conversation = await app.api.conversations.create({
      members: [{ id: user.externalId }],
      tenantId: deps.options.tenantId,
      channelData: { tenant: { id: deps.options.tenantId } },
    });
    deps.state.conversations[key] = {
      conversationId: conversation.id,
      conversationType: 'personal',
      externalId: user.externalId,
      tenantId: deps.options.tenantId,
      updatedAt: new Date().toISOString(),
    };
    return succeed({ conversationId: conversation.id, key });
  } catch (error) {
    return fail(`Teams conversation creation failed: ${describeError(error)}`);
  }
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
