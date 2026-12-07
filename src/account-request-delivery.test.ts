import { describe, expect, it, vi } from 'vitest';
import { matchesAccountReview, sendAccountReview } from './account-request-delivery.js';
import type { AccountRequest, AccountReviewDelivery } from './account-request-state.js';
import { BotPool, type AppHandlers, type TeamsAppLike } from './bot-pool.js';
import type { BotEntry, DirectoryParticipant } from './directory.js';
import type { TeamsActivity } from './inbound.js';
import { resolveOptions, type TeamsConnectorOptions } from './options.js';
import { emptyState, type ConversationRecord, type StateStore, type TeamsState } from './state.js';

const groupId = '19:g@thread.v2';
const channelId = '19:channel@thread.tacv2';
const threadId = '19:channel@thread.tacv2;messageid=card-1';
const updatedAt = '2026-12-01T00:00:00.000Z';
const bot: BotEntry = {
  participantId: 'assistant', name: 'Assistant', appId: 'app',
  credentials: { appId: 'app', clientSecret: 'secret', tenantId: 'bot-tenant' },
};
const request: AccountRequest = {
  id: 'request', name: 'Taylor', note: 'New starter', status: 'pending', createdAt: updatedAt,
  requester: { appId: 'app', tenantId: 'bot-tenant', externalId: 'aad-requester', conversationId: 'request-dm' },
};
const channelDelivery: AccountReviewDelivery = {
  appId: 'app', tenantId: 'bot-tenant', activityId: 'card-1', conversationType: 'channel',
  conversationId: channelId, channelId, threadId,
};
const channelActivity: TeamsActivity = {
  conversation: { id: channelId, conversationType: 'channel' },
  channelData: {
    tenant: { id: 'bot-tenant' },
    channel: { id: channelId, name: 'General', type: 'standard' },
    team: { id: 'team-1', name: 'Engineering' },
    replyChain: { id: 'card-1' },
  },
  replyToId: 'card-1',
};

function recordChannelThread(
  state: TeamsState, overrides: Partial<ConversationRecord> = {}, appId = 'app',
  id = '19:channel@thread.tacv2;messageid=observed',
): void {
  state.conversations[`${appId}:team-general:${id}`] = {
    conversationId: id, conversationType: 'channel', externalId: channelId, channelId,
    tenantId: 'bot-tenant', channelType: 'standard', updatedAt, ...overrides,
  };
}

async function setup(destination: string, override: Partial<TeamsConnectorOptions> = {}) {
  const participants: DirectoryParticipant[] = [
    { id: 'alice', identities: [{ connector: 'teams', externalId: 'aad-1' }] },
    { id: 'team-eng', identities: [{ connector: 'teams-group', externalId: groupId }] },
    { id: 'team-general', identities: [{ connector: 'teams-channel', externalId: channelId }] },
    { id: 'fallback', identities: [] },
    { id: 'retired', status: 'retired', identities: [{ connector: 'teams', externalId: 'aad-2' }] },
  ];
  const send = vi.fn<TeamsAppLike['send']>(async () => ({ id: 'card-1' }));
  const create = vi.fn<TeamsAppLike['api']['conversations']['create']>(async () => ({ id: 'review-dm' }));
  const app: TeamsAppLike = {
    initialize: async () => undefined,
    start: async () => undefined,
    stop: async () => undefined,
    send,
    api: {
      conversations: { create, updateActivity: async () => undefined },
      reactions: { add: async () => undefined, delete: async () => undefined },
    },
    on: () => undefined,
  };
  const options = resolveOptions({
    stateDir: '/tmp/x', transport: 'socket', tenantId: 'option-tenant',
    accountRequests: { reviewDestinationParticipantId: destination },
    ...override,
  });
  const pool = new BotPool(options, () => app, {} as AppHandlers);
  await pool.start(new Map([[bot.appId, bot]]));
  const deps = {
    collective: {
      list: () => participants,
      get: (id: string) => participants.find((participant) => participant.id === id),
      findByIdentity: () => undefined,
    },
    pool, state: emptyState(), store: { save: vi.fn(async () => undefined) } as unknown as StateStore, options,
  };
  return { deps, send, create };
}

describe('sendAccountReview', () => {
  it('creates a personal review chat using the requesting bot tenant and sends the prefilled card', async () => {
    const { deps, send, create } = await setup('alice', {
      provisionedUserDefaults: { groups: ['teams-users'], contacts: [], tools: { query_usage: 'requires_approval' } },
    });
    await expect(sendAccountReview(deps, request)).resolves.toEqual({
      appId: 'app', tenantId: 'bot-tenant', activityId: 'card-1', conversationType: 'personal',
      conversationId: 'review-dm',
    });
    expect(create).toHaveBeenCalledWith({
      members: [{ id: 'aad-1' }], tenantId: 'bot-tenant', channelData: { tenant: { id: 'bot-tenant' } },
    });
    expect(send).toHaveBeenCalledWith('review-dm', expect.objectContaining({
      attachments: [expect.objectContaining({
        contentType: 'application/vnd.microsoft.card.adaptive',
        content: expect.objectContaining({
          body: expect.arrayContaining([
            expect.objectContaining({ inlines: [expect.objectContaining({ text: 'Note: New starter' })] }),
          ]),
          actions: expect.arrayContaining([expect.objectContaining({
            title: 'Approve',
            card: expect.objectContaining({
              body: expect.arrayContaining([
                expect.objectContaining({ id: 'groups', value: '["teams-users"]' }),
                expect.objectContaining({ id: 'contacts', value: '[]' }),
                expect.objectContaining({ id: 'tools', value: expect.stringContaining('"query_usage":"requires_approval"') }),
                expect.objectContaining({ id: 'tools', value: expect.stringContaining('"communicate":"auto"') }),
              ]),
            }),
          })]),
        }),
      })],
    }));
  });

  it('posts to the exact group identity', async () => {
    const { deps, send, create } = await setup('team-eng');
    await expect(sendAccountReview(deps, request)).resolves.toEqual({
      appId: 'app', tenantId: 'bot-tenant', activityId: 'card-1', conversationType: 'groupChat',
      conversationId: groupId,
    });
    expect(send).toHaveBeenCalledWith(groupId, expect.anything());
    expect(create).not.toHaveBeenCalled();
  });

  it('uses a verified standard channel thread to post at the channel root without a cached root route', async () => {
    const { deps, send } = await setup('team-general');
    recordChannelThread(deps.state);
    await expect(sendAccountReview(deps, request)).resolves.toEqual(channelDelivery);
    expect(send).toHaveBeenCalledWith(channelId, expect.anything());
  });

  it('rejects a bare manually paired channel with a sanitized setup error', async () => {
    const { deps, send } = await setup('team-general');
    await expect(sendAccountReview(deps, request)).rejects.toThrow(
      'Mention the bot in the configured standard Teams channel, then retry delivery.',
    );
    expect(send).not.toHaveBeenCalled();
    expect(deps.state.conversations).toEqual({});
  });

  it.each([
    ['no channel subtype', { channelType: undefined }, 'app'],
    ['no recorded tenant', { tenantId: undefined }, 'app'],
    ['another bot', {}, 'other-app'],
    ['no recorded channel ID', { channelId: undefined }, 'app'],
    ['a non-channel route', { conversationType: 'groupChat' }, 'app'],
  ] as const)('rejects purported channel metadata with %s', async (_reason, record, appId) => {
    const { deps, send } = await setup('team-general');
    recordChannelThread(deps.state, record, appId);
    await expect(sendAccountReview(deps, request)).rejects.toThrow(/mention the bot/i);
    expect(send).not.toHaveBeenCalled();
  });

  it('does not treat a cached proactive root as proof of channel subtype', async () => {
    const { deps, send } = await setup('team-general');
    deps.state.conversations[`app:team-general:${channelId}`] = {
      conversationId: channelId, conversationType: 'channel', externalId: channelId, channelId,
      tenantId: 'bot-tenant', updatedAt,
    };
    await expect(sendAccountReview(deps, request)).rejects.toThrow(/mention the bot/i);
    expect(send).not.toHaveBeenCalled();
  });

  it.each([
    ['team-eng', { groupChats: false }, /disabled/],
    ['team-general', { channels: false }, /disabled/],
    ['fallback', {}, /no Teams identity/],
    ['retired', {}, /active/],
  ] as const)('blocks delivery to %s with settings %j', async (destination, options, error) => {
    const { deps, send, create } = await setup(destination, options);
    deps.state.conversations['app:fallback:aad-9'] = { conversationId: 'fallback-dm', conversationType: 'personal', updatedAt };
    await expect(sendAccountReview(deps, request)).rejects.toThrow(error);
    expect(send).not.toHaveBeenCalled();
    expect(create).not.toHaveBeenCalled();
  });

  it.each(['private', 'shared'])('blocks a %s flag even when a different thread says standard', async (channelType) => {
    const { deps, send } = await setup('team-general');
    recordChannelThread(deps.state);
    recordChannelThread(deps.state, { channelType }, 'app', threadId);
    await expect(sendAccountReview(deps, request)).rejects.toThrow(/standard/);
    expect(send).not.toHaveBeenCalled();
  });

  it('rejects a channel root record pointing to a thread', async () => {
    const { deps, send } = await setup('team-general');
    recordChannelThread(deps.state);
    deps.state.conversations[`app:team-general:${channelId}`] = {
      conversationId: threadId, conversationType: 'channel', externalId: channelId, channelId, updatedAt,
    };
    await expect(sendAccountReview(deps, request)).rejects.toThrow(/route/);
    expect(send).not.toHaveBeenCalled();
  });

  it('rejects a foreign tenant conflict even when a standard thread for the bot tenant exists', async () => {
    const { deps, send } = await setup('team-general');
    recordChannelThread(deps.state);
    recordChannelThread(deps.state, { tenantId: 'other-tenant' }, 'app', threadId);
    await expect(sendAccountReview(deps, request)).rejects.toThrow(/tenant/);
    expect(send).not.toHaveBeenCalled();
  });

  it('does not send when the requesting tenant is different from the live bot tenant', async () => {
    const { deps, send, create } = await setup('alice');
    const wrongTenant = { ...request, requester: { ...request.requester, tenantId: 'option-tenant' } };
    await expect(sendAccountReview(deps, wrongTenant)).rejects.toThrow(/tenant/);
    expect(send).not.toHaveBeenCalled();
    expect(create).not.toHaveBeenCalled();
  });

  it('enforces the card byte limit before contacting Teams', async () => {
    const { deps, send, create } = await setup('alice', { maxCardBytes: 3000 });
    await expect(sendAccountReview(deps, { ...request, note: '界'.repeat(500) })).rejects.toThrow(/bytes/);
    expect(send).not.toHaveBeenCalled();
    expect(create).not.toHaveBeenCalled();
  });

  it.each([undefined, '   '])('treats activity ID %j as unconfirmed', async (id) => {
    const { deps, send } = await setup('team-general');
    recordChannelThread(deps.state);
    send.mockResolvedValueOnce({ id });
    await expect(sendAccountReview(deps, request)).rejects.toThrow(/activity ID/);
  });
});

describe('matchesAccountReview', () => {
  it.each([['personal', 'review-dm'], ['groupChat', groupId]] as const)(
    'matches %s only at the posted conversation and activity', (conversationType, conversationId) => {
      const receipt = { appId: 'app', tenantId: 'bot-tenant', activityId: 'card-1', conversationType, conversationId };
      const activity = {
        conversation: { id: conversationId, conversationType },
        channelData: { tenant: { id: 'bot-tenant' } },
        replyToId: 'card-1',
      };
      expect(matchesAccountReview(receipt, bot, activity)).toBe(true);
      expect(matchesAccountReview(receipt, bot, { ...activity, conversation: { id: 'other-chat', conversationType } }))
        .toBe(false);
      expect(matchesAccountReview(receipt, bot, { ...activity, replyToId: 'other-card' })).toBe(false);
    },
  );

  it('matches both connector-standard channel reply-chain forms', () => {
    expect(matchesAccountReview(channelDelivery, bot, channelActivity)).toBe(true);
    expect(matchesAccountReview(channelDelivery, bot, {
      ...channelActivity, conversation: { id: threadId, conversationType: 'channel' },
      channelData: { ...channelActivity.channelData, replyChain: undefined },
    })).toBe(true);
  });

  it.each([
    ['another activity', { replyToId: 'another-card' }],
    ['wrong reply chain', { channelData: { ...channelActivity.channelData, replyChain: { id: 'wrong-root' } } }],
    ['wrong thread', { conversation: { id: `${channelId};messageid=wrong-root`, conversationType: 'channel' } }],
    ['wrong channel', { channelData: { ...channelActivity.channelData, channel: { id: 'another-channel' } } }],
    ['wrong tenant', { channelData: { ...channelActivity.channelData, tenant: { id: 'another-tenant' } } }],
    ['missing tenant', { channelData: { ...channelActivity.channelData, tenant: undefined } }],
    ['private channel', { channelData: { ...channelActivity.channelData, channel: { id: channelId, type: 'private' } } }],
    ['shared channel', { channelData: { ...channelActivity.channelData, channel: { id: channelId, type: 'shared' } } }],
    ['a bare channel without a reply chain', { channelData: { ...channelActivity.channelData, replyChain: undefined } }],
    ['an encoded thread with contradictory reply chain', {
      conversation: { id: threadId, conversationType: 'channel' },
      channelData: { ...channelActivity.channelData, replyChain: { id: 'wrong-root' } },
    }],
  ] as const)('rejects %s', (_name, override) => {
    expect(matchesAccountReview(channelDelivery, bot, { ...channelActivity, ...override })).toBe(false);
  });

  it('rejects another bot or a bot configured for another tenant', () => {
    expect(matchesAccountReview(channelDelivery, { ...bot, appId: 'different-app' }, channelActivity)).toBe(false);
    expect(matchesAccountReview(channelDelivery, {
      ...bot, credentials: { ...bot.credentials, tenantId: 'different-tenant' },
    }, channelActivity)).toBe(false);
  });
});
