import { describe, expect, it, vi } from 'vitest';
import type { BotPool, TeamsAppLike } from './bot-pool.js';
import type { CollectiveLike } from './directory.js';
import { resolveOptions } from './options.js';
import { emptyState, type StateStore, type TeamsState } from './state.js';
import { recordMessage } from './tool-state.js';
import {
  resolveCallerBot,
  resolveConversationTarget,
  resolveMessageTarget,
} from './tool-targets.js';

function setup(
  args: {
    participants?: Array<Record<string, unknown>>;
    conversations?: TeamsState['conversations'];
  } = {},
) {
  const participants = args.participants ?? [
    { id: 'assistant', identities: [{ connector: 'teams-bot', externalId: 'app' }] },
    { id: 'alice', identities: [{ connector: 'teams', externalId: 'aad-1' }] },
    { id: 'team-eng', identities: [{ connector: 'teams-group', externalId: '19:g@thread.v2' }] },
  ];
  const create = vi.fn(async () => ({ id: 'conv-new' }));
  const app: TeamsAppLike = {
    initialize: async () => undefined,
    start: async () => undefined,
    stop: async () => undefined,
    send: async () => ({ id: 'act-1' }),
    api: {
      conversations: {
        create,
        updateActivity: async () => undefined,
      },
      reactions: { add: async () => undefined, delete: async () => undefined },
    },
    on: () => undefined,
  };
  const collective = {
    list: () => participants,
    get: (id: string) => participants.find((p) => p.id === id),
  } as unknown as CollectiveLike;
  const pool = {
    getByAppId: (appId: string) => (appId === 'app' ? app : undefined),
    ownerOf: (appId: string) => (appId === 'app' ? 'assistant' : undefined),
  } as unknown as BotPool;
  const state: TeamsState = { ...emptyState(), conversations: args.conversations ?? {} };
  const deps = {
    collective,
    pool,
    state,
    store: { save: vi.fn(async () => undefined) } as unknown as StateStore,
    options: resolveOptions({ stateDir: '/tmp/x', tenantId: 'tenant-1' }),
  };
  return { deps, app, create };
}

describe('resolveCallerBot', () => {
  it("resolves the caller's live bot", () => {
    const { deps, app } = setup();
    expect(resolveCallerBot(deps, 'assistant')).toEqual({
      ok: true,
      value: { appId: 'app', app },
    });
  });

  it('rejects a caller without a teams-bot identity', () => {
    const { deps } = setup();
    const result = resolveCallerBot(deps, 'alice');
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error).toContain('no Teams bot');
  });

  it('rejects a bot owned by another participant', () => {
    const { deps } = setup();
    deps.pool = {
      getByAppId: () => undefined,
      ownerOf: () => 'someone-else',
    } as unknown as BotPool;
    const result = resolveCallerBot(deps, 'assistant');
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error).toContain('no live Teams bot');
  });
});

describe('resolveConversationTarget', () => {
  it.each([
    { externalId: 'different-user' },
    { externalId: undefined },
    { tenantId: 'different-tenant' },
    { conversationType: 'groupChat' as const },
    { conversationId: '  ' },
  ])('rejects a stored personal route that cannot prove its destination: %j', async (override) => {
    const { deps, app, create } = setup({
      conversations: {
        'app:alice': {
          conversationId: 'conv-1', conversationType: 'personal', externalId: 'aad-1', tenantId: 'tenant-1',
          updatedAt: '2026-01-01T00:00:00.000Z', ...override,
        },
      },
    });
    const args = { participantId: 'alice', exact: { tenantId: 'tenant-1' } };
    expect(await resolveConversationTarget(deps, 'app', app, args)).toMatchObject({ ok: false });
    expect(create).not.toHaveBeenCalled();
  });

  it('uses a stored personal route for the paired identity even without a recorded tenant', async () => {
    const { deps, app, create } = setup({
      conversations: {
        'app:alice': {
          conversationId: 'conv-1', conversationType: 'personal', externalId: 'aad-1',
          updatedAt: '2026-01-01T00:00:00.000Z',
        },
      },
    });
    const args = { participantId: 'alice', exact: { tenantId: 'tenant-1' } };
    expect(await resolveConversationTarget(deps, 'app', app, args)).toMatchObject({
      ok: true, value: { conversationId: 'conv-1', conversationType: 'personal' },
    });
    expect(create).not.toHaveBeenCalled();
  });

  it('uses a stored personal conversation', async () => {
    const { deps, app } = setup({
      conversations: {
        'app:alice': {
          conversationId: 'conv-1',
          conversationType: 'personal',
          updatedAt: '2026-01-01T00:00:00.000Z',
        },
      },
    });
    expect(await resolveConversationTarget(deps, 'app', app, { participantId: 'alice' })).toEqual({
      ok: true,
      value: { conversationId: 'conv-1', key: 'app:alice', conversationType: 'personal' },
    });
  });

  it('creates a personal conversation when none exists', async () => {
    const { deps, app, create } = setup();
    const result = await resolveConversationTarget(deps, 'app', app, { participantId: 'alice' });
    expect(result.ok).toBe(true);
    expect(create).toHaveBeenCalledWith({
      members: [{ id: 'aad-1' }],
      tenantId: 'tenant-1',
      channelData: { tenant: { id: 'tenant-1' } },
    });
    expect(deps.state.conversations['app:alice']?.conversationId).toBe('conv-new');
  });

  it('uses the group identity conversation id', async () => {
    const { deps, app } = setup();
    expect(
      await resolveConversationTarget(deps, 'app', app, { participantId: 'team-eng' }),
    ).toEqual({
      ok: true,
      value: {
        conversationId: '19:g@thread.v2',
        key: 'app:team-eng:19:g@thread.v2',
        conversationType: 'groupChat',
      },
    });
  });

  it('stores a group conversation record when none exists', async () => {
    const { deps, app } = setup();
    await resolveConversationTarget(deps, 'app', app, { participantId: 'team-eng' });
    const stored = deps.state.conversations['app:team-eng:19:g@thread.v2'];
    expect(stored).toMatchObject({
      conversationId: '19:g@thread.v2',
      conversationType: 'groupChat',
      externalId: '19:g@thread.v2',
    });
  });

  it('falls back to a personal variant record without identities', async () => {
    const { deps, app, create } = setup({
      participants: [
        { id: 'assistant', identities: [{ connector: 'teams-bot', externalId: 'app' }] },
        { id: 'fallback', identities: [] },
      ],
      conversations: {
        'app:fallback:aad-9': {
          conversationId: 'conv-9',
          conversationType: 'personal',
          updatedAt: '2026-01-01T00:00:00.000Z',
        },
      },
    });
    expect(await resolveConversationTarget(deps, 'app', app, { participantId: 'fallback' })).toEqual(
      {
        ok: true,
        value: {
          conversationId: 'conv-9',
          key: 'app:fallback:aad-9',
          conversationType: 'personal',
        },
      },
    );
    expect(create).not.toHaveBeenCalled();
  });

  it('picks the most recently updated personal variant', async () => {
    const { deps, app } = setup({
      participants: [
        { id: 'assistant', identities: [{ connector: 'teams-bot', externalId: 'app' }] },
        { id: 'fallback', identities: [] },
      ],
      conversations: {
        'app:fallback:aad-1': {
          conversationId: 'conv-old',
          conversationType: 'personal',
          updatedAt: '2026-01-01T00:00:00.000Z',
        },
        'app:fallback:aad-2': {
          conversationId: 'conv-new',
          conversationType: 'personal',
          updatedAt: '2026-02-01T00:00:00.000Z',
        },
        'app:fallback:19:g@thread.v2': {
          conversationId: '19:g@thread.v2',
          conversationType: 'groupChat',
          updatedAt: '2026-03-01T00:00:00.000Z',
        },
      },
    });
    expect(await resolveConversationTarget(deps, 'app', app, { participantId: 'fallback' })).toEqual(
      {
        ok: true,
        value: {
          conversationId: 'conv-new',
          key: 'app:fallback:aad-2',
          conversationType: 'personal',
        },
      },
    );
  });

  it('fails when there is no identity and no variant record', async () => {
    const { deps, app } = setup({
      participants: [
        { id: 'assistant', identities: [{ connector: 'teams-bot', externalId: 'app' }] },
        { id: 'fallback', identities: [] },
      ],
    });
    const result = await resolveConversationTarget(deps, 'app', app, { participantId: 'fallback' });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error).toContain('has no Teams identity');
  });

  it('resolves a raw conversation that belongs to the bot', async () => {
    const { deps, app } = setup({
      conversations: {
        'app:alice': {
          conversationId: 'conv-1',
          conversationType: 'personal',
          updatedAt: '2026-01-01T00:00:00.000Z',
        },
      },
    });
    expect(await resolveConversationTarget(deps, 'app', app, { conversationId: 'conv-1' })).toEqual(
      {
        ok: true,
        value: { conversationId: 'conv-1', key: 'app:alice', conversationType: 'personal' },
      },
    );
  });

  it('rejects an unknown raw conversation', async () => {
    const { deps, app } = setup();
    const result = await resolveConversationTarget(deps, 'app', app, { conversationId: 'conv-x' });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error).toContain('does not belong');
  });

  it('rejects an unknown participant', async () => {
    const { deps, app } = setup();
    const result = await resolveConversationTarget(deps, 'app', app, { participantId: 'ghost' });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error).toContain('not found');
  });

  it('uses the channel identity conversation id and stores a top-level record', async () => {
    const channel = {
      id: 'team-general',
      identities: [{ connector: 'teams-channel', externalId: '19:channel@thread.tacv2' }],
    };
    const { deps, app } = setup({
      participants: [
        { id: 'assistant', identities: [{ connector: 'teams-bot', externalId: 'app' }] },
        channel,
      ],
    });
    expect(
      await resolveConversationTarget(deps, 'app', app, { participantId: 'team-general' }),
    ).toEqual({
      ok: true,
      value: {
        conversationId: '19:channel@thread.tacv2',
        key: 'app:team-general:19:channel@thread.tacv2',
        conversationType: 'channel',
      },
    });
    expect(deps.state.conversations['app:team-general:19:channel@thread.tacv2']).toMatchObject({
      conversationId: '19:channel@thread.tacv2',
      conversationType: 'channel',
      externalId: '19:channel@thread.tacv2',
      channelId: '19:channel@thread.tacv2',
    });
  });

  it('prefers a channel identity over a group identity', async () => {
    const { deps, app } = setup({
      participants: [
        { id: 'assistant', identities: [{ connector: 'teams-bot', externalId: 'app' }] },
        {
          id: 'team-mixed',
          identities: [
            { connector: 'teams-group', externalId: '19:group@thread.v2' },
            { connector: 'teams-channel', externalId: '19:channel@thread.tacv2' },
          ],
        },
      ],
    });
    expect(
      await resolveConversationTarget(deps, 'app', app, { participantId: 'team-mixed' }),
    ).toEqual({
      ok: true,
      value: {
        conversationId: '19:channel@thread.tacv2',
        key: 'app:team-mixed:19:channel@thread.tacv2',
        conversationType: 'channel',
      },
    });
  });

  it('resolves a recorded channel thread by conversation id', async () => {
    const threadId = '19:channel@thread.tacv2;messageid=root';
    const { deps, app } = setup({
      conversations: {
        [`app:team-general:${threadId}`]: {
          conversationId: threadId,
          conversationType: 'channel',
          externalId: '19:channel@thread.tacv2',
          channelId: '19:channel@thread.tacv2',
          updatedAt: '2026-12-02T00:00:00.000Z',
        },
      },
    });
    expect(
      await resolveConversationTarget(deps, 'app', app, { conversationId: threadId }),
    ).toEqual({
      ok: true,
      value: {
        conversationId: threadId,
        key: `app:team-general:${threadId}`,
        conversationType: 'channel',
      },
    });
  });

  it('rejects a channel participant when channels are disabled', async () => {
    const channel = {
      id: 'team-general',
      identities: [{ connector: 'teams-channel', externalId: '19:channel@thread.tacv2' }],
    };
    const { deps, app } = setup({
      participants: [
        { id: 'assistant', identities: [{ connector: 'teams-bot', externalId: 'app' }] },
        channel,
      ],
    });
    deps.options = resolveOptions({ stateDir: '/tmp/x', tenantId: 'tenant-1', channels: false });
    const result = await resolveConversationTarget(deps, 'app', app, { participantId: 'team-general' });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error).toContain('channels are disabled');
    expect(deps.state.conversations['app:team-general:19:channel@thread.tacv2']).toBeUndefined();
  });

  it('uses a group route for a mixed participant when channels are disabled', async () => {
    const { deps, app } = setup({
      participants: [
        { id: 'assistant', identities: [{ connector: 'teams-bot', externalId: 'app' }] },
        {
          id: 'team-mixed',
          identities: [
            { connector: 'teams-channel', externalId: '19:channel@thread.tacv2' },
            { connector: 'teams-group', externalId: '19:g@thread.v2' },
          ],
        },
      ],
    });
    deps.options = resolveOptions({ stateDir: '/tmp/x', tenantId: 'tenant-1', channels: false });
    expect(
      await resolveConversationTarget(deps, 'app', app, { participantId: 'team-mixed' }),
    ).toEqual({
      ok: true,
      value: {
        conversationId: '19:g@thread.v2',
        key: 'app:team-mixed:19:g@thread.v2',
        conversationType: 'groupChat',
      },
    });
  });

  it('rejects a recorded channel conversation when channels are disabled', async () => {
    const threadId = '19:channel@thread.tacv2;messageid=root';
    const { deps, app } = setup({
      conversations: {
        [`app:team-general:${threadId}`]: {
          conversationId: threadId,
          conversationType: 'channel',
          externalId: '19:channel@thread.tacv2',
          channelId: '19:channel@thread.tacv2',
          updatedAt: '2026-12-02T00:00:00.000Z',
        },
      },
    });
    deps.options = resolveOptions({ stateDir: '/tmp/x', tenantId: 'tenant-1', channels: false });
    const result = await resolveConversationTarget(deps, 'app', app, { conversationId: threadId });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error).toContain('channels are disabled');
  });
});

describe('resolveMessageTarget', () => {
  it('resolves a message by Legion id', () => {
    const { deps } = setup({
      conversations: {
        'app:alice': {
          conversationId: 'conv-1',
          conversationType: 'personal',
          updatedAt: '2026-01-01T00:00:00.000Z',
        },
      },
    });
    recordMessage(
      deps.state,
      {
        appId: 'app',
        conversationId: 'conv-1',
        activityId: 'act-1',
        direction: 'inbound',
        legionMessageId: 'msg-1',
      },
      10,
    );
    expect(resolveMessageTarget(deps, 'app', { messageId: 'msg-1' })).toEqual({
      ok: true,
      value: {
        conversationId: 'conv-1',
        activityId: 'act-1',
        conversationType: 'personal',
      },
    });
  });

  it('resolves a message by recorded activity id', () => {
    const { deps } = setup();
    recordMessage(
      deps.state,
      {
        appId: 'app',
        conversationId: 'conv-1',
        activityId: 'act-1',
        direction: 'outbound',
      },
      10,
    );
    expect(resolveMessageTarget(deps, 'app', { messageId: 'act-1' })).toEqual({
      ok: true,
      value: { conversationId: 'conv-1', activityId: 'act-1' },
    });
  });

  it('accepts a raw activity id with a bot conversation', () => {
    const { deps } = setup({
      conversations: {
        'app:alice': {
          conversationId: 'conv-1',
          conversationType: 'personal',
          updatedAt: '2026-01-01T00:00:00.000Z',
        },
      },
    });
    expect(
      resolveMessageTarget(deps, 'app', { messageId: 'act-raw', conversationId: 'conv-1' }),
    ).toEqual({
      ok: true,
      value: { conversationId: 'conv-1', activityId: 'act-raw', conversationType: 'personal' },
    });
  });

  it('rejects a raw activity id with an unknown conversation', () => {
    const { deps } = setup();
    const result = resolveMessageTarget(deps, 'app', {
      messageId: 'act-raw',
      conversationId: 'conv-x',
    });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error).toContain('does not belong');
  });

  it('rejects a message recorded for another bot', () => {
    const { deps } = setup();
    recordMessage(
      deps.state,
      {
        appId: 'other',
        conversationId: 'conv-1',
        activityId: 'act-1',
        direction: 'inbound',
        legionMessageId: 'msg-1',
      },
      10,
    );
    const result = resolveMessageTarget(deps, 'app', { messageId: 'msg-1' });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error).toContain('another bot');
  });

  it('rejects an inbound Legion message when outbound is required', () => {
    const { deps } = setup();
    recordMessage(
      deps.state,
      {
        appId: 'app',
        conversationId: 'conv-1',
        activityId: 'act-1',
        direction: 'inbound',
        legionMessageId: 'msg-1',
      },
      10,
    );
    const result = resolveMessageTarget(deps, 'app', {
      messageId: 'msg-1',
      direction: 'outbound',
    });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error).toContain('was not sent by');
  });

  it('rejects an outbound Legion message when inbound is required', () => {
    const { deps } = setup();
    recordMessage(
      deps.state,
      {
        appId: 'app',
        conversationId: 'conv-1',
        activityId: 'act-1',
        direction: 'outbound',
        legionMessageId: 'msg-1',
      },
      10,
    );
    const result = resolveMessageTarget(deps, 'app', {
      messageId: 'msg-1',
      direction: 'inbound',
    });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error).toContain('is outbound, expected inbound');
  });

  it('rejects an inbound recorded activity id even when a conversation is supplied', () => {
    const { deps } = setup({
      conversations: {
        'app:alice': {
          conversationId: 'conv-1',
          conversationType: 'personal',
          updatedAt: '2026-01-01T00:00:00.000Z',
        },
      },
    });
    recordMessage(
      deps.state,
      {
        appId: 'app',
        conversationId: 'conv-1',
        activityId: 'act-in',
        direction: 'inbound',
      },
      10,
    );
    const result = resolveMessageTarget(deps, 'app', {
      messageId: 'act-in',
      conversationId: 'conv-1',
      direction: 'outbound',
    });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error).toContain('was not sent by');
  });

  it('keeps resolving inbound messages when no direction is required', () => {
    const { deps } = setup();
    recordMessage(
      deps.state,
      {
        appId: 'app',
        conversationId: 'conv-1',
        activityId: 'act-1',
        direction: 'inbound',
        legionMessageId: 'msg-1',
      },
      10,
    );
    expect(resolveMessageTarget(deps, 'app', { messageId: 'msg-1' })).toEqual({
      ok: true,
      value: { conversationId: 'conv-1', activityId: 'act-1' },
    });
  });

  it('rejects a recorded channel message when channels are disabled', () => {
    const threadId = '19:channel@thread.tacv2;messageid=root';
    const { deps } = setup({
      conversations: {
        [`app:team-general:${threadId}`]: {
          conversationId: threadId,
          conversationType: 'channel',
          externalId: '19:channel@thread.tacv2',
          channelId: '19:channel@thread.tacv2',
          updatedAt: '2026-12-02T00:00:00.000Z',
        },
      },
    });
    deps.options = resolveOptions({ stateDir: '/tmp/x', tenantId: 'tenant-1', channels: false });
    recordMessage(
      deps.state,
      {
        appId: 'app',
        conversationId: threadId,
        activityId: 'act-channel',
        direction: 'outbound',
      },
      10,
    );
    const result = resolveMessageTarget(deps, 'app', { messageId: 'act-channel' });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error).toContain('channels are disabled');
  });

  it('exposes stored group types for raw conversation and message targets', async () => {
    const { deps, app } = setup({
      conversations: {
        'app:team-eng:19:g@thread.v2': {
          conversationId: '19:g@thread.v2',
          conversationType: 'groupChat',
          updatedAt: '2026-01-01T00:00:00.000Z',
        },
      },
    });
    expect(
      await resolveConversationTarget(deps, 'app', app, { conversationId: '19:g@thread.v2' }),
    ).toMatchObject({
      ok: true,
      value: { conversationId: '19:g@thread.v2', conversationType: 'groupChat' },
    });
    recordMessage(
      deps.state,
      {
        appId: 'app',
        conversationId: '19:g@thread.v2',
        activityId: 'act-group',
        direction: 'outbound',
      },
      10,
    );
    expect(resolveMessageTarget(deps, 'app', { messageId: 'act-group' })).toMatchObject({
      ok: true,
      value: { conversationId: '19:g@thread.v2', conversationType: 'groupChat' },
    });
  });
});
