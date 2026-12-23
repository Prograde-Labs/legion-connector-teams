// src/inbound.test.ts
import { describe, expect, it, vi } from 'vitest';
import { handleInbound } from './inbound.js';
import { emptyState } from './state.js';
import { resolveOptions } from './options.js';
import type { BotEntry, CollectiveLike } from './directory.js';
import type { ConnectorContext, StreamChunk } from '@legion-collective/core';
import { rememberPendingPair } from './pairing.js';
import { deliverMessage } from './outbound.js';
import { TypingActivityInput } from '@microsoft/teams.api';

function setup(participants: Array<Record<string, unknown>> = []) {
  const state = emptyState();
  const save = vi.fn(async () => undefined);
  const callTool = vi.fn(async (): Promise<{ result: { status: string; error?: string }; conversationId: string }> =>
    ({ result: { status: 'success' }, conversationId: 'c' }));
  const streamTool = vi.fn(async () => ({
    conversationId: 'conv-1',
    gen: (async function* (): AsyncGenerator<StreamChunk> {
      yield { type: 'text_delta', delta: 'Hi' };
      yield { type: 'stream:done', result: { status: 'success', data: { conversationId: 'thread-1' } } };
    })(),
  }));
  const collective = {
    list: () => participants,
    get: (id: string) => participants.find((p) => p.id === id),
    findByIdentity: vi.fn((connector: string, externalId: string) =>
      participants.find((p) =>
        (p.identities as Array<{ connector: string; externalId: string }> | undefined)?.some(
          (i) => i.connector === connector && i.externalId === externalId,
        ),
      )),
  } as unknown as CollectiveLike;
  const bot: BotEntry = {
    participantId: 'assistant', name: 'Assistant', appId: 'app',
    credentials: { appId: 'app', clientSecret: 's', tenantId: 't' },
  };
  return {
    state, save, callTool, streamTool, collective, bot,
    ctx: { callTool, streamTool, registry: { setActive: vi.fn() } } as unknown as ConnectorContext,
  };
}

const activity = (text: string, aad = 'aad-1') => ({
  from: { id: '29:1', name: 'Alice', aadObjectId: aad },
  conversation: { id: 'conv-1', conversationType: 'personal' },
  channelData: { tenant: { id: 't' } },
  serviceUrl: 'https://smba.trafficmanager.net/teams/',
  text,
});

const groupActivity = (text: string, overrides: Record<string, unknown> = {}) => ({
  from: { id: '29:1', name: 'Alice', aadObjectId: 'aad-1' },
  recipient: { id: 'bot-1' },
  conversation: { id: '19:group@thread.v2', conversationType: 'groupChat', name: 'Engineering' },
  channelData: { tenant: { id: 't' } },
  serviceUrl: 'https://smba.trafficmanager.net/teams/',
  entities: [
    { type: 'mention', text: '<at>Assistant</at>', mentioned: { id: 'bot-1', name: 'Assistant' } },
  ],
  text,
  ...overrides,
});

const channelActivity = (text: string, overrides: Record<string, unknown> = {}) => ({
  id: 'msg-root',
  from: { id: '29:1', name: 'Alice', aadObjectId: 'aad-1' },
  recipient: { id: 'bot-1' },
  conversation: { id: '19:channel@thread.tacv2', conversationType: 'channel', name: 'General' },
  channelData: {
    tenant: { id: 't' },
    channel: { id: '19:channel@thread.tacv2', name: 'General', type: 'standard' },
    team: { id: 'team-1', name: 'Engineering' },
    replyChain: { id: 'msg-root' },
  },
  serviceUrl: 'https://smba.trafficmanager.net/teams/',
  entities: [
    { type: 'mention', text: '<at>Assistant</at>', mentioned: { id: 'bot-1', name: 'Assistant' } },
  ],
  text,
  ...overrides,
});

const captureReply = () => vi.fn(async (_value: unknown) => undefined);

const finalResponseStream = (response: string) => ({
  conversationId: 'conv-1',
  gen: (async function* (): AsyncGenerator<StreamChunk> {
    yield { type: 'stream:done', result: { status: 'success', data: { response } } };
  })(),
});
const label = { entities: [expect.objectContaining({ additionalType: ['AIGeneratedContent'] })] };
const alice = { id: 'alice', identities: [{ connector: 'teams', externalId: 'aad-1' }] };
const provisionedUserDefaults = {
  groups: ['teams-users'],
  contacts: [],
  contactGroups: ['assistants'],
  workspaceRoot: 'teams',
  tools: {
    communicate: { policy: 'auto' as const, scope: { to: { enum: ['helpdesk'] } } },
    compact_conversation: 'requires_approval' as const,
  },
};
const baseUserTools = {
  communicate: 'auto',
  approval_response: 'auto',
  list_conversations: 'auto',
  get_conversation: 'auto',
  query_usage: 'auto',
  compact_conversation: 'auto',
};
const autoProvisionCases = [
  {
    conversation: 'personal chat',
    message: activity('hello', 'aad-7'),
    id: 'teams-alice-1j42jy',
    name: 'Alice',
    connector: 'teams',
    externalId: 'aad-7',
  },
  {
    conversation: 'group chat',
    message: groupActivity('hello'),
    id: 'teams-group-engineering-eqrgnh',
    name: 'Engineering',
    connector: 'teams-group',
    externalId: '19:group@thread.v2',
  },
  {
    conversation: 'channel',
    message: channelActivity('hello'),
    id: 'teams-channel-general-crajtp',
    name: '#General (Engineering)',
    connector: 'teams-channel',
    externalId: '19:channel@thread.tacv2',
  },
];

function inboundDeps(s: ReturnType<typeof setup>, options = {}) {
  return { ...s, stateStore: { save: s.save } as never,
    options: resolveOptions({ stateDir: '/tmp/x', typingIntervalMs: 0, ...options }) };
}

describe('handleInbound', () => {
  it.each([
    [{ conversation: { conversationType: 'meeting', id: 'meeting-1' } }, 'Only personal chats, group chats, and channels are supported.'],
    [{ conversation: { id: 'conv-1' } }, 'Only personal chats, group chats, and channels are supported.'],
    [{ channelData: { tenant: { id: 'other' } } }, 'This bot is not available in your tenant.'],
    [{ channelData: undefined }, 'This bot is not available in your tenant.'],
  ] as const)('rejects unsupported chat or tenant data before resolving identity', async (override, text) => {
    const s = setup([alice]);
    const send = captureReply();
    await handleInbound(inboundDeps(s), { activity: { ...activity('hello'), ...override }, send });
    expect(send).toHaveBeenCalledOnce();
    expect(send).toHaveBeenCalledWith(expect.objectContaining({ text }));
    expect(s.collective.findByIdentity).not.toHaveBeenCalled();
    expect(s.save).not.toHaveBeenCalled();
  });

  it('rejects group chats when groupChats is disabled', async () => {
    const s = setup([alice]);
    const send = captureReply();
    await handleInbound(
      inboundDeps(s, { groupChats: false }),
      { activity: groupActivity('hello'), send },
    );
    expect(send).toHaveBeenCalledWith(expect.objectContaining({ text: 'Only personal chats and channels are supported.' }));
    expect(s.collective.findByIdentity).not.toHaveBeenCalled();
  });

  it('lets a registered actor redeem a pending user’s code', async () => {
    const s = setup([alice]);
    const send = captureReply();
    const deps = inboundDeps(s);
    await handleInbound(deps, { activity: activity('hello', 'aad-9'), send });
    const [code] = Object.keys(s.state.pendingPairs);
    await handleInbound(deps, { activity: activity(`/pair ${code} bob`), send });
    expect(s.callTool).toHaveBeenCalledOnce();
    expect(s.callTool).toHaveBeenCalledWith('alice', 'pair', {
      participantId: 'bob', connector: 'teams', externalId: 'aad-9',
    });
    expect(s.state.pendingPairs[code]).toBeUndefined();
    expect(send).toHaveBeenLastCalledWith(expect.objectContaining({ text: expect.stringContaining('Paired bob'), ...label }));
  });

  it('creates a participant when a registered actor redeems a code without a target', async () => {
    const s = setup([alice]);
    const send = captureReply();
    const deps = inboundDeps(s);
    await handleInbound(deps, { activity: activity('hello', 'aad-9'), send });
    const [code] = Object.keys(s.state.pendingPairs);
    await handleInbound(deps, { activity: activity(`/pair ${code}`), send });
    expect(s.callTool).toHaveBeenCalledWith('operator', 'create_user', expect.objectContaining({
      name: 'Alice',
      tools: expect.objectContaining({ communicate: 'auto', approval_response: 'auto' }),
    }));
    expect(s.callTool).toHaveBeenCalledWith('alice', 'pair', expect.objectContaining({
      connector: 'teams', externalId: 'aad-9',
    }));
    expect(s.state.pendingPairs[code]).toBeUndefined();
    expect(send).toHaveBeenLastCalledWith(expect.objectContaining({
      text: expect.stringContaining('Created the participant'),
      ...label,
    }));
  });

  it('replies Empty message. for blank personal text', async () => {
    const s = setup([alice]);
    const send = captureReply();
    await handleInbound(inboundDeps(s), { activity: activity('   '), send });
    expect(send).toHaveBeenCalledWith(expect.objectContaining({ text: 'Empty message.', ...label }));
    expect(s.streamTool).not.toHaveBeenCalled();
  });

  it('isolates fallback senders and does not let them redeem pairing codes', async () => {
    const s = setup([alice]);
    const send = captureReply();
    const deps = inboundDeps(s, { unknownUserPolicy: 'fallback', fallbackUserId: 'alice' });
    for (const aad of ['aad-8', 'aad-9']) {
      await handleInbound(deps, { activity: { ...activity('hello', aad), conversation: {
        id: `conv-${aad}`, conversationType: 'personal',
      } }, send });
    }
    expect(s.state.conversations).toMatchObject({
      'app:alice:aad-8': { conversationId: 'conv-aad-8' },
      'app:alice:aad-9': { conversationId: 'conv-aad-9' },
    });
    expect(s.state.legionConversations).toEqual({ 'app:alice:aad-8': 'thread-1', 'app:alice:aad-9': 'thread-1' });
    expect(s.streamTool).toHaveBeenNthCalledWith(2, 'alice', 'communicate', expect.objectContaining({ conversationId: undefined }));
    await handleInbound(deps, { activity: activity('/new', 'aad-8'), send });
    expect(s.state.legionConversations).toEqual({ 'app:alice:aad-9': 'thread-1' });
    const code = rememberPendingPair(
      s.state, { appId: 'app', connector: 'teams', externalId: 'aad-7' }, 600,
    );
    await handleInbound(deps, { activity: activity(`/pair ${code} bob`, 'aad-8'), send });
    expect(s.callTool).not.toHaveBeenCalled();
    expect(s.state.pendingPairs[code]).toBeDefined();
  });

  it('streams communicate for a resolved user and stores state', async () => {
    const s = setup([
      { id: 'alice', name: 'Alice', type: 'user', tools: {}, status: 'active',
        identities: [{ connector: 'teams', externalId: 'aad-1' }] },
    ]);
    const send = vi.fn(async (_value: unknown) => undefined);
    await handleInbound(
      { bot: s.bot, ctx: s.ctx, collective: s.collective, state: s.state,
        stateStore: { save: s.save } as never, options: resolveOptions({ stateDir: '/tmp/x' }) },
      { activity: activity('hello'), send },
    );
    expect(s.streamTool).toHaveBeenCalledWith('alice', 'communicate', expect.objectContaining({
      to: 'assistant', message: 'hello',
    }));
    expect(s.state.legionConversations['app:alice']).toBe('thread-1');
    await handleInbound(inboundDeps(s), { activity: activity('second turn'), send });
    expect(s.streamTool).toHaveBeenNthCalledWith(2, 'alice', 'communicate', expect.objectContaining({ conversationId: 'thread-1' }));
    expect(s.state.conversations['app:alice'].conversationId).toBe('conv-1');
    expect(s.save).toHaveBeenCalled();
  });

  it('persists the returned thread even when the tool card edit fails', async () => {
    const s = setup([alice]);
    s.streamTool.mockResolvedValueOnce({
      conversationId: 'outer',
      gen: (async function* (): AsyncGenerator<StreamChunk> {
        yield { type: 'tool_call_start', index: 0, id: 't1', name: 'search' };
        yield { type: 'tool_call_args_delta', index: 0, delta: 'query' };
        yield { type: 'stream:done', result: { status: 'success', data: { conversationId: 'thread-2' } } };
      })(),
    });
    const send = vi.fn(async (value: unknown) => {
      if ((value as { id?: string }).id) throw new Error('card edit failed');
      return { id: 'card-1' };
    });
    const log = vi.spyOn(console, 'error').mockImplementation(() => {});
    try {
      await handleInbound(inboundDeps(s, { toolDisplay: 'cards' }), { activity: activity('hello'), send });
      expect(s.save).toHaveBeenCalledTimes(2);
      expect(s.save).toHaveBeenLastCalledWith(expect.objectContaining({ legionConversations: { 'app:alice': 'thread-2' } }));
    } finally { log.mockRestore(); }
  });

  it('keeps the stored thread when an error result lacks a thread id', async () => {
    const s = setup([alice]);
    s.state.legionConversations['app:alice'] = 'old-thread';
    s.streamTool.mockResolvedValueOnce({
      conversationId: 'outer',
      gen: (async function* (): AsyncGenerator<StreamChunk> {
        yield { type: 'stream:done', result: { status: 'error', error: 'failed' } };
      })(),
    });
    await handleInbound(inboundDeps(s), { activity: activity('hello'), send: captureReply() });
    expect(s.state.legionConversations['app:alice']).toBe('old-thread');
  });

  it('issues a pairing code for an unknown user', async () => {
    const s = setup();
    let release!: () => void;
    s.save.mockImplementationOnce(() => new Promise<undefined>((resolve) => { release = () => resolve(undefined); }));
    const send = vi.fn(async (_value: unknown) => {
      expect(s.save).toHaveBeenCalledOnce();
      expect(Object.keys(s.state.pendingPairs)).toHaveLength(1);
    });
    const handled = handleInbound(
      { bot: s.bot, ctx: s.ctx, collective: s.collective, state: s.state,
        stateStore: { save: s.save } as never, options: resolveOptions({ stateDir: '/tmp/x' }) },
      { activity: activity('hello', 'aad-9'), send },
    );
    expect(send).not.toHaveBeenCalled();
    release();
    await handled;
    expect(send).toHaveBeenCalledWith(expect.objectContaining({ text: expect.stringMatching(/Not registered/), ...label }));
    expect(Object.keys(s.state.pendingPairs)).toHaveLength(1);
  });

  it('renders the account request card for an eligible pairing DM', async () => {
    const s = setup();
    const send = captureReply();
    const prompt = vi.fn((_requester, _name, code: string) => ({
      type: 'AdaptiveCard' as const, version: '1.4' as const,
      body: [{ type: 'TextBlock', text: `Request a Legion account (${code})` }],
    }) as never);
    await handleInbound(
      { ...inboundDeps(s), accountRequestPrompt: prompt },
      { activity: activity('hello', 'aad-9'), send },
    );

    const [code, pending] = Object.entries(s.state.pendingPairs)[0];
    expect(pending).toMatchObject({ appId: 'app', connector: 'teams', externalId: 'aad-9' });
    expect(prompt).toHaveBeenCalledWith(
      { appId: 'app', tenantId: 't', externalId: 'aad-9', conversationId: 'conv-1' },
      'Alice',
      code,
    );
    expect(send).toHaveBeenCalledOnce();
    expect(send).toHaveBeenCalledWith(expect.objectContaining({
      attachments: [expect.objectContaining({
        contentType: 'application/vnd.microsoft.card.adaptive',
        content: expect.objectContaining({
          body: [expect.objectContaining({ text: `Request a Legion account (${code})` })],
        }),
      })],
      ...label,
    }));
  });

  it('keeps the code-only pairing text when no request prompt is configured', async () => {
    const s = setup();
    const send = captureReply();
    const prompt = vi.fn();
    await handleInbound(
      { ...inboundDeps(s), accountRequestPrompt: undefined },
      { activity: activity('hello', 'aad-9'), send },
    );
    expect(prompt).not.toHaveBeenCalled();
    expect(send).toHaveBeenCalledWith(expect.objectContaining({
      text: expect.stringMatching(/Not registered.*\/pair [2-9A-HJ-NP-Z]{6}/),
      ...label,
    }));
  });

  it('falls back to the code-only text when the request card cannot be sent', async () => {
    const s = setup();
    const send = vi.fn()
      .mockRejectedValueOnce(new Error('card send failed'))
      .mockResolvedValue(undefined);
    const log = vi.spyOn(console, 'error').mockImplementation(() => {});
    const prompt = vi.fn(() => ({ type: 'AdaptiveCard', version: '1.4', body: [] }) as never);
    try {
      await handleInbound(
        { ...inboundDeps(s), accountRequestPrompt: prompt },
        { activity: activity('hello', 'aad-9'), send },
      );
      expect(send).toHaveBeenCalledTimes(2);
      expect(send).toHaveBeenLastCalledWith(expect.objectContaining({
        text: expect.stringMatching(/Not registered.*\/pair [2-9A-HJ-NP-Z]{6}/),
        ...label,
      }));
    } finally { log.mockRestore(); }
  });

  it.each([
    ['a resolved DM', [alice], activity('hello')],
    ['group onboarding', [alice], groupActivity('hello')],
    ['channel onboarding', [alice], channelActivity('hello')],
    ['auto-provision', [alice], activity('hello', 'aad-7')],
  ] as const)('does not invoke the request prompt for %s', async (_name, participants, message) => {
    const s = setup(participants as unknown as Array<Record<string, unknown>>);
    const send = captureReply();
    const prompt = vi.fn();
    const options = _name === 'auto-provision' ? { unknownUserPolicy: 'auto-provision' } : {};
    await handleInbound(
      { ...inboundDeps(s, options), accountRequestPrompt: prompt },
      { activity: message, send },
    );
    expect(prompt).not.toHaveBeenCalled();
  });

  it('handles /new without calling communicate', async () => {
    const s = setup([
      { id: 'alice', name: 'Alice', type: 'user', tools: {}, status: 'active',
        identities: [{ connector: 'teams', externalId: 'aad-1' }] },
    ]);
    s.state.legionConversations['app:alice'] = 'old';
    const send = vi.fn(async (_value: unknown) => undefined);
    await handleInbound(
      { bot: s.bot, ctx: s.ctx, collective: s.collective, state: s.state,
        stateStore: { save: s.save } as never, options: resolveOptions({ stateDir: '/tmp/x' }) },
      { activity: activity('/new'), send },
    );
    expect(s.state.legionConversations['app:alice']).toBeUndefined();
    expect(s.streamTool).not.toHaveBeenCalled();
  });

  it('sends the conversation picker card for /switch', async () => {
    const s = setup([alice]);
    const send = vi.fn(async () => undefined);
    await handleInbound(inboundDeps(s), { activity: activity('/switch'), send });
    expect(send).toHaveBeenCalledWith(expect.objectContaining({
      attachments: [expect.objectContaining({
        contentType: 'application/vnd.microsoft.card.adaptive',
      })],
    }));
  });

  it('sends a typing indicator while handling a command', async () => {
    const s = setup([alice]);
    const send = vi.fn(async () => undefined);
    await handleInbound(
      inboundDeps(s, { typingIntervalMs: 60_000 }),
      { activity: activity('/new'), send },
    );
    expect(send).toHaveBeenCalledWith(expect.any(TypingActivityInput));
  });

  it('tells rejected users how to obtain access', async () => {
    const s = setup();
    const send = vi.fn(async (_value: unknown) => undefined);
    await handleInbound(
      { ...s, stateStore: { save: s.save } as never,
        options: resolveOptions({ stateDir: '/tmp/x', unknownUserPolicy: 'reject' }) },
      { activity: activity('hello'), send },
    );
    expect(send.mock.calls[0][0]).toHaveProperty('text', expect.stringMatching(/aad-1.*administrator.*register/i));
  });

  it.each(['', '   '])('falls back to the Teams ID for blank AAD ID %j', async (aad) => {
    const s = setup([{ id: 'alice', name: 'Alice', type: 'user', tools: {}, status: 'active',
      identities: [{ connector: 'teams', externalId: '29:1' }] }]);
    const send = vi.fn(async (_value: unknown) => undefined);
    await handleInbound(
      { ...s, stateStore: { save: s.save } as never, options: resolveOptions({ stateDir: '/tmp/x' }) },
      { activity: activity('hello', aad), send },
    );
    expect(s.streamTool).toHaveBeenCalledWith('alice', 'communicate', expect.anything());
  });

  it.each([
    ['create_user', 'pending_approval'], ['pair', 'pending_approval'],
    ['create_user', 'error'], ['pair', 'error'], ['modify_user', 'error'],
  ])('surfaces approval pending at %s for status %s', async (stage, status) => {
    const s = setup(stage === 'modify_user' ? [{ id: 'teams-alice-1j42jy', type: 'user' }] : []);
    if (stage === 'pair') s.callTool.mockResolvedValueOnce({ result: { status: 'success' }, conversationId: 'c' });
    s.callTool.mockResolvedValueOnce({ result: { status, error: 'Policy requires_approval' }, conversationId: 'c' });
    const send = vi.fn(async (_value: unknown) => undefined);
    await handleInbound(
      { ...s, stateStore: { save: s.save } as never,
        options: resolveOptions({ stateDir: '/tmp/x', unknownUserPolicy: 'auto-provision' }) },
      { activity: activity('hello', 'aad-7'), send },
    );
    expect(send.mock.calls[0][0]).toHaveProperty('text', expect.stringMatching(/approval.*pending/i));
    expect(s.streamTool).not.toHaveBeenCalled();
    expect(s.callTool).toHaveBeenCalledTimes(stage === 'pair' ? 2 : 1);
  });

  it('retries pairing without recreating an already provisioned user', async () => {
    const s = setup([{
      id: 'teams-alice-1j42jy', name: 'Alice', type: 'user', status: 'active',
      tools: { search: 'auto', communicate: 'requires_approval' },
    }]);
    const send = vi.fn(async (_value: unknown) => undefined);
    await handleInbound(
      { ...s, stateStore: { save: s.save } as never,
        options: resolveOptions({ stateDir: '/tmp/x', unknownUserPolicy: 'auto-provision' }) },
      { activity: activity('hello', 'aad-7'), send },
    );
    expect(s.callTool).toHaveBeenCalledTimes(2);
    expect(s.callTool).toHaveBeenNthCalledWith(1, 'operator', 'modify_user', {
      id: 'teams-alice-1j42jy', tools: {
        search: 'auto',
        communicate: 'auto',
        approval_response: 'auto',
        list_conversations: 'auto',
        get_conversation: 'auto',
        query_usage: 'auto',
        compact_conversation: 'auto',
      },
    });
    expect(s.callTool).toHaveBeenNthCalledWith(2, 'operator', 'pair', expect.objectContaining({
      participantId: 'teams-alice-1j42jy', externalId: 'aad-7',
    }));
    expect(send.mock.calls[0][0]).toHaveProperty('text', expect.stringMatching(/Welcome/));
  });

  it.each([
    { type: 'user', identities: [{ connector: 'teams', externalId: 'someone-else' }] },
    { type: 'agent', identities: [] },
  ])('rejects an existing conflicting participant: $type', async (participant) => {
    const s = setup([{ id: 'teams-alice-1j42jy', name: 'Alice', status: 'active', ...participant }]);
    const send = vi.fn(async (_value: unknown) => undefined);
    await handleInbound(
      { ...s, stateStore: { save: s.save } as never,
        options: resolveOptions({ stateDir: '/tmp/x', unknownUserPolicy: 'auto-provision' }) },
      { activity: activity('hello', 'aad-7'), send },
    );
    expect(s.callTool).not.toHaveBeenCalled();
    expect(send).toHaveBeenCalledWith(
      expect.objectContaining({ text: 'Participant teams-alice-1j42jy is already in use; ask an administrator to pair you.' }),
    );
    expect(s.ctx.registry.setActive).not.toHaveBeenCalled();
  });

  it.each(['create_user', 'pair'])('reports a rejected %s call without resolving the sender', async (stage) => {
    const s = setup();
    if (stage === 'pair') s.callTool.mockResolvedValueOnce({ result: { status: 'success' }, conversationId: 'c' });
    s.callTool.mockRejectedValueOnce(new Error('tool unavailable'));
    const send = vi.fn(async (_value: unknown) => undefined);
    await handleInbound(
      { ...s, stateStore: { save: s.save } as never,
        options: resolveOptions({ stateDir: '/tmp/x', unknownUserPolicy: 'auto-provision' }) },
      { activity: activity('hello'), send },
    );
    expect(send.mock.calls[0][0]).toHaveProperty('text', `${stage === 'pair' ? 'Pairing' : 'Provisioning'} failed: tool unavailable`);
    expect(s.streamTool).not.toHaveBeenCalled();
    expect(s.ctx.registry.setActive).not.toHaveBeenCalled();
  });
});

describe.each(autoProvisionCases)('auto-provision in a $conversation', ({ message, id, name, connector, externalId }) => {
  it.each([
    { template: 'omitted', defaults: undefined, settings: { tools: baseUserTools } },
    {
      template: 'configured',
      defaults: provisionedUserDefaults,
      settings: {
        ...provisionedUserDefaults,
        tools: { ...baseUserTools, ...provisionedUserDefaults.tools },
      },
    },
  ])('creates and pairs a participant with the template $template', async ({ defaults, settings }) => {
    const s = setup([alice]);
    const send = captureReply();
    await handleInbound(
      inboundDeps(s, { unknownUserPolicy: 'auto-provision', provisionedUserDefaults: defaults }),
      { activity: message, send },
    );
    expect(s.callTool).toHaveBeenCalledTimes(2);
    expect(s.callTool).toHaveBeenNthCalledWith(1, 'operator', 'create_user', { id, name, ...settings });
    expect(s.callTool).toHaveBeenNthCalledWith(2, 'operator', 'pair', { participantId: id, connector, externalId });
    expect(send.mock.calls[0][0]).toHaveProperty('text', expect.stringMatching(/Welcome/));
    expect(s.streamTool).not.toHaveBeenCalled();
  });

  it('pairs an existing user without refreshing its settings when a template is configured', async () => {
    const s = setup([alice, { id, name, type: 'user', status: 'active', tools: { communicate: 'requires_approval' } }]);
    const send = captureReply();
    await handleInbound(
      inboundDeps(s, { unknownUserPolicy: 'auto-provision', provisionedUserDefaults }),
      { activity: message, send },
    );
    expect(s.callTool).toHaveBeenCalledOnce();
    expect(s.callTool).toHaveBeenCalledWith('operator', 'pair', {
      participantId: id, connector, externalId,
    });
    expect(send.mock.calls[0][0]).toHaveProperty('text', expect.stringMatching(/Welcome/));
    expect(s.streamTool).not.toHaveBeenCalled();
  });
});

describe('handleInbound group chats', () => {
  const group = {
    id: 'team-eng', name: 'Engineering', type: 'user', tools: {}, status: 'active',
    identities: [{ connector: 'teams-group', externalId: '19:group@thread.v2' }],
  };

  it('communicates as the group participant with attribution', async () => {
    const s = setup([alice, group]);
    const send = captureReply();
    await handleInbound(inboundDeps(s), { activity: groupActivity('hello'), send });
    const key = 'app:team-eng:19:group@thread.v2';
    expect(s.streamTool).toHaveBeenCalledWith('team-eng', 'communicate', expect.objectContaining({
      to: 'assistant',
      message: '[Alice]: hello',
      conversationId: undefined,
    }));
    expect(s.state.conversations[key]).toMatchObject({
      conversationId: '19:group@thread.v2',
      conversationType: 'groupChat',
      externalId: '19:group@thread.v2',
      name: 'Engineering',
    });
    expect(s.state.legionConversations[key]).toBe('thread-1');
    expect(s.state.legionConversationTargets['thread-1']).toBe(key);
    expect(s.ctx.registry.setActive).toHaveBeenCalledWith('team-eng', 'teams');
  });

  it('preserves mentions when the activity has no recipient', async () => {
    const s = setup([alice, group]);
    const send = captureReply();
    const activity = groupActivity('<at>Assistant</at> <at>Bob</at> please review', {
      recipient: undefined,
      entities: [
        { type: 'mention', text: '<at>Assistant</at>', mentioned: { id: 'bot-1', name: 'Assistant' } },
        { type: 'mention', text: '<at>Bob</at>', mentioned: { id: 'human-2', name: 'Bob' } },
      ],
    });
    await handleInbound(inboundDeps(s), { activity, send });
    expect(s.streamTool).toHaveBeenCalledWith('team-eng', 'communicate', expect.objectContaining({
      message: '[Alice]: <at>Assistant</at> <at>Bob</at> please review',
    }));
  });

  it('removes only the bot mention and preserves human mentions', async () => {
    const s = setup([alice, group]);
    const send = captureReply();
    const activity = groupActivity('<at>Assistant</at> <at>Bob</at> please review', {
      entities: [
        { type: 'mention', text: '<at>Assistant</at>', mentioned: { id: 'bot-1', name: 'Assistant' } },
        { type: 'mention', text: '<at>Bob</at>', mentioned: { id: 'human-2', name: 'Bob' } },
      ],
    });
    await handleInbound(inboundDeps(s), { activity, send });
    expect(s.streamTool).toHaveBeenCalledWith('team-eng', 'communicate', expect.objectContaining({
      message: '[Alice]: <at>Bob</at> please review',
    }));
  });

  it('sends an empty message for a bare mention', async () => {
    const s = setup([alice, group]);
    const send = captureReply();
    await handleInbound(inboundDeps(s), { activity: groupActivity('<at>Assistant</at>'), send });
    expect(s.streamTool).toHaveBeenCalledWith('team-eng', 'communicate', expect.objectContaining({
      message: '',
    }));
    expect(send).not.toHaveBeenCalledWith(expect.objectContaining({ text: 'Empty message.' }));
  });

  it('can disable attribution', async () => {
    const s = setup([alice, group]);
    await handleInbound(
      inboundDeps(s, { groupSenderPrefix: null }),
      { activity: groupActivity('hello'), send: captureReply() },
    );
    expect(s.streamTool).toHaveBeenCalledWith('team-eng', 'communicate', expect.objectContaining({
      message: 'hello',
    }));
  });

  it('issues a pairing code for an unknown group', async () => {
    const s = setup([alice]);
    const send = captureReply();
    await handleInbound(inboundDeps(s), { activity: groupActivity('hello'), send });
    const [code, pending] = Object.entries(s.state.pendingPairs)[0];
    expect(pending).toMatchObject({
      appId: 'app', connector: 'teams-group', externalId: '19:group@thread.v2',
    });
    expect(send).toHaveBeenCalledWith(expect.objectContaining({
      text: expect.stringMatching(/isn't registered.*Group ID: 19:group@thread\.v2/),
    }));
    expect(s.streamTool).not.toHaveBeenCalled();
    expect(code).toMatch(/^[2-9A-HJ-NP-Z]{6}$/);
  });

  it('tells a rejected group how to register', async () => {
    const s = setup([alice]);
    const send = captureReply();
    await handleInbound(
      inboundDeps(s, { unknownUserPolicy: 'reject' }),
      { activity: groupActivity('hello'), send },
    );
    expect(send).toHaveBeenCalledWith(expect.objectContaining({
      text: expect.stringMatching(/19:group@thread\.v2.*administrator/i),
    }));
  });

  it('isolates fallback group conversations by conversation id', async () => {
    const s = setup([alice, { id: 'operator', name: 'Operator', type: 'user', tools: {}, status: 'active' }]);
    const deps = inboundDeps(s, { unknownUserPolicy: 'fallback', fallbackUserId: 'operator' });
    const send = captureReply();
    s.streamTool
      .mockResolvedValueOnce({
        conversationId: 'conv-1',
        gen: (async function* (): AsyncGenerator<StreamChunk> {
          yield { type: 'text_delta', delta: 'Hi' };
          yield { type: 'stream:done', result: { status: 'success', data: { conversationId: 'thread-g1' } } };
        })(),
      })
      .mockResolvedValueOnce({
        conversationId: 'conv-1',
        gen: (async function* (): AsyncGenerator<StreamChunk> {
          yield { type: 'text_delta', delta: 'Hi' };
          yield { type: 'stream:done', result: { status: 'success', data: { conversationId: 'thread-g2' } } };
        })(),
      });
    for (const conversationId of ['19:g1@thread.v2', '19:g2@thread.v2']) {
      await handleInbound(deps, {
        activity: groupActivity('hello', {
          conversation: { id: conversationId, conversationType: 'groupChat', name: conversationId },
        }),
        send,
      });
    }
    expect(s.streamTool).toHaveBeenNthCalledWith(1, 'operator', 'communicate', expect.objectContaining({
      message: '[Alice]: hello',
    }));
    expect(s.state.conversations).toMatchObject({
      'app:operator:19:g1@thread.v2': { conversationId: '19:g1@thread.v2' },
      'app:operator:19:g2@thread.v2': { conversationId: '19:g2@thread.v2' },
    });
    expect(s.state.legionConversationTargets).toEqual({
      'thread-g1': 'app:operator:19:g1@thread.v2',
      'thread-g2': 'app:operator:19:g2@thread.v2',
    });
  });

  it('handles /new on the group key without calling communicate', async () => {
    const s = setup([alice, group]);
    const key = 'app:team-eng:19:group@thread.v2';
    s.state.legionConversations[key] = 'old';
    s.state.legionConversationTargets['old'] = key;
    const send = captureReply();
    await handleInbound(inboundDeps(s), { activity: groupActivity('/new'), send });
    expect(s.state.legionConversations[key]).toBeUndefined();
    expect(s.state.legionConversationTargets['old']).toBeUndefined();
    expect(s.streamTool).not.toHaveBeenCalled();
  });

  it('runs /pair as the typing human in a group', async () => {
    const s = setup([alice, group]);
    const code = rememberPendingPair(
      s.state,
      { appId: 'app', connector: 'teams-group', externalId: '19:other@thread.v2' },
      600,
    );
    await handleInbound(inboundDeps(s), {
      activity: groupActivity(`/pair ${code} team-other`),
      send: captureReply(),
    });
    expect(s.callTool).toHaveBeenCalledWith('alice', 'pair', {
      participantId: 'team-other',
      connector: 'teams-group',
      externalId: '19:other@thread.v2',
    });
    expect(s.state.pendingPairs[code]).toBeUndefined();
  });

  it('rejects /pair from an unregistered human in a group', async () => {
    const s = setup([group]);
    const code = rememberPendingPair(
      s.state,
      { appId: 'app', connector: 'teams-group', externalId: '19:other@thread.v2' },
      600,
    );
    const send = captureReply();
    await handleInbound(inboundDeps(s), {
      activity: groupActivity(`/pair ${code} team-other`),
      send,
    });
    expect(s.callTool).not.toHaveBeenCalled();
    expect(send).toHaveBeenCalledWith(expect.objectContaining({
      text: 'Only registered users can redeem pairing codes.',
    }));
    expect(s.state.pendingPairs[code]).toBeDefined();
  });
});

describe('handleInbound outbound mentions', () => {
  const bob = {
    id: 'bob', name: 'Bob', type: 'user', tools: {}, status: 'active',
    identities: [{ connector: 'teams', externalId: 'aad-bob' }],
  };
  const group = {
    id: 'team-eng', name: 'Engineering', type: 'user', tools: {}, status: 'active',
    identities: [{ connector: 'teams-group', externalId: '19:group@thread.v2' }],
  };
  const channel = {
    id: 'team-general', name: 'General', type: 'user', tools: {}, status: 'active',
    identities: [{ connector: 'teams-channel', externalId: '19:channel@thread.tacv2' }],
  };

  it.each([
    { label: 'group chat', makeActivity: groupActivity, participant: group },
    { label: 'channel', makeActivity: channelActivity, participant: channel },
  ])('resolves mentions in $label replies', async ({ makeActivity, participant }) => {
    const s = setup([alice, participant, bob]);
    s.streamTool.mockResolvedValueOnce(finalResponseStream('Hi @bob'));
    const send = captureReply();
    await handleInbound(inboundDeps(s, { channelReplyHint: null }), {
      activity: makeActivity('hello'), send,
    });
    const activity = send.mock.calls.at(-1)?.[0] as {
      text?: string;
      entities?: Array<Record<string, unknown>>;
    };
    expect(activity.text).toBe('Hi <at>Bob</at>');
    expect(activity.entities).toContainEqual({
      type: 'mention',
      text: '<at>Bob</at>',
      mentioned: { id: 'aad-bob', name: 'Bob', role: 'user' },
    });
  });

  it('keeps mention tokens literal in personal replies', async () => {
    const s = setup([alice, bob]);
    s.streamTool.mockResolvedValueOnce(finalResponseStream('Hi @bob'));
    const send = captureReply();
    await handleInbound(inboundDeps(s), { activity: activity('hello'), send });
    const sent = send.mock.calls.at(-1)?.[0] as {
      text?: string;
      entities?: Array<{ type?: string }>;
    };
    expect(sent.text).toBe('Hi @bob');
    expect(sent.entities?.some((entity) => entity.type === 'mention')).toBe(false);
  });

  it('does not resolve mentions in command replies', async () => {
    const s = setup([alice, group, bob]);
    const send = captureReply();
    await handleInbound(inboundDeps(s), {
      activity: groupActivity('/whoami', {
        from: { id: '29:1', name: '@bob', aadObjectId: 'aad-1' },
      }),
      send,
    });
    const sent = send.mock.calls.at(-1)?.[0] as {
      text?: string;
      entities?: Array<{ type?: string }>;
    };
    expect(sent.text).toContain('Sender: @bob');
    expect(sent.text).not.toContain('<at>');
    expect(sent.entities?.some((entity) => entity.type === 'mention')).toBe(false);
  });
});

describe('handleInbound message records', () => {
  it('records inbound and outbound message ids after a turn', async () => {
    const s = setup([
      alice,
      { id: 'assistant', identities: [{ connector: 'teams-bot', externalId: 'app' }] },
    ]);
    s.streamTool = vi.fn(async () => ({
      conversationId: 'conv-1',
      gen: (async function* (): AsyncGenerator<StreamChunk> {
        yield { type: 'text_delta', delta: 'Answer' };
        yield {
          type: 'stream:done',
          result: {
            status: 'success',
            data: { conversationId: 'thread-1', storedMessageId: 'msg-1' },
          },
        };
      })(),
    }));
    const ctx = { ...s.ctx, streamTool: s.streamTool } as unknown as ConnectorContext;
    const stream = {
      emit() {},
      update() {},
      async close() {
        return { id: 'act-out-1' };
      },
    };

    await handleInbound(
      { ...inboundDeps(s), ctx },
      { activity: { ...activity('hello'), id: 'act-in-1' }, send: captureReply(), stream },
    );

    expect(s.state.messages['app:act-in-1']).toMatchObject({
      direction: 'inbound',
      legionMessageId: 'msg-1',
      conversationId: 'conv-1',
    });
    expect(s.state.messages['app:act-out-1']).toMatchObject({
      direction: 'outbound',
      conversationId: 'conv-1',
    });
    expect(s.save).toHaveBeenCalled();
  });
});

describe('handleInbound channels', () => {
  const channelId = '19:channel@thread.tacv2';
  const channel = {
    id: 'team-general', name: 'General', type: 'user', tools: {}, status: 'active',
    identities: [{ connector: 'teams-channel', externalId: channelId }],
  };

  it('communicates as the channel participant with attribution and a reply hint', async () => {
    const s = setup([alice, channel]);
    const send = captureReply();
    await handleInbound(inboundDeps(s), { activity: channelActivity('hello'), send });
    const key = `app:team-general:${channelId};messageid=msg-root`;
    expect(s.streamTool).toHaveBeenCalledWith('team-general', 'communicate', expect.objectContaining({
      to: 'assistant',
      message: '[Alice]: hello',
      conversationId: undefined,
    }));
    expect(s.state.conversations[key]).toMatchObject({
      conversationId: `${channelId};messageid=msg-root`,
      conversationType: 'channel',
      externalId: channelId,
      channelId,
      channelName: 'General',
      channelType: 'standard',
      teamId: 'team-1',
      teamName: 'Engineering',
      rootMessageId: 'msg-root',
    });
    expect(s.state.legionConversations[key]).toBe('thread-1');
    expect(s.state.legionConversationTargets['thread-1']).toBe(key);
    expect(s.ctx.registry.setActive).toHaveBeenCalledWith('team-general', 'teams');
  });

  it('uses the same thread key for a top-level post and a thread reply', async () => {
    const s = setup([alice, channel]);
    const send = captureReply();
    const threadId = `${channelId};messageid=msg-root`;
    await handleInbound(inboundDeps(s), { activity: channelActivity('hello'), send });
    await handleInbound(inboundDeps(s), {
      activity: channelActivity('follow-up', {
        id: 'msg-reply',
        conversation: { id: threadId, conversationType: 'channel' },
        channelData: {
          tenant: { id: 't' },
          channel: { id: channelId, name: 'General', type: 'standard' },
          team: { id: 'team-1', name: 'Engineering' },
          replyChain: { id: 'msg-root' },
        },
      }),
      send,
    });
    const key = `app:team-general:${threadId}`;
    expect(s.state.conversations[key]).toMatchObject({ conversationId: threadId });
    expect(s.streamTool).toHaveBeenNthCalledWith(2, 'team-general', 'communicate', expect.objectContaining({
      conversationId: 'thread-1',
    }));
  });

  it('ignores a channel message that does not mention the bot', async () => {
    const s = setup([alice, channel]);
    const send = captureReply();
    await handleInbound(inboundDeps(s), {
      activity: channelActivity('hello', {
        entities: [
          { type: 'mention', text: '<at>Bob</at>', mentioned: { id: 'human-2', name: 'Bob' } },
        ],
      }),
      send,
    });
    expect(send).not.toHaveBeenCalled();
    expect(s.streamTool).not.toHaveBeenCalled();
    expect(s.save).not.toHaveBeenCalled();
  });

  it('rejects private and shared channels', async () => {
    const s = setup([alice, channel]);
    for (const type of ['private', 'shared']) {
      const send = captureReply();
      await handleInbound(inboundDeps(s), {
        activity: channelActivity('hello', {
          channelData: {
            tenant: { id: 't' },
            channel: { id: channelId, name: 'General', type },
            team: { id: 'team-1', name: 'Engineering' },
            replyChain: { id: 'msg-root' },
          },
        }),
        send,
      });
      expect(send).toHaveBeenCalledWith(expect.objectContaining({
        text: 'Only standard channels are supported.',
      }));
    }
    expect(s.streamTool).not.toHaveBeenCalled();
  });

  it('rejects a channel activity without a channel or thread id', async () => {
    const s = setup([alice, channel]);
    const send = captureReply();
    await handleInbound(inboundDeps(s), {
      activity: channelActivity('hello', {
        channelData: { tenant: { id: 't' }, team: { id: 'team-1' } },
      }),
      send,
    });
    expect(send).toHaveBeenCalledWith(expect.objectContaining({
      text: 'Unable to read the channel conversation.',
    }));
    expect(s.streamTool).not.toHaveBeenCalled();
  });

  it('rejects a bare channel conversation id without a reply chain root', async () => {
    const s = setup([alice, channel]);
    const send = captureReply();
    await handleInbound(inboundDeps(s), {
      activity: channelActivity('hello', {
        conversation: { id: channelId, conversationType: 'channel' },
        channelData: {
          tenant: { id: 't' },
          channel: { id: channelId, name: 'General', type: 'standard' },
          team: { id: 'team-1', name: 'Engineering' },
        },
      }),
      send,
    });
    expect(send).toHaveBeenCalledWith(expect.objectContaining({
      text: 'Unable to read the channel conversation.',
    }));
    expect(s.state.conversations[`app:team-general:${channelId}`]).toBeUndefined();
    expect(s.save).not.toHaveBeenCalled();
    expect(s.streamTool).not.toHaveBeenCalled();
  });

  it('rejects channels when channels is disabled', async () => {
    const s = setup([alice, channel]);
    const send = captureReply();
    await handleInbound(
      inboundDeps(s, { channels: false }),
      { activity: channelActivity('hello'), send },
    );
    expect(send).toHaveBeenCalledWith(expect.objectContaining({
      text: 'Only personal chats and group chats are supported.',
    }));
    expect(s.streamTool).not.toHaveBeenCalled();
  });

  it('issues a pairing code for an unknown channel', async () => {
    const s = setup([alice]);
    const send = captureReply();
    await handleInbound(inboundDeps(s), { activity: channelActivity('hello'), send });
    const [code, pending] = Object.entries(s.state.pendingPairs)[0];
    expect(pending).toMatchObject({
      appId: 'app', connector: 'teams-channel', externalId: channelId,
    });
    expect(send).toHaveBeenCalledWith(expect.objectContaining({
      text: expect.stringMatching(/isn't registered.*Channel ID: 19:channel@thread\.tacv2/),
    }));
    expect(s.streamTool).not.toHaveBeenCalled();
    expect(code).toMatch(/^[2-9A-HJ-NP-Z]{6}$/);
  });

  it('tells a rejected channel how to register', async () => {
    const s = setup([alice]);
    const send = captureReply();
    await handleInbound(
      inboundDeps(s, { unknownUserPolicy: 'reject' }),
      { activity: channelActivity('hello'), send },
    );
    expect(send).toHaveBeenCalledWith(expect.objectContaining({
      text: expect.stringMatching(/19:channel@thread\.tacv2.*administrator/i),
    }));
  });

  it('isolates fallback channel conversations by thread', async () => {
    const s = setup([alice, { id: 'operator', name: 'Operator', type: 'user', tools: {}, status: 'active' }]);
    const deps = inboundDeps(s, { unknownUserPolicy: 'fallback', fallbackUserId: 'operator' });
    const send = captureReply();
    s.streamTool
      .mockResolvedValueOnce({
        conversationId: 'conv-1',
        gen: (async function* (): AsyncGenerator<StreamChunk> {
          yield { type: 'text_delta', delta: 'Hi' };
          yield { type: 'stream:done', result: { status: 'success', data: { conversationId: 'thread-c1' } } };
        })(),
      })
      .mockResolvedValueOnce({
        conversationId: 'conv-1',
        gen: (async function* (): AsyncGenerator<StreamChunk> {
          yield { type: 'text_delta', delta: 'Hi' };
          yield { type: 'stream:done', result: { status: 'success', data: { conversationId: 'thread-c2' } } };
        })(),
      });
    for (const root of ['root-1', 'root-2']) {
      await handleInbound(deps, {
        activity: channelActivity('hello', {
          id: root,
          channelData: {
            tenant: { id: 't' },
            channel: { id: channelId, name: 'General', type: 'standard' },
            team: { id: 'team-1', name: 'Engineering' },
            replyChain: { id: root },
          },
        }),
        send,
      });
    }
    expect(s.streamTool).toHaveBeenNthCalledWith(1, 'operator', 'communicate', expect.objectContaining({
      message: '[Alice]: hello',
    }));
    expect(s.state.conversations).toMatchObject({
      [`app:operator:${channelId};messageid=root-1`]: { conversationId: `${channelId};messageid=root-1` },
      [`app:operator:${channelId};messageid=root-2`]: { conversationId: `${channelId};messageid=root-2` },
    });
    expect(s.state.legionConversationTargets).toEqual({
      'thread-c1': `app:operator:${channelId};messageid=root-1`,
      'thread-c2': `app:operator:${channelId};messageid=root-2`,
    });
  });

  it('handles /new on the channel thread key without calling communicate', async () => {
    const s = setup([alice, channel]);
    const key = `app:team-general:${channelId};messageid=msg-root`;
    s.state.legionConversations[key] = 'old';
    s.state.legionConversationTargets['old'] = key;
    const send = captureReply();
    await handleInbound(inboundDeps(s), { activity: channelActivity('/new'), send });
    expect(s.state.legionConversations[key]).toBeUndefined();
    expect(s.state.legionConversationTargets['old']).toBeUndefined();
    expect(s.streamTool).not.toHaveBeenCalled();
  });

  it('runs /pair as the typing human in a channel', async () => {
    const s = setup([alice, channel]);
    const code = rememberPendingPair(
      s.state,
      { appId: 'app', connector: 'teams-channel', externalId: '19:other@thread.tacv2' },
      600,
    );
    await handleInbound(inboundDeps(s), {
      activity: channelActivity(`/pair ${code} team-other`),
      send: captureReply(),
    });
    expect(s.callTool).toHaveBeenCalledWith('alice', 'pair', {
      participantId: 'team-other',
      connector: 'teams-channel',
      externalId: '19:other@thread.tacv2',
    });
    expect(s.state.pendingPairs[code]).toBeUndefined();
  });

  it('continues the originating conversation for the first reply to each proactive post', async () => {
    const assistant = {
      id: 'assistant', name: 'Assistant', type: 'agent', tools: {}, status: 'active',
      identities: [{ connector: 'teams-bot', externalId: 'app' }],
    };
    const s = setup([alice, channel, assistant]);
    const activityIds = ['root-a', 'root-b'];
    let sent = 0;
    const outboundSend = vi.fn(async () => ({ id: activityIds[sent++] }));
    const apps = {
      ownerOf: (appId: string) => (appId === 'app' ? 'assistant' : undefined),
      getByAppId: () => ({
        send: outboundSend,
        api: { conversations: { create: vi.fn() } },
      }),
    };
    const outboundDeps = {
      collective: s.collective,
      state: s.state,
      stateStore: { save: s.save } as never,
      apps: apps as never,
      options: resolveOptions({ stateDir: '/tmp/x' }),
    };
    await deliverMessage(outboundDeps as never, {
      senderId: 'assistant', recipientId: 'team-general', conversationId: 'legion-a', content: 'first',
    });
    await deliverMessage(outboundDeps as never, {
      senderId: 'assistant', recipientId: 'team-general', conversationId: 'legion-b', content: 'second',
    });
    expect(s.state.messages['app:root-a']).toMatchObject({ legionConversationId: 'legion-a' });
    expect(s.state.messages['app:root-b']).toMatchObject({ legionConversationId: 'legion-b' });
    // The bare top-level mapping now points at the most recent post.
    expect(s.state.legionConversations[`app:team-general:${channelId}`]).toBe('legion-b');

    const replyTo = (root: string, text: string) => channelActivity(text, {
      id: `reply-${root}`,
      conversation: { id: channelId, conversationType: 'channel' },
      channelData: {
        tenant: { id: 't' },
        channel: { id: channelId, name: 'General', type: 'standard' },
        team: { id: 'team-1', name: 'Engineering' },
        replyChain: { id: root },
      },
    });

    s.streamTool.mockResolvedValueOnce({
      conversationId: 'conv-1',
      gen: (async function* (): AsyncGenerator<StreamChunk> {
        yield { type: 'text_delta', delta: 'B' };
        yield { type: 'stream:done', result: { status: 'success', data: { conversationId: 'thread-b' } } };
      })(),
    });
    await handleInbound(inboundDeps(s), {
      activity: replyTo('root-b', 'reply to second'),
      send: captureReply(),
    });
    expect(s.streamTool).toHaveBeenLastCalledWith('team-general', 'communicate', expect.objectContaining({
      conversationId: 'legion-b',
    }));

    s.streamTool.mockResolvedValueOnce({
      conversationId: 'conv-1',
      gen: (async function* (): AsyncGenerator<StreamChunk> {
        yield { type: 'text_delta', delta: 'A' };
        yield { type: 'stream:done', result: { status: 'success', data: { conversationId: 'thread-a' } } };
      })(),
    });
    await handleInbound(inboundDeps(s), {
      activity: replyTo('root-a', 'reply to first'),
      send: captureReply(),
    });
    expect(s.streamTool).toHaveBeenLastCalledWith('team-general', 'communicate', expect.objectContaining({
      conversationId: 'legion-a',
    }));
  });

  it('appends the default reply hint to the final channel text', async () => {
    const s = setup([alice, channel]);
    const send = captureReply();
    await handleInbound(inboundDeps(s), { activity: channelActivity('hello'), send });
    expect(send).toHaveBeenLastCalledWith(expect.objectContaining({
      text: 'Hi\n\nReply with @Assistant to continue this thread.',
    }));
  });

  it('expands a custom reply hint and disables it with null', async () => {
    const s = setup([alice, channel]);
    const custom = captureReply();
    await handleInbound(
      inboundDeps(s, { channelReplyHint: 'Ping @{bot}.' }),
      { activity: channelActivity('hello'), send: custom },
    );
    expect(custom).toHaveBeenLastCalledWith(expect.objectContaining({
      text: 'Hi\n\nPing @Assistant.',
    }));

    const disabled = captureReply();
    await handleInbound(
      inboundDeps(s, { channelReplyHint: null }),
      { activity: channelActivity('hello'), send: disabled },
    );
    expect(disabled).toHaveBeenLastCalledWith(expect.objectContaining({ text: 'Hi' }));
  });
});
