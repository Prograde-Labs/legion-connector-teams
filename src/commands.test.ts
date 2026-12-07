// src/commands.test.ts
import { describe, expect, it, vi } from 'vitest';
import { handleCommand } from './commands.js';
import { emptyState } from './state.js';
import { resolveOptions } from './options.js';
import { rememberPendingPair } from './pairing.js';
import type { ConnectorContext } from '@legion-collective/core';
import type { IAdaptiveCard } from '@microsoft/teams.cards';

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

function deps(text: string, overrides: Record<string, unknown> = {}) {
  const sent: string[] = [];
  const cards: IAdaptiveCard[] = [];
  const callTool = vi.fn(async () => ({ result: { status: 'success' }, conversationId: 'c' }));
  const collective = {
    list: vi.fn(() => []),
    get: vi.fn(() => undefined),
    findByIdentity: vi.fn(() => undefined),
  };
  return {
    sent,
    cards,
    callTool,
    collective,
    deps: {
      appId: 'app',
      participantId: 'alice',
      aadObjectId: 'aad-1',
      text,
      state: emptyState(),
      collective,
      ctx: { callTool } as unknown as ConnectorContext,
      options: resolveOptions({ stateDir: '/tmp/x' }),
      send: async (value: string) => { sent.push(value); },
      sendCard: async (card: IAdaptiveCard) => { cards.push(card); },
      ...overrides,
    },
  };
}

describe('commands', () => {
  it('allows only one in-flight pairing for a code', async () => {
    const { deps: d, sent } = deps('/pair');
    const code = rememberPendingPair(d.state, { appId: 'app', connector: 'teams', externalId: 'aad-1' }, 600);
    let finish!: () => void;
    const wait = new Promise<void>((resolve) => { finish = resolve; });
    const callTool = vi.fn(async () => {
      await wait;
      return { result: { status: 'success' }, conversationId: 'c' };
    });
    const ctx = { callTool } as unknown as ConnectorContext;
    const first = handleCommand({ ...d, ctx, text: `/pair ${code} bob` });
    const second = handleCommand({ ...d, ctx, text: `/pair ${code.toLowerCase()} charlie` });
    try {
      expect(callTool).toHaveBeenCalledOnce();
      expect(sent).toContain('Pairing already in progress.');
    } finally {
      finish();
      await Promise.all([first, second]);
    }
  });

  it('releases the in-flight code after a tool exception', async () => {
    const { deps: d, callTool } = deps('/pair');
    const code = rememberPendingPair(d.state, { appId: 'app', connector: 'teams', externalId: 'aad-1' }, 600);
    callTool.mockImplementationOnce(async () => { throw new Error('tool unavailable'); });
    const request = { ...d, text: `/pair ${code} bob` };
    await expect(handleCommand(request)).rejects.toThrow('tool unavailable');
    expect(d.state.pendingPairs[code]).toBeDefined();
    await expect(handleCommand(request)).resolves.toBe(true);
    expect(callTool).toHaveBeenCalledTimes(2);
    expect(d.state.pendingPairs[code]).toBeUndefined();
  });

  it('clears the Legion conversation on /new', async () => {
    const { deps: d, sent } = deps('/new');
    d.state.legionConversations['app:alice'] = 'legacy';
    await expect(handleCommand(d)).resolves.toBe(true);
    expect(d.state.legionConversations['app:alice']).toBeUndefined();
    expect(sent[0]).toMatch(/new conversation/i);
  });

  it('pairs an explicit target without creating or modifying a user when a template is configured', async () => {
    const { deps: d, callTool, sent } = deps('/pair ABCDEF bob', {
      options: resolveOptions({ provisionedUserDefaults }),
    });
    rememberPendingPair(d.state, { appId: 'app', connector: 'teams', externalId: 'aad-9' }, 600);
    const code = Object.keys(d.state.pendingPairs)[0];
    await handleCommand({ ...d, text: `/pair ${code} bob` });
    expect(callTool).toHaveBeenCalledOnce();
    expect(callTool).toHaveBeenCalledWith('alice', 'pair', {
      participantId: 'bob',
      connector: 'teams',
      externalId: 'aad-9',
    });
    expect(sent[0]).toMatch(/Paired bob/);
    expect(d.state.pendingPairs[code]).toBeUndefined();
  });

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
  ])('creates a participant for code-only /pair with the template $template', async ({ defaults, settings }) => {
    const { deps: d, callTool, sent } = deps('/pair', {
      options: resolveOptions({ provisionedUserDefaults: defaults }),
    });
    const code = rememberPendingPair(
      d.state,
      { appId: 'app', connector: 'teams', externalId: 'aad-9', name: 'Alice', displayName: 'Alice' },
      600,
    );
    await handleCommand({ ...d, text: `/pair ${code}` });
    const createdId = expect.stringMatching(/^teams-alice-/);
    expect(callTool).toHaveBeenCalledWith('operator', 'create_user', {
      id: createdId,
      name: 'Alice',
      ...settings,
    });
    expect(callTool).toHaveBeenCalledWith('alice', 'pair', {
      participantId: createdId,
      connector: 'teams',
      externalId: 'aad-9',
    });
    expect(sent[0]).toMatch(/Paired teams-alice-.* with Teams identity aad-9\. Created the participant\./);
    expect(d.state.pendingPairs[code]).toBeUndefined();
  });

  it('pairs an existing participant for code-only /pair without refreshing configured defaults', async () => {
    const { deps: d, collective, callTool, sent } = deps('/pair', {
      options: resolveOptions({ provisionedUserDefaults }),
    });
    const code = rememberPendingPair(
      d.state,
      { appId: 'app', connector: 'teams', externalId: 'aad-9', name: 'Alice', displayName: 'Alice' },
      600,
    );
    const get = vi.fn((id: string) => ({
      id, type: 'user', status: 'active', tools: { communicate: 'requires_approval' },
    }));
    await handleCommand({ ...d, collective: { ...collective, get }, text: `/pair ${code}` });
    expect(callTool).toHaveBeenCalledOnce();
    expect(callTool).toHaveBeenCalledWith('alice', 'pair', {
      participantId: expect.stringMatching(/^teams-alice-/),
      connector: 'teams',
      externalId: 'aad-9',
    });
    expect(sent[0]).toMatch(/^Paired teams-alice-.* with Teams identity aad-9\.$/);
    expect(d.state.pendingPairs[code]).toBeUndefined();
  });

  it('shows the /pair syntax when no code is supplied', async () => {
    const { deps: d, sent } = deps('/pair');
    await handleCommand(d);
    expect(sent[0]).toBe(
      'Usage: `/pair <code> [participant-id]` — omit the participant ID to create one.',
    );
  });

  it('refuses to auto-create over a participant with another Teams identity', async () => {
    const { deps: d, callTool, sent } = deps('/pair');
    const code = rememberPendingPair(
      d.state,
      { appId: 'app', connector: 'teams', externalId: 'aad-9', name: 'Alice', displayName: 'Alice' },
      600,
    );
    const collective = {
      list: vi.fn(() => []),
      get: vi.fn(() => ({
        id: 'teams-alice-1',
        type: 'user',
        status: 'active',
        identities: [{ connector: 'teams', externalId: 'aad-other' }],
      })),
      findByIdentity: vi.fn(() => undefined),
    };
    await handleCommand({ ...d, collective, text: `/pair ${code}` });
    expect(callTool).not.toHaveBeenCalled();
    expect(sent[0]).toMatch(/already in use/);
    expect(d.state.pendingPairs[code]).toBeDefined();
  });

  it.each([
    ['error', 'not authorized', /not authorized/],
    ['pending_approval', undefined, /awaiting approval/],
    ['error', 'Authorization: requires_approval', /awaiting approval/],
  ])('retains the code on %s', async (status, error, message) => {
    const { deps: d, sent } = deps('/pair');
    const code = rememberPendingPair(d.state, { appId: 'app', connector: 'teams', externalId: 'aad-1' }, 600);
    const callTool = vi.fn(async () => ({ result: { status, error }, conversationId: 'c' }));
    await handleCommand({ ...d, text: `/pair ${code.toLowerCase()} bob`, ctx: { callTool } as unknown as ConnectorContext });
    expect(callTool).toHaveBeenCalledOnce();
    expect(d.state.pendingPairs[code]).toBeDefined();
    expect(sent[0]).toMatch(message);
  });

  it.each(['2000-01-01T00:00:00.000Z', 'invalid'])('removes an invalid expiry %s without calling the tool', async (expiresAt) => {
    const { deps: d, callTool } = deps('/pair ABC234 bob');
    d.state.pendingPairs['ABC234'] = {
      appId: 'app', connector: 'teams', externalId: 'aad-1', expiresAt,
    };
    await handleCommand(d);
    expect(callTool).not.toHaveBeenCalled();
    expect(d.state.pendingPairs['ABC234']).toBeUndefined();
  });

  it('does not consume a code belonging to another bot', async () => {
    const { deps: d, callTool } = deps('/pair');
    const code = rememberPendingPair(d.state, { appId: 'other-app', connector: 'teams', externalId: 'aad-1' }, 600);
    await handleCommand({ ...d, text: `/pair ${code} bob` });
    expect(callTool).not.toHaveBeenCalled();
    expect(d.state.pendingPairs[code]).toBeDefined();
  });

  it('uses pairingParticipantId when configured', async () => {
    const { deps: d, callTool } = deps('/pair', {
      options: resolveOptions({ stateDir: '/tmp/x', pairingParticipantId: 'pairing-agent' }),
    });
    rememberPendingPair(d.state, { appId: 'app', connector: 'teams', externalId: 'aad-1' }, 600);
    const code = Object.keys(d.state.pendingPairs)[0];
    await handleCommand({ ...d, text: `/pair ${code} bob` });
    expect(callTool).toHaveBeenCalledWith('pairing-agent', 'pair', expect.anything());
  });

  it('reports an invalid code', async () => {
    const { deps: d, sent, callTool } = deps('/pair NOPE bob');
    await handleCommand(d);
    expect(callTool).not.toHaveBeenCalled();
    expect(sent[0]).toMatch(/invalid or expired/);
  });

  it('returns false for plain text', async () => {
    await expect(handleCommand(deps('hello').deps)).resolves.toBe(false);
  });

  it('clears the group conversation and its target map entry on /new', async () => {
    const { deps: d, sent } = deps('/new', {
      participantId: 'team-eng',
      isGroup: true,
      conversationKey: 'app:team-eng:19:g@thread.v2',
      conversationId: '19:g@thread.v2',
    });
    d.state.legionConversations['app:team-eng:19:g@thread.v2'] = 'legion-1';
    d.state.legionConversationTargets['legion-1'] = 'app:team-eng:19:g@thread.v2';
    await expect(handleCommand(d)).resolves.toBe(true);
    expect(d.state.legionConversations['app:team-eng:19:g@thread.v2']).toBeUndefined();
    expect(d.state.legionConversationTargets['legion-1']).toBeUndefined();
    expect(sent[0]).toMatch(/new conversation/i);
  });

  it('shows group identity details on /whoami', async () => {
    const { deps: d, sent } = deps('/whoami', {
      participantId: 'team-eng',
      senderName: 'Alice',
      isGroup: true,
      conversationKey: 'app:team-eng:19:g@thread.v2',
      conversationId: '19:g@thread.v2',
    });
    await expect(handleCommand(d)).resolves.toBe(true);
    expect(sent[0]).toContain('Participant: team-eng');
    expect(sent[0]).toContain('Group conversation ID: 19:g@thread.v2');
    expect(sent[0]).toContain('Sender: Alice');
    expect(sent[0]).toContain('Bot app: app');
  });

  it('runs /pair as the typing human in a group and uses the pending group identity', async () => {
    const { deps: d, callTool, sent } = deps('/pair', {
      participantId: 'team-eng',
      senderParticipantId: 'alice',
      isGroup: true,
      conversationKey: 'app:team-eng:19:g@thread.v2',
      conversationId: '19:g@thread.v2',
    });
    const code = rememberPendingPair(
      d.state,
      { appId: 'app', connector: 'teams-group', externalId: '19:g@thread.v2' },
      600,
    );
    await handleCommand({ ...d, text: `/pair ${code} team-eng` });
    expect(callTool).toHaveBeenCalledWith('alice', 'pair', {
      participantId: 'team-eng',
      connector: 'teams-group',
      externalId: '19:g@thread.v2',
    });
    expect(sent[0]).toMatch(/Paired team-eng with Teams group identity 19:g@thread\.v2/);
    expect(d.state.pendingPairs[code]).toBeUndefined();
  });

  it('runs /pair as the registered human in a fallback group', async () => {
    const { deps: d, callTool, sent } = deps('/pair', {
      participantId: 'operator',
      senderParticipantId: 'alice',
      isFallback: true,
      isGroup: true,
      conversationKey: 'app:operator:19:g@thread.v2',
      conversationId: '19:g@thread.v2',
    });
    const code = rememberPendingPair(
      d.state,
      { appId: 'app', connector: 'teams-group', externalId: '19:g@thread.v2' },
      600,
    );
    await handleCommand({ ...d, text: `/pair ${code} team-eng` });
    expect(callTool).toHaveBeenCalledWith('alice', 'pair', {
      participantId: 'team-eng',
      connector: 'teams-group',
      externalId: '19:g@thread.v2',
    });
    expect(sent[0]).toMatch(/Paired team-eng/);
    expect(d.state.pendingPairs[code]).toBeUndefined();
  });

  it('still blocks /pair in a personal fallback chat', async () => {
    const { deps: d, callTool, sent } = deps('/pair', {
      participantId: 'alice',
      senderParticipantId: 'alice',
      isFallback: true,
    });
    const code = rememberPendingPair(
      d.state,
      { appId: 'app', connector: 'teams', externalId: 'aad-9' },
      600,
    );
    await handleCommand({ ...d, text: `/pair ${code} bob` });
    expect(callTool).not.toHaveBeenCalled();
    expect(sent[0]).toBe('Only registered users can redeem pairing codes.');
    expect(d.state.pendingPairs[code]).toBeDefined();
  });

  it('lists the new commands and group scoping in /help', async () => {
    const { deps: d, sent } = deps('/help', { isGroup: true });
    await expect(handleCommand(d)).resolves.toBe(true);
    expect(sent[0]).toContain('`/switch` — list and switch to an existing conversation');
    expect(sent[0]).toContain('`/switch <conversation-id>` — switch directly');
    expect(sent[0]).toContain('`/compact [instruction]` — summarize/compact this conversation');
    expect(sent[0]).toContain('`/context` — show usage and context details');
    expect(sent[0]).toContain(
      '`/pair <code> [participant-id]` — pair a pending Teams identity; omit the participant ID to create one',
    );
    expect(sent[0]).toContain(
      'In a group chat, /new, /switch, /compact, and /context act on the group; /pair runs as you.',
    );
  });

  it('rejects /pair from an unregistered human in a group', async () => {
    const { deps: d, callTool, sent } = deps('/pair', {
      participantId: 'team-eng',
      isGroup: true,
      conversationKey: 'app:team-eng:19:g@thread.v2',
      conversationId: '19:g@thread.v2',
    });
    const code = rememberPendingPair(
      d.state,
      { appId: 'app', connector: 'teams-group', externalId: '19:g@thread.v2' },
      600,
    );
    await handleCommand({ ...d, text: `/pair ${code} team-eng` });
    expect(callTool).not.toHaveBeenCalled();
    expect(sent[0]).toBe('Only registered users can redeem pairing codes.');
    expect(d.state.pendingPairs[code]).toBeDefined();
  });

  it('sends the conversation picker card on /switch', async () => {
    const { deps: d, cards } = deps('/switch');
    const callTool = vi.fn(async () => ({
      result: { status: 'success', data: { conversations: [
        { id: 'legion-1', resolvedTitle: 'First', messageCount: 3,
          updatedAt: '2026-11-24T00:00:00.000Z', status: 'active' },
      ] } },
      conversationId: 'c',
    }));
    await handleCommand({ ...d, ctx: { callTool } as unknown as ConnectorContext });
    expect(callTool).toHaveBeenCalledWith('alice', 'list_conversations', {
      participantId: 'alice',
      status: 'active',
    });
    expect(cards).toHaveLength(1);
    expect(JSON.stringify(cards[0])).toContain('First');
  });

  it('switches directly to a conversation id and cleans the old target', async () => {
    const { deps: d, sent } = deps('/switch legion-2');
    d.state.legionConversations['app:alice'] = 'legion-1';
    d.state.legionConversationTargets['legion-1'] = 'app:alice';
    const callTool = vi.fn(async () => ({
      result: { status: 'success', data: { conversations: [
        { id: 'legion-2', resolvedTitle: 'Second', messageCount: 2,
          updatedAt: '2026-11-25T00:00:00.000Z', status: 'active' },
      ] } },
      conversationId: 'c',
    }));
    await handleCommand({ ...d, ctx: { callTool } as unknown as ConnectorContext });
    expect(d.state.legionConversations['app:alice']).toBe('legion-2');
    expect(d.state.legionConversationTargets['legion-1']).toBeUndefined();
    expect(d.state.legionConversationTargets['legion-2']).toBe('app:alice');
    expect(sent[0]).toBe('Switched to Second (2 messages).');
  });

  it('reports the current conversation on a direct switch', async () => {
    const { deps: d, sent } = deps('/switch legion-1');
    d.state.legionConversations['app:alice'] = 'legion-1';
    const callTool = vi.fn(async () => ({
      result: { status: 'success', data: { conversations: [
        { id: 'legion-1', resolvedTitle: 'First', messageCount: 3,
          updatedAt: '2026-11-24T00:00:00.000Z', status: 'active' },
      ] } },
      conversationId: 'c',
    }));
    await handleCommand({ ...d, ctx: { callTool } as unknown as ConnectorContext });
    expect(sent[0]).toBe('Already on First.');
  });

  it('reports an unknown conversation id', async () => {
    const { deps: d, sent } = deps('/switch missing');
    const callTool = vi.fn(async () => ({
      result: { status: 'success', data: { conversations: [] } },
      conversationId: 'c',
    }));
    await handleCommand({ ...d, ctx: { callTool } as unknown as ConnectorContext });
    expect(sent[0]).toBe('Conversation not found. Use /switch to list active conversations.');
  });

  it('reports a listing failure', async () => {
    const { deps: d, sent } = deps('/switch');
    const callTool = vi.fn(async () => ({
      result: { status: 'error', error: 'not authorized' },
      conversationId: 'c',
    }));
    await handleCommand({ ...d, ctx: { callTool } as unknown as ConnectorContext });
    expect(sent[0]).toBe('Unable to list conversations: not authorized');
  });

  it('uses the group key for /switch in a group chat', async () => {
    const { deps: d, sent } = deps('/switch legion-2', {
      participantId: 'team-eng',
      isGroup: true,
      conversationKey: 'app:team-eng:19:g@thread.v2',
      conversationId: '19:g@thread.v2',
    });
    d.state.legionConversations['app:team-eng:19:g@thread.v2'] = 'legion-1';
    d.state.legionConversationTargets['legion-1'] = 'app:team-eng:19:g@thread.v2';
    const callTool = vi.fn(async () => ({
      result: { status: 'success', data: { conversations: [
        { id: 'legion-2', resolvedTitle: 'Second', messageCount: 2,
          updatedAt: '2026-11-25T00:00:00.000Z', status: 'active' },
      ] } },
      conversationId: 'c',
    }));
    await handleCommand({ ...d, ctx: { callTool } as unknown as ConnectorContext });
    expect(callTool).toHaveBeenCalledWith('team-eng', 'list_conversations', expect.anything());
    expect(d.state.legionConversations['app:team-eng:19:g@thread.v2']).toBe('legion-2');
    expect(d.state.legionConversationTargets['legion-1']).toBeUndefined();
    expect(d.state.legionConversationTargets['legion-2']).toBe('app:team-eng:19:g@thread.v2');
    expect(sent[0]).toContain('Switched to Second');
  });

  it('uses the fallback suffix key for /switch in a personal chat', async () => {
    const { deps: d, sent } = deps('/switch legion-2', {
      participantId: 'operator',
      isFallback: true,
      conversationKey: 'app:operator:aad-9',
    });
    d.state.legionConversations['app:operator:aad-9'] = 'legion-1';
    d.state.legionConversationTargets['legion-1'] = 'app:operator:aad-9';
    const callTool = vi.fn(async () => ({
      result: { status: 'success', data: { conversations: [
        { id: 'legion-2', resolvedTitle: 'Second', messageCount: 2,
          updatedAt: '2026-11-25T00:00:00.000Z', status: 'active' },
      ] } },
      conversationId: 'c',
    }));
    await handleCommand({ ...d, ctx: { callTool } as unknown as ConnectorContext });
    expect(callTool).toHaveBeenCalledWith('operator', 'list_conversations', expect.anything());
    expect(d.state.legionConversations['app:operator:aad-9']).toBe('legion-2');
    expect(d.state.legionConversationTargets['legion-1']).toBeUndefined();
    expect(d.state.legionConversationTargets['legion-2']).toBe('app:operator:aad-9');
    expect(sent[0]).toContain('Switched to Second');
  });

  it('reports missing compaction configuration without calling a tool', async () => {
    const { deps: d, sent, callTool } = deps('/compact');
    await handleCommand(d);
    expect(callTool).not.toHaveBeenCalled();
    expect(sent[0]).toBe(
      'Compaction is not configured. Set the "compaction.agentId" connector option.',
    );
  });

  it('reports no conversation', async () => {
    const { deps: d, sent } = deps('/compact', {
      options: resolveOptions({ stateDir: '/tmp/x', compaction: { agentId: 'summarizer' } }),
    });
    await handleCommand(d);
    expect(sent[0]).toBe('Nothing to compact — no conversation yet.');
  });

  it('compacts the active chain and reports the summary', async () => {
    const { deps: d, sent } = deps('/compact be brief', {
      options: resolveOptions({
        stateDir: '/tmp/x',
        compaction: { agentId: 'summarizer', instruction: 'Default instruction.' },
      }),
    });
    d.state.legionConversations['app:alice'] = 'legion-1';
    let getCalls = 0;
    const callTool = vi.fn(async (_participant: string, tool: string) => {
      if (tool === 'get_conversation') {
        getCalls += 1;
        return {
          result: {
            status: 'success',
            data: {
              messages: getCalls === 1
                ? [{ id: 'm1', content: 'one' }, { id: 'm2', content: 'two' }]
                : [{ id: 's1', content: 'Summary text' }],
            },
          },
          conversationId: 'c',
        };
      }
      return {
        result: { status: 'success', data: { summaryMessageId: 's1' } },
        conversationId: 'c',
      };
    });
    const stopTyping = vi.fn();
    await handleCommand({
      ...d,
      ctx: { callTool } as unknown as ConnectorContext,
      stopTyping,
    });
    expect(callTool).toHaveBeenCalledWith('alice', 'compact_conversation', {
      conversationId: 'legion-1',
      messageIds: ['m1', 'm2'],
      agentId: 'summarizer',
      instruction: 'be brief',
    });
    expect(stopTyping).toHaveBeenCalledOnce();
    expect(sent[0]).toBe('🗜 Compacted 2 messages into a summary:\n\nSummary text');
  });

  it('uses the default instruction for a bare /compact', async () => {
    const { deps: d } = deps('/compact', {
      options: resolveOptions({
        stateDir: '/tmp/x',
        compaction: { agentId: 'summarizer', instruction: 'Default instruction.' },
      }),
    });
    d.state.legionConversations['app:alice'] = 'legion-1';
    const callTool = vi.fn(async (_participant: string, tool: string) => {
      if (tool === 'get_conversation') {
        return { result: { status: 'success', data: { messages: [{ id: 'm1' }] } }, conversationId: 'c' };
      }
      return { result: { status: 'success', data: { summaryMessageId: 's1' } }, conversationId: 'c' };
    });
    await handleCommand({ ...d, ctx: { callTool } as unknown as ConnectorContext });
    expect(callTool).toHaveBeenCalledWith(
      'alice',
      'compact_conversation',
      expect.objectContaining({ instruction: 'Default instruction.' }),
    );
  });

  it('reports an empty conversation without compacting', async () => {
    const { deps: d, sent } = deps('/compact', {
      options: resolveOptions({ stateDir: '/tmp/x', compaction: { agentId: 'summarizer' } }),
    });
    d.state.legionConversations['app:alice'] = 'legion-1';
    const callTool = vi.fn(async () => ({
      result: { status: 'success', data: { messages: [] } },
      conversationId: 'c',
    }));
    await handleCommand({ ...d, ctx: { callTool } as unknown as ConnectorContext });
    expect(sent[0]).toBe('Nothing to compact — conversation is empty.');
    expect(callTool).toHaveBeenCalledTimes(1);
  });

  it('reports a compaction tool error', async () => {
    const { deps: d, sent } = deps('/compact', {
      options: resolveOptions({ stateDir: '/tmp/x', compaction: { agentId: 'summarizer' } }),
    });
    d.state.legionConversations['app:alice'] = 'legion-1';
    const callTool = vi.fn(async (_participant: string, tool: string) => {
      if (tool === 'get_conversation') {
        return { result: { status: 'success', data: { messages: [{ id: 'm1' }] } }, conversationId: 'c' };
      }
      return { result: { status: 'error', error: 'boom' }, conversationId: 'c' };
    });
    await handleCommand({ ...d, ctx: { callTool } as unknown as ConnectorContext });
    expect(sent[0]).toBe('Compaction failed: boom');
  });

  it('reports a pending compaction approval', async () => {
    const { deps: d, sent } = deps('/compact', {
      options: resolveOptions({ stateDir: '/tmp/x', compaction: { agentId: 'summarizer' } }),
    });
    d.state.legionConversations['app:alice'] = 'legion-1';
    const callTool = vi.fn(async (_participant: string, tool: string) => {
      if (tool === 'get_conversation') {
        return { result: { status: 'success', data: { messages: [{ id: 'm1' }] } }, conversationId: 'c' };
      }
      return { result: { status: 'pending_approval' }, conversationId: 'c' };
    });
    await handleCommand({ ...d, ctx: { callTool } as unknown as ConnectorContext });
    expect(sent[0]).toBe('Compaction failed: Awaiting approval.');
  });

  it('shows conversation and usage details on /context', async () => {
    const { deps: d, sent } = deps('/context');
    d.state.legionConversations['app:alice'] = 'legion-1';
    const callTool = vi.fn(async (_participant: string, tool: string) => {
      if (tool === 'get_conversation') {
        return {
          result: {
            status: 'success',
            data: {
              title: 'Fallback title',
              status: 'active',
              messages: [{ id: 'm1' }, { id: 'm2' }],
            },
          },
          conversationId: 'c',
        };
      }
      if (tool === 'list_conversations') {
        return {
          result: {
            status: 'success',
            data: {
              conversations: [{
                id: 'legion-1', resolvedTitle: 'Project X', messageCount: 10,
                updatedAt: '2026-11-25T00:00:00.000Z', status: 'active',
              }],
            },
          },
          conversationId: 'c',
        };
      }
      return {
        result: {
          status: 'success',
          data: {
            totals: {
              messageCount: 10, input: 1234, output: 567, reasoning: 89,
              cache: { read: 100, write: 50 }, cost: 0.1234,
            },
          },
        },
        conversationId: 'c',
      };
    });
    await handleCommand({ ...d, ctx: { callTool } as unknown as ConnectorContext });
    expect(callTool).toHaveBeenCalledWith('alice', 'query_usage', { conversationId: 'legion-1' });
    expect(sent[0]).toContain('📊 Context — Project X');
    expect(sent[0]).toContain('Conversation: legion-1');
    expect(sent[0]).toContain('Status: active · Messages: 10 total, 2 active');
    expect(sent[0]).toContain('Tokens: in 1,234 · out 567 · reasoning 89');
    expect(sent[0]).toContain('Cache: 100 read / 50 write · Cost: $0.1234');
  });

  it('prefers the get_conversation title when the list meta title is only the id', async () => {
    const { deps: d, sent } = deps('/context');
    d.state.legionConversations['app:alice'] = 'legion-1';
    const callTool = vi.fn(async (_participant: string, tool: string) => {
      if (tool === 'get_conversation') {
        return {
          result: { status: 'success', data: { title: 'Actual title', status: 'active', messages: [] } },
          conversationId: 'c',
        };
      }
      if (tool === 'list_conversations') {
        return {
          result: {
            status: 'success',
            data: {
              conversations: [{
                id: 'legion-1', messageCount: 1,
                updatedAt: '2026-11-25T00:00:00.000Z', status: 'active',
              }],
            },
          },
          conversationId: 'c',
        };
      }
      return { result: { status: 'success', data: {} }, conversationId: 'c' };
    });
    await handleCommand({ ...d, ctx: { callTool } as unknown as ConnectorContext });
    expect(sent[0]).toContain('📊 Context — Actual title');
    expect(sent[0]).not.toContain('📊 Context — legion-1');
  });

  it('degrades to active count when the conversation meta is unavailable', async () => {
    const { deps: d, sent } = deps('/context');
    d.state.legionConversations['app:alice'] = 'legion-1';
    const callTool = vi.fn(async (_participant: string, tool: string) => {
      if (tool === 'get_conversation') {
        return {
          result: { status: 'success', data: { title: 'Fallback title', status: 'active', messages: [{ id: 'm1' }] } },
          conversationId: 'c',
        };
      }
      if (tool === 'list_conversations') {
        return { result: { status: 'error', error: 'unavailable' }, conversationId: 'c' };
      }
      return { result: { status: 'error', error: 'usage offline' }, conversationId: 'c' };
    });
    await handleCommand({ ...d, ctx: { callTool } as unknown as ConnectorContext });
    expect(sent[0]).toContain('📊 Context — Fallback title');
    expect(sent[0]).toContain('Messages: 1 active');
    expect(sent[0]).toContain('Usage: unavailable (usage offline)');
  });

  it('reports no usage recorded', async () => {
    const { deps: d, sent } = deps('/context');
    d.state.legionConversations['app:alice'] = 'legion-1';
    const callTool = vi.fn(async (_participant: string, tool: string) => {
      if (tool === 'get_conversation') {
        return { result: { status: 'success', data: { title: 'Thread', status: 'active', messages: [] } }, conversationId: 'c' };
      }
      if (tool === 'list_conversations') {
        return { result: { status: 'success', data: { conversations: [] } }, conversationId: 'c' };
      }
      return { result: { status: 'success', data: {} }, conversationId: 'c' };
    });
    await handleCommand({ ...d, ctx: { callTool } as unknown as ConnectorContext });
    expect(sent[0]).toContain('Usage: no usage recorded yet.');
  });

  it('reports no conversation on /context', async () => {
    const { deps: d, sent } = deps('/context');
    await handleCommand(d);
    expect(sent[0]).toBe('No conversation yet — send a message first.');
  });

  it('reports an unavailable conversation on /context', async () => {
    const { deps: d, sent } = deps('/context');
    d.state.legionConversations['app:alice'] = 'legion-1';
    const callTool = vi.fn(async () => ({
      result: { status: 'error', error: 'not found' },
      conversationId: 'c',
    }));
    await handleCommand({ ...d, ctx: { callTool } as unknown as ConnectorContext });
    expect(sent[0]).toBe('Context unavailable: not found');
  });
});

describe('channel commands', () => {
  const channelKey = 'app:team-general:19:channel@thread.tacv2;messageid=root';
  const channelOverrides = {
    participantId: 'team-general',
    conversationKey: channelKey,
    conversationId: '19:channel@thread.tacv2;messageid=root',
    channelId: '19:channel@thread.tacv2',
    channelName: 'General',
    teamId: 'team-1',
    teamName: 'Engineering',
    isChannel: true,
  };

  it('clears the channel thread conversation and its target map entry on /new', async () => {
    const { deps: d, sent } = deps('/new', channelOverrides);
    d.state.legionConversations[channelKey] = 'legion-1';
    d.state.legionConversationTargets['legion-1'] = channelKey;
    await expect(handleCommand(d)).resolves.toBe(true);
    expect(d.state.legionConversations[channelKey]).toBeUndefined();
    expect(d.state.legionConversationTargets['legion-1']).toBeUndefined();
    expect(sent[0]).toMatch(/new conversation/i);
  });

  it('shows channel identity details on /whoami', async () => {
    const { deps: d, sent } = deps('/whoami', {
      ...channelOverrides,
      senderName: 'Alice',
    });
    await expect(handleCommand(d)).resolves.toBe(true);
    expect(sent[0]).toContain('Participant: team-general');
    expect(sent[0]).toContain('Team: Engineering');
    expect(sent[0]).toContain('Channel: General');
    expect(sent[0]).toContain('Thread: 19:channel@thread.tacv2;messageid=root');
    expect(sent[0]).toContain('Sender: Alice');
    expect(sent[0]).toContain('Bot app: app');
  });

  it('runs /pair as the typing human in a channel', async () => {
    const { deps: d, callTool, sent } = deps('/pair', {
      ...channelOverrides,
      senderParticipantId: 'alice',
    });
    const code = rememberPendingPair(
      d.state,
      { appId: 'app', connector: 'teams-channel', externalId: '19:channel@thread.tacv2' },
      600,
    );
    await handleCommand({ ...d, text: `/pair ${code} team-general` });
    expect(callTool).toHaveBeenCalledWith('alice', 'pair', {
      participantId: 'team-general',
      connector: 'teams-channel',
      externalId: '19:channel@thread.tacv2',
    });
    expect(sent[0]).toMatch(/Paired team-general with Teams channel identity/);
    expect(d.state.pendingPairs[code]).toBeUndefined();
  });

  it('keeps the sender authority when a pairing participant is configured', async () => {
    const { deps: d, callTool, sent } = deps('/pair', {
      ...channelOverrides,
      senderParticipantId: 'alice',
      options: resolveOptions({ stateDir: '/tmp/x', pairingParticipantId: 'pairing-agent' }),
    });
    const code = rememberPendingPair(
      d.state,
      { appId: 'app', connector: 'teams-channel', externalId: '19:channel@thread.tacv2' },
      600,
    );
    await handleCommand({ ...d, text: `/pair ${code} team-general` });
    expect(callTool).toHaveBeenCalledWith('alice', 'pair', {
      participantId: 'team-general',
      connector: 'teams-channel',
      externalId: '19:channel@thread.tacv2',
    });
    expect(sent[0]).toMatch(/Paired team-general/);
  });

  it('rejects /pair from an unregistered human in a channel', async () => {
    const { deps: d, callTool, sent } = deps('/pair', channelOverrides);
    const code = rememberPendingPair(
      d.state,
      { appId: 'app', connector: 'teams-channel', externalId: '19:channel@thread.tacv2' },
      600,
    );
    await handleCommand({ ...d, text: `/pair ${code} team-general` });
    expect(callTool).not.toHaveBeenCalled();
    expect(sent[0]).toBe('Only registered users can redeem pairing codes.');
    expect(d.state.pendingPairs[code]).toBeDefined();
  });

  it('explains channel command scope in /help', async () => {
    const { deps: d, sent } = deps('/help', channelOverrides);
    await handleCommand(d);
    expect(sent[0]).toContain(
      'In a channel, /new, /switch, /compact, and /context act on this thread; /pair runs as you.',
    );
  });
});
