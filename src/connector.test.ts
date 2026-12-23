// src/connector.test.ts
import { mkdtemp } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { describe, expect, it, vi } from 'vitest';
import type { Activity } from '@microsoft/teams.api';
import type { App } from '@microsoft/teams.apps';
import type { IAdaptiveCard, IExecuteAction } from '@microsoft/teams.cards';
import { TeamsConnector } from './connector.js';
import type { CollectiveLike, ConnectorRuntimeDeps, Tool } from '@legion-collective/core';
import { defaultAppFactory, type TeamsAppLike, type TeamsAppFactory } from './bot-pool.js';
import { accountRequestCard, accountRequestStatusCard, accountReviewCard } from './account-request-cards.js';
import type { AccountRequest, AccountReviewDelivery, AccountRequester } from './account-request-state.js';
import type { TeamsConnectorOptions } from './options.js';
import { StateStore } from './state.js';

function deferred<T>() {
  let resolve!: (value: T) => void;
  const promise = new Promise<T>((settle) => { resolve = settle; });
  return { promise, resolve };
}

function setup() {
  const sent: Array<{ conversationId: string; activity: unknown }> = [];
  const updates: Array<{ conversationId: string; activityId: string; activity: unknown }> = [];
  const app: TeamsAppLike = {
    async initialize() {},
    async start() {},
    async stop() {},
    async send(conversationId, activity) {
      sent.push({ conversationId, activity });
      return { id: 'activity-1' };
    },
    api: {
      conversations: {
        create: async () => ({ id: 'conv-new' }),
        updateActivity: async (conversationId, activityId, activity) => {
          updates.push({ conversationId, activityId, activity });
        },
      },
      reactions: { add: async () => undefined, delete: async () => undefined },
    },
    on() {},
  };
  const participants = [
    { id: 'assistant', name: 'Assistant', type: 'agent', tools: {}, status: 'active',
      identities: [{ connector: 'teams-bot', externalId: 'app' }] },
    { id: 'alice', name: 'Alice', type: 'user', tools: {}, status: 'active',
      identities: [{ connector: 'teams', externalId: 'aad-1' }] },
    { id: 'team-eng', name: 'Team Eng', type: 'user', tools: {}, status: 'active',
      identities: [{ connector: 'teams-group', externalId: '19:g@thread.v2' }] },
    { id: 'team-general', name: 'General', type: 'user', tools: {}, status: 'active',
      identities: [{ connector: 'teams-channel', externalId: '19:channel@thread.tacv2' }] },
  ];
  const collective = {
    list: () => participants,
    get: (id: string) => participants.find((p) => p.id === id),
    findByIdentity: (connector: string, externalId: string) =>
      participants.find((p) =>
        p.identities?.some((i) => i.connector === connector && i.externalId === externalId)),
  } as unknown as CollectiveLike;
  const deps: ConnectorRuntimeDeps = {
    collective,
    secrets: {
      getSecret: async (id: string, key: string) =>
        id === 'assistant' && key === 'teams-bot/app'
          ? '{"appId":"app","clientSecret":"s","tenantId":"t"}'
          : null,
    },
  };
  return { app, sent, updates, deps, participants };
}

const reviewer = {
  id: 'reviewer', name: 'Reviewer', type: 'user', tools: {}, status: 'active',
  identities: [{ connector: 'teams', externalId: 'aad-reviewer' }],
};

const accountRequestId = 'request-1';
const requester: AccountRequester = {
  appId: 'app', tenantId: 't', externalId: 'aad-requester', conversationId: 'request-dm',
};
const personalDelivery: AccountReviewDelivery = {
  appId: 'app', tenantId: 't', conversationType: 'personal',
  conversationId: 'review-dm', activityId: 'card-1',
};
const groupDelivery: AccountReviewDelivery = {
  appId: 'app', tenantId: 't', conversationType: 'groupChat',
  conversationId: '19:g@thread.v2', activityId: 'card-1',
};
const reviewChannelId = '19:channel@thread.tacv2';
const channelDelivery: AccountReviewDelivery = {
  appId: 'app', tenantId: 't', conversationType: 'channel', conversationId: reviewChannelId,
  channelId: reviewChannelId, activityId: 'card-1',
  threadId: `${reviewChannelId};messageid=card-1`,
};

function accountRequest(
  delivery: AccountReviewDelivery | undefined,
  overrides: Partial<AccountRequest> = {},
): AccountRequest {
  return {
    id: accountRequestId,
    requester: { ...requester },
    name: 'Taylor',
    note: 'New starter',
    createdAt: new Date().toISOString(),
    status: 'pending',
    ...(delivery === undefined ? {} : { reviewDelivery: delivery }),
    ...overrides,
  };
}

function reviewActivity(
  delivery: AccountReviewDelivery,
  data: Record<string, unknown>,
  aad = 'aad-reviewer',
) {
  if (delivery.conversationType === 'channel') {
    return {
      from: { aadObjectId: aad, name: 'Reviewer' },
      channelData: {
        tenant: { id: 't' },
        channel: { id: reviewChannelId, name: 'General', type: 'standard' },
        team: { id: 'team-1', name: 'Engineering' },
        replyChain: { id: delivery.activityId },
      },
      conversation: { id: reviewChannelId, conversationType: 'channel' },
      replyToId: delivery.activityId,
      value: { action: { data } },
    };
  }
  return {
    from: { aadObjectId: aad, name: 'Reviewer' },
    channelData: { tenant: { id: 't' } },
    conversation: { id: delivery.conversationId, conversationType: delivery.conversationType },
    replyToId: delivery.activityId,
    value: { action: { data } },
  };
}

const approveData = (extra: Record<string, unknown> = {}) => ({
  requestId: accountRequestId,
  action: 'account-review',
  decision: 'approve',
  name: 'Taylor',
  groups: '[]',
  contacts: '[]',
  contactGroups: '[]',
  workspaceRoot: 'teams',
  tools: '{}',
  ...extra,
});

const declineData = { requestId: accountRequestId, action: 'account-review', decision: 'decline', reason: 'No budget' };

async function accountSetup(options: Partial<TeamsConnectorOptions> = {}) {
  const s = setup();
  s.participants.push(structuredClone(reviewer));
  const factory = vi.fn<TeamsAppFactory>(() => s.app);
  const dir = await mkdtemp(join(tmpdir(), 'teams-account-'));
  const connector = new TeamsConnector({
    stateDir: dir,
    transport: 'socket',
    accountRequests: { reviewDestinationParticipantId: 'reviewer' },
    ...options,
  }, s.deps, factory);
  const toolCalls: Array<{ participant: string; tool: string; args: unknown }> = [];
  const failures = { create: undefined as string | undefined, pair: undefined as string | undefined };
  let denyReview = false;
  const callTool = vi.fn(async (
    participant: string, tool: string, args: unknown, _opts?: unknown,
  ) => {
    toolCalls.push({ participant, tool, args });
    if (tool === 'teams__review_account_request') {
      if (denyReview) return { result: { status: 'error', error: 'hidden' }, conversationId: '' };
      const registered = connector.tools().find((candidate) => candidate.name === tool) as Tool;
      const result = await registered.execute(
        args, { participant: { id: participant } } as never,
      );
      return { result, conversationId: '' };
    }
    if (tool === 'create_user') {
      if (failures.create) {
        return { result: { status: 'error', error: failures.create }, conversationId: '' };
      }
      const input = args as { id: string; name: string };
      s.participants.push({
        id: input.id, name: input.name, type: 'user', tools: {}, status: 'active', identities: [],
      });
      return { result: { status: 'success' }, conversationId: '' };
    }
    if (tool === 'pair') {
      if (failures.pair) {
        return { result: { status: 'error', error: failures.pair }, conversationId: '' };
      }
      const input = args as { participantId: string; externalId: string };
      const target = s.participants.find((candidate) => candidate.id === input.participantId);
      if (target) target.identities = [{ connector: 'teams', externalId: input.externalId }];
      return { result: { status: 'success' }, conversationId: '' };
    }
    return { result: { status: 'success' }, conversationId: '' };
  });
  await connector.start({ callTool } as never);
  const [entry, handlers, transport] = factory.mock.calls[0];
  return {
    ...s, connector, dir, entry, handlers, transport, callTool, toolCalls, failures,
    denyReview(value: boolean) { denyReview = value; },
    state: connector['state']!,
  };
}

function attachedCard(activity: unknown): IAdaptiveCard {
  return (activity as { attachments: Array<{ content: IAdaptiveCard }> }).attachments[0].content;
}

function executeButton(card: IAdaptiveCard, title: string): IExecuteAction {
  const action = card.actions?.find((action) => action.title === title);
  if (action?.type !== 'Action.Execute') throw new Error(`Missing Execute button: ${title}`);
  return action;
}

function requesterActivity(data: Record<string, unknown> = {}, conversationId = requester.conversationId) {
  return {
    from: { aadObjectId: requester.externalId, name: 'Taylor' },
    channelData: { tenant: { id: requester.tenantId } },
    conversation: { id: conversationId, conversationType: 'personal' },
    replyToId: 'request-card',
    value: { action: { data } },
  };
}

async function dispatchCard(
  s: Awaited<ReturnType<typeof accountSetup>>,
  origin: ReturnType<typeof requesterActivity> | ReturnType<typeof reviewActivity>,
  button: IExecuteAction,
  inputs: Record<string, string> = {},
) {
  // Register the real BotPool callbacks on an SDK App without starting its transport.
  const app = defaultAppFactory(s.entry, s.handlers, s.transport) as unknown as App;
  const activity = {
    ...origin,
    type: 'invoke', name: 'adaptiveCard/action', id: 'invoke-1', channelId: 'msteams',
    serviceUrl: 'https://smba.trafficmanager.net/teams/',
    from: { id: '29:sender', ...origin.from },
    recipient: { id: '28:app', name: 'Assistant' },
    value: { action: { type: button.type, verb: button.verb, data: Object.assign({}, button.data, inputs) }, trigger: 'manual' },
  } as Activity;
  const callbacks = app['router'].select(activity);
  return Promise.all(callbacks.map((callback) => callback({ activity, send: vi.fn() } as never)));
}

describe('TeamsConnector', () => {
  it('does not reconcile a paused discovery after stop begins', async () => {
    const { app, deps } = setup();
    const factory = vi.fn(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-rescan-'));
    const connector = new TeamsConnector({ stateDir: dir, port: 0 }, deps, factory);
    await connector.start({} as never);
    let release!: (value: string) => void;
    const secret = new Promise<string>(resolve => { release = resolve; });
    const discover = vi.spyOn(deps.secrets!, 'getSecret').mockReturnValue(secret);
    const scan = connector['rebuild']();
    const overlap = connector['rebuild']();
    const stopped = connector.stop();
    release('{"appId":"app","clientSecret":"s","tenantId":"t"}');
    await Promise.all([scan, overlap, stopped]);
    expect(discover).toHaveBeenCalledTimes(1);
    expect(factory).toHaveBeenCalledTimes(1);
  });

  it('only saves personal conversations with a usable id', async () => {
    const { app, deps } = setup();
    const factory = vi.fn<TeamsAppFactory>(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-install-'));
    const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
    await connector.start({} as never);
    const [entry, handlers] = factory.mock.calls[0];
    const context = (conversationType: string, id?: string, tenant = 't') => ({
      activity: { from: { aadObjectId: 'aad-1' }, conversation: { conversationType, id }, channelData: { tenant: { id: tenant } } },
    } as never);
    try {
      const record = async () => (await new StateStore(dir).load()).conversations['app:alice'];
      await handlers.onInstall(entry, context('personal', 'personal-id'));
      const personal = await record();
      expect(personal).toMatchObject({
        conversationId: 'personal-id',
        conversationType: 'personal',
        externalId: 'aad-1',
      });
      await handlers.onConversationUpdate(entry, context('groupChat', 'group-id'));
      expect(await record()).toEqual(personal);
      await handlers.onInstall(entry, context('personal'));
      expect(await record()).toEqual(personal);
      await handlers.onInstall(entry, context('personal', 'wrong-tenant', 'other'));
      expect(await record()).toEqual(personal);
    } finally { await connector.stop(); }
  });

  it('returns an Adaptive Card invoke response and rejects channels, retired or foreign actors', async () => {
    const { app, deps, participants } = setup();
    const factory = vi.fn<TeamsAppFactory>(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-approval-'));
    const connector = new TeamsConnector({ stateDir: dir, transport: 'socket', channels: false }, deps, factory);
    const callTool = vi.fn(async () => ({
      result: {
        status: 'success',
        data: {
          results: [{ approvalId: 'ap-1', outcome: 'approve' }],
          resumed: [{ conversationId: 'c1', response: 'resumed text' }],
        },
      },
    }));
    await connector.start({ callTool } as never);
    try {
      const [entry, handlers] = factory.mock.calls[0];
      const send = vi.fn();
      const invoke = (id: string, conversationType = 'personal') => handlers.onApproval(entry, { send, activity: {
        from: { aadObjectId: 'aad-1', name: 'Alice' }, channelData: { tenant: { id } },
        conversation: { conversationType },
        value: { action: { data: {
          approvalId: 'ap-1',
          tool: 'file_write',
          argsText: '{"path":"test.txt"}',
          requesterId: 'assistant',
        } } },
      } } as never, 'approve');
      expect(await invoke('other')).toHaveProperty('body.value', 'This bot is not available in your tenant.');
      expect(await invoke('t', 'channel')).toHaveProperty(
        'body.value', 'Only personal chats and group chats are supported.',
      );
      expect(callTool).not.toHaveBeenCalled();
      const approved = await invoke('t', 'groupChat');
      expect(approved).toMatchObject({ status: 200, body: {
        statusCode: 200, type: 'application/vnd.microsoft.card.adaptive',
      } });
      expect(JSON.stringify(approved.body)).toContain('Approved');
      expect(JSON.stringify(approved.body)).toContain('file_write');
      expect(JSON.stringify(approved.body)).toContain('Decided by');
      expect(JSON.stringify(approved.body)).toContain('Alice');
      expect((approved.body as { value?: { actions?: unknown[] } }).value?.actions ?? []).toHaveLength(0);
      participants[1].status = 'retired';
      expect(await invoke('t')).toHaveProperty('body.value', 'Not registered.');
      expect(callTool).toHaveBeenCalledOnce();
      expect(callTool).toHaveBeenCalledWith('alice', 'approval_response', {
        decisions: [{ approvalId: 'ap-1', decision: 'approve' }],
      });
      await vi.waitFor(() => expect(send).toHaveBeenCalledOnce());
      expect(JSON.stringify(send.mock.calls[0][0])).toContain('resumed text');
    } finally { await connector.stop(); }
  });

  it('resolves mentions in resumed group approval replies', async () => {
    const { app, deps, participants } = setup();
    participants.push({
      id: 'bob', name: 'Bob', type: 'user', tools: {}, status: 'active',
      identities: [{ connector: 'teams', externalId: 'aad-bob' }],
    });
    const factory = vi.fn<TeamsAppFactory>(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-approval-mentions-'));
    const connector = new TeamsConnector(
      { stateDir: dir, transport: 'socket' },
      deps,
      factory,
    );
    const callTool = vi.fn(async () => ({
      result: {
        status: 'success',
        data: {
          results: [{ approvalId: 'ap-1', outcome: 'approve' }],
          resumed: [{ conversationId: 'c1', response: 'Hi @bob' }],
        },
      },
    }));
    await connector.start({ callTool } as never);
    try {
      const [entry, handlers] = factory.mock.calls[0];
      const send = vi.fn();
      await handlers.onApproval(entry, {
        send,
        activity: {
          from: { aadObjectId: 'aad-1', name: 'Alice' },
          channelData: { tenant: { id: 't' } },
          conversation: { conversationType: 'groupChat' },
          value: {
            action: {
              data: {
                approvalId: 'ap-1',
                tool: 'file_write',
                argsText: '{}',
                requesterId: 'assistant',
              },
            },
          },
        },
      } as never, 'approve');
      await vi.waitFor(() => expect(send).toHaveBeenCalledOnce());
      expect(send.mock.calls[0][0]).toMatchObject({
        text: 'Hi <at>Bob</at>',
        entities: [
          expect.objectContaining({ additionalType: ['AIGeneratedContent'] }),
          {
            type: 'mention',
            text: '<at>Bob</at>',
            mentioned: { id: 'aad-bob', name: 'Bob', role: 'user' },
          },
        ],
      });
    } finally { await connector.stop(); }
  });

  it('rejects group approval actions when group chats are disabled', async () => {
    const { app, deps } = setup();
    const factory = vi.fn<TeamsAppFactory>(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-approval-disabled-'));
    const connector = new TeamsConnector(
      { stateDir: dir, transport: 'socket', groupChats: false, channels: false }, deps, factory,
    );
    const callTool = vi.fn(async () => ({ result: { status: 'success' }, conversationId: 'c' }));
    await connector.start({ callTool } as never);
    try {
      const [entry, handlers] = factory.mock.calls[0];
      const result = await handlers.onApproval(entry, {
        send: vi.fn(),
        activity: {
          from: { aadObjectId: 'aad-1' },
          channelData: { tenant: { id: 't' } },
          conversation: { conversationType: 'groupChat' },
          value: { action: { data: { approvalId: 'ap-1' } } },
        },
      } as never, 'approve');
      expect(result).toHaveProperty('body.value', 'Only personal chats are supported.');
      expect(callTool).not.toHaveBeenCalled();
    } finally { await connector.stop(); }
  });

  it('passes an optional rejection reason and shows it on the decided card', async () => {
    const { app, deps } = setup();
    const factory = vi.fn<TeamsAppFactory>(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-reject-'));
    const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
    const callTool = vi.fn(async () => ({
      result: {
        status: 'success',
        data: {
          results: [{ approvalId: 'ap-1', outcome: 'reject' }],
          resumed: [{ conversationId: 'c1', response: 'Understood.' }],
        },
      },
    }));
    await connector.start({ callTool } as never);
    try {
      const [entry, handlers] = factory.mock.calls[0];
      const send = vi.fn();
      const invoke = (reason?: string) => handlers.onApproval(entry, { send, activity: {
        from: { aadObjectId: 'aad-1' }, channelData: { tenant: { id: 't' } },
        conversation: { conversationType: 'personal' },
        value: { action: { data: {
          approvalId: 'ap-1',
          tool: 'file_write',
          argsText: '{"path":"test.txt"}',
          requesterId: 'assistant',
          ...(reason === undefined ? {} : { reason }),
        } } },
      } } as never, 'reject');
      const rejected = await invoke('  too risky  ');
      expect(callTool).toHaveBeenCalledWith('alice', 'approval_response', {
        decisions: [{ approvalId: 'ap-1', decision: 'reject', message: 'too risky' }],
      });
      expect(rejected).toMatchObject({ status: 200, body: {
        statusCode: 200, type: 'application/vnd.microsoft.card.adaptive',
      } });
      const body = JSON.stringify(rejected.body);
      expect(body).toContain('Rejected');
      expect(body).toContain('too risky');
      expect((rejected.body as { value?: { actions?: unknown[] } }).value?.actions ?? []).toHaveLength(0);
      await vi.waitFor(() => expect(send).toHaveBeenCalledOnce());
      expect(JSON.stringify(send.mock.calls[0][0])).toContain('Understood.');
    } finally { await connector.stop(); }
  });

  it('acks an approval decision before approval_response resolves', async () => {
    const { app, deps } = setup();
    const factory = vi.fn<TeamsAppFactory>(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-approval-ack-'));
    const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
    const pending = deferred<{ result: { status: string; data?: unknown } }>();
    const callTool = vi.fn(() => pending.promise);
    await connector.start({ callTool } as never);
    try {
      const [entry, handlers] = factory.mock.calls[0];
      const send = vi.fn();
      const response = await handlers.onApproval(entry, { send, activity: {
        from: { aadObjectId: 'aad-1', name: 'Alice' },
        channelData: { tenant: { id: 't' } },
        conversation: { conversationType: 'personal', id: 'conv-1' },
        replyToId: 'card-1',
        value: { action: { data: {
          approvalId: 'ap-1',
          tool: 'file_write',
          argsText: '{"path":"test.txt"}',
          requesterId: 'assistant',
        } } },
      } } as never, 'approve');

      // The call is still pending: the invoke response must not wait for it.
      expect(callTool).toHaveBeenCalledOnce();
      expect(response).toMatchObject({ status: 200, body: {
        statusCode: 200, type: 'application/vnd.microsoft.card.adaptive',
      } });
      expect(JSON.stringify(response.body)).toContain('Approved');
      expect(JSON.stringify(response.body)).toContain('Decided by');

      pending.resolve({
        result: {
          status: 'success',
          data: {
            results: [{ approvalId: 'ap-1', outcome: 'approve' }],
            resumed: [{ conversationId: 'c1', response: 'resumed text' }],
          },
        },
      });
      await vi.waitFor(() => expect(send).toHaveBeenCalledOnce());
      expect(JSON.stringify(send.mock.calls[0][0])).toContain('resumed text');
    } finally { await connector.stop(); }
  });

  it('corrects the acked approval card in place when the decision fails', async () => {
    const { app, deps, updates } = setup();
    const factory = vi.fn<TeamsAppFactory>(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-approval-error-'));
    const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
    const callTool = vi.fn(async () => ({
      result: { status: 'error', error: 'unauthorized' },
    }));
    await connector.start({ callTool } as never);
    try {
      const [entry, handlers] = factory.mock.calls[0];
      const response = await handlers.onApproval(entry, { send: vi.fn(), activity: {
        from: { aadObjectId: 'aad-1', name: 'Alice' },
        channelData: { tenant: { id: 't' } },
        conversation: { conversationType: 'personal', id: 'conv-1' },
        replyToId: 'card-1',
        value: { action: { data: {
          approvalId: 'ap-1',
          tool: 'file_write',
          argsText: '{"path":"test.txt"}',
          requesterId: 'assistant',
        } } },
      } } as never, 'approve');

      // The optimistic card is returned immediately, then corrected in place.
      expect(JSON.stringify(response.body)).toContain('Approved');
      await vi.waitFor(() => expect(updates).toHaveLength(1));
      expect(updates[0]).toMatchObject({ conversationId: 'conv-1', activityId: 'card-1' });
      expect(JSON.stringify(updates[0].activity)).toContain('Approval failed');
      expect(JSON.stringify(updates[0].activity)).toContain('unauthorized');
    } finally { await connector.stop(); }
  });

  it('does not route outbound from a duplicate-app loser through the winner', async () => {
    const { app, deps, participants, sent } = setup();
    participants.push({ ...participants[0], id: 'duplicate' });
    const dir = await mkdtemp(join(tmpdir(), 'teams-duplicate-'));
    const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, () => app);
    const warn = vi.spyOn(console, 'warn').mockImplementation(() => {});
    try {
      await connector.start({} as never);
      const message = { id: 'm1', conversationId: 'conv', recipientId: 'alice', content: 'hello', timestamp: 'now' };
      await connector.deliver({ ...message, senderId: 'duplicate' });
      expect(sent).toHaveLength(0);
      await connector.deliver({ ...message, senderId: 'assistant' });
      expect(sent).toHaveLength(1);
    } finally { await connector.stop(); warn.mockRestore(); }
  });

  it('starts the pool and delivers outbound messages', async () => {
    const s = setup();
    const dir = await mkdtemp(join(tmpdir(), 'teams-conn-'));
    const c = new TeamsConnector(
      { stateDir: dir, port: 0, tenantId: 'tenant-1' },
      s.deps,
      () => s.app,
    );
    await c.start({ registry: { setActive() {}, clearActive() {} } } as never);
    await expect(c.deliver({
      id: 'm1', conversationId: 'conv-1', senderId: 'assistant',
      recipientId: 'alice', content: 'hello', timestamp: 'now',
    })).resolves.toEqual({ status: 'delivered' });
    expect(s.sent).toHaveLength(1);
    expect(s.sent[0].conversationId).toBe('conv-new');
    await c.stop();
  });

  it('reports deliverability from Teams identities', () => {
    const { deps } = setup();
    const connector = new TeamsConnector({ stateDir: '/tmp/teams-can-deliver' }, deps);
    expect(connector.canDeliver('alice')).toBe(true);
    expect(connector.canDeliver('team-eng')).toBe(true);
    expect(connector.canDeliver('assistant')).toBe(false);
    expect(connector.canDeliver('nobody')).toBe(false);
  });
  it('keeps the configured fallback reachable without a Teams identity', () => {
    const { deps, participants } = setup();
    participants.push({ ...participants[1], id: 'fallback-user', identities: [] });
    const connector = new TeamsConnector({ stateDir: '/tmp/teams-can-deliver', fallbackUserId: 'fallback-user' }, deps);
    expect(connector.canDeliver('fallback-user')).toBe(true);
    expect(connector.canDeliver('assistant')).toBe(false);
  });

  describe('card tool actions', () => {
    it('runs the tool as the clicker and updates the card in place', async () => {
      const { app, deps, updates } = setup();
      const factory = vi.fn<TeamsAppFactory>(() => app);
      const dir = await mkdtemp(join(tmpdir(), 'teams-tool-action-'));
      const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
      const callTool = vi.fn(async () => ({
        result: { status: 'success', data: { reaction: 'like' } },
        conversationId: 'c1',
      }));
      await connector.start({ callTool } as never);
      try {
        const [entry, handlers] = factory.mock.calls[0];
        const response = await handlers.onToolAction(entry, {
          send: vi.fn(),
          activity: {
            from: { aadObjectId: 'aad-1', name: 'Alice' },
            channelData: { tenant: { id: 't' } },
            conversation: { conversationType: 'personal', id: 'conv-1' },
            replyToId: 'card-1',
            value: {
              action: {
                data: {
                  action: 'tool',
                  tool: 'teams__post_reaction',
                  args: { reaction: 'like' },
                },
              },
            },
          },
        } as never);
        expect(response).toMatchObject({
          status: 200,
          body: { statusCode: 200, type: 'application/vnd.microsoft.card.adaptive' },
        });
        expect(JSON.stringify(response.body)).toContain('Running teams__post_reaction');
        expect(callTool).toHaveBeenCalledWith(
          'alice',
          'teams__post_reaction',
          { reaction: 'like' },
          { conversationId: '' },
        );
        await vi.waitFor(() => expect(updates).toHaveLength(1));
        expect(updates[0]).toMatchObject({ conversationId: 'conv-1', activityId: 'card-1' });
        expect(JSON.stringify(updates[0].activity)).toContain('like');
      } finally {
        await connector.stop();
      }
    });

    it('acks a tool button before the tool resolves', async () => {
      const { app, deps, updates } = setup();
      const factory = vi.fn<TeamsAppFactory>(() => app);
      const dir = await mkdtemp(join(tmpdir(), 'teams-tool-ack-'));
      const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
      const pending = deferred<{ result: { status: string }; conversationId: string }>();
      const callTool = vi.fn(() => pending.promise);
      await connector.start({ callTool } as never);
      try {
        const [entry, handlers] = factory.mock.calls[0];
        const response = await handlers.onToolAction(entry, {
          send: vi.fn(),
          activity: {
            from: { aadObjectId: 'aad-1', name: 'Alice' },
            channelData: { tenant: { id: 't' } },
            conversation: { conversationType: 'personal', id: 'conv-1' },
            replyToId: 'card-1',
            value: { action: { data: { action: 'tool', tool: 'teams__post_reaction' } } },
          },
        } as never);

        // The tool is still pending: the invoke response must not wait for it.
        expect(callTool).toHaveBeenCalledOnce();
        expect(JSON.stringify(response.body)).toContain('Running teams__post_reaction');

        pending.resolve({ result: { status: 'success' }, conversationId: 'c1' });
        await vi.waitFor(() => expect(updates).toHaveLength(1));
        expect(updates[0]).toMatchObject({ conversationId: 'conv-1', activityId: 'card-1' });
      } finally {
        await connector.stop();
      }
    });

    it('rejects an unknown clicker without calling the tool', async () => {
      const { app, deps } = setup();
      const factory = vi.fn<TeamsAppFactory>(() => app);
      const dir = await mkdtemp(join(tmpdir(), 'teams-tool-unknown-'));
      const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
      const callTool = vi.fn(async () => ({ result: { status: 'success' }, conversationId: 'c' }));
      await connector.start({ callTool } as never);
      try {
        const [entry, handlers] = factory.mock.calls[0];
        const response = await handlers.onToolAction(entry, {
          send: vi.fn(),
          activity: {
            from: { aadObjectId: 'aad-2' },
            channelData: { tenant: { id: 't' } },
            conversation: { conversationType: 'personal', id: 'conv-1' },
            value: { action: { data: { action: 'tool', tool: 'teams__post_reaction' } } },
          },
        } as never);
        expect(response).toHaveProperty('body.value', 'Not registered.');
        expect(callTool).not.toHaveBeenCalled();
      } finally {
        await connector.stop();
      }
    });

    it('rejects a missing tool and malformed args', async () => {
      const { app, deps } = setup();
      const factory = vi.fn<TeamsAppFactory>(() => app);
      const dir = await mkdtemp(join(tmpdir(), 'teams-tool-invalid-'));
      const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
      const callTool = vi.fn(async () => ({ result: { status: 'success' }, conversationId: 'c' }));
      await connector.start({ callTool } as never);
      try {
        const [entry, handlers] = factory.mock.calls[0];
        const invoke = (data: unknown) => handlers.onToolAction(entry, {
          send: vi.fn(),
          activity: {
            from: { aadObjectId: 'aad-1' },
            channelData: { tenant: { id: 't' } },
            conversation: { conversationType: 'personal', id: 'conv-1' },
            value: { action: { data } },
          },
        } as never);
        expect(await invoke({ action: 'tool' })).toHaveProperty('body.value', 'Missing tool.');
        expect(await invoke({ action: 'tool', tool: 't', args: [] }))
          .toHaveProperty('body.value', 'Invalid args.');
        expect(callTool).not.toHaveBeenCalled();
      } finally {
        await connector.stop();
      }
    });

    it('rejects an over-long tool name without calling the tool', async () => {
      const { app, deps } = setup();
      const factory = vi.fn<TeamsAppFactory>(() => app);
      const dir = await mkdtemp(join(tmpdir(), 'teams-tool-long-'));
      const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
      const callTool = vi.fn(async () => ({ result: { status: 'success' }, conversationId: 'c' }));
      await connector.start({ callTool } as never);
      try {
        const [entry, handlers] = factory.mock.calls[0];
        const response = await handlers.onToolAction(entry, {
          send: vi.fn(),
          activity: {
            from: { aadObjectId: 'aad-1' },
            channelData: { tenant: { id: 't' } },
            conversation: { conversationType: 'personal', id: 'conv-1' },
            value: { action: { data: { action: 'tool', tool: 't'.repeat(129) } } },
          },
        } as never);
        expect(response).toHaveProperty('body.value', 'Invalid tool.');
        expect(callTool).not.toHaveBeenCalled();
      } finally {
        await connector.stop();
      }
    });

    it('rejects tenant and conversation-type mismatches', async () => {
      const { app, deps } = setup();
      const factory = vi.fn<TeamsAppFactory>(() => app);
      const dir = await mkdtemp(join(tmpdir(), 'teams-tool-scope-'));
      const connector = new TeamsConnector({ stateDir: dir, transport: 'socket', channels: false }, deps, factory);
      const callTool = vi.fn(async () => ({ result: { status: 'success' }, conversationId: 'c' }));
      await connector.start({ callTool } as never);
      try {
        const [entry, handlers] = factory.mock.calls[0];
        const invoke = (tenant: string, conversationType: string) => handlers.onToolAction(entry, {
          send: vi.fn(),
          activity: {
            from: { aadObjectId: 'aad-1' },
            channelData: { tenant: { id: tenant } },
            conversation: { conversationType, id: 'conv-1' },
            value: { action: { data: { action: 'tool', tool: 'teams__post_reaction' } } },
          },
        } as never);
        expect(await invoke('other', 'personal'))
          .toHaveProperty('body.value', 'This bot is not available in your tenant.');
        expect(await invoke('t', 'channel'))
          .toHaveProperty('body.value', 'Only personal chats and group chats are supported.');
        expect(callTool).not.toHaveBeenCalled();
      } finally {
        await connector.stop();
      }
    });

    it('renders requires_approval as a result card', async () => {
      const { app, deps, updates } = setup();
      const factory = vi.fn<TeamsAppFactory>(() => app);
      const dir = await mkdtemp(join(tmpdir(), 'teams-tool-approval-'));
      const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
      const callTool = vi.fn(async () => ({
        result: { status: 'error', error: 'requires_approval' },
        conversationId: 'c1',
      }));
      await connector.start({ callTool } as never);
      try {
        const [entry, handlers] = factory.mock.calls[0];
        await handlers.onToolAction(entry, {
          send: vi.fn(),
          activity: {
            from: { aadObjectId: 'aad-1', name: 'Alice' },
            channelData: { tenant: { id: 't' } },
            conversation: { conversationType: 'personal', id: 'conv-1' },
            replyToId: 'card-1',
            value: { action: { data: { action: 'tool', tool: 'teams__post_reaction' } } },
          },
        } as never);
        await vi.waitFor(() => expect(updates).toHaveLength(1));
        expect(JSON.stringify(updates[0].activity)).toContain('requires approval');
      } finally {
        await connector.stop();
      }
    });

    it('sends a follow-up when replyToId is absent', async () => {
      const { app, deps, sent } = setup();
      const factory = vi.fn<TeamsAppFactory>(() => app);
      const dir = await mkdtemp(join(tmpdir(), 'teams-tool-followup-'));
      const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
      const callTool = vi.fn(async () => ({
        result: { status: 'success', data: { reaction: 'like' } },
        conversationId: 'c1',
      }));
      await connector.start({ callTool } as never);
      try {
        const [entry, handlers] = factory.mock.calls[0];
        await handlers.onToolAction(entry, {
          send: vi.fn(),
          activity: {
            from: { aadObjectId: 'aad-1' },
            channelData: { tenant: { id: 't' } },
            conversation: { conversationType: 'personal', id: 'conv-1' },
            value: {
              action: {
                data: { action: 'tool', tool: 'teams__post_reaction', args: { reaction: 'like' } },
              },
            },
          },
        } as never);
        await vi.waitFor(() => expect(sent).toHaveLength(1));
        expect(sent[0].conversationId).toBe('conv-1');
        expect(JSON.stringify(sent[0].activity)).toContain('like');
      } finally {
        await connector.stop();
      }
    });

    it('reuses the mapped Legion conversation', async () => {
      const { app, deps, updates } = setup();
      const factory = vi.fn<TeamsAppFactory>(() => app);
      const dir = await mkdtemp(join(tmpdir(), 'teams-tool-mapped-'));
      const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
      const callTool = vi.fn(async () => ({
        result: { status: 'success' },
        conversationId: 'legion-1',
      }));
      await connector.start({ callTool } as never);
      try {
        connector['state']!.legionConversations['app:alice'] = 'legion-1';
        const [entry, handlers] = factory.mock.calls[0];
        await handlers.onToolAction(entry, {
          send: vi.fn(),
          activity: {
            from: { aadObjectId: 'aad-1' },
            channelData: { tenant: { id: 't' } },
            conversation: { conversationType: 'personal', id: 'conv-1' },
            replyToId: 'card-1',
            value: { action: { data: { action: 'tool', tool: 'teams__post_reaction' } } },
          },
        } as never);
        expect(callTool).toHaveBeenCalledWith(
          'alice',
          'teams__post_reaction',
          {},
          { conversationId: 'legion-1' },
        );
        await vi.waitFor(() => expect(updates).toHaveLength(1));
      } finally {
        await connector.stop();
      }
    });

    it('renders a tool exception as an error card', async () => {
      const { app, deps, updates } = setup();
      const factory = vi.fn<TeamsAppFactory>(() => app);
      const dir = await mkdtemp(join(tmpdir(), 'teams-tool-error-'));
      const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
      const callTool = vi.fn(async () => {
        throw new Error('boom');
      });
      await connector.start({ callTool } as never);
      try {
        const [entry, handlers] = factory.mock.calls[0];
        await handlers.onToolAction(entry, {
          send: vi.fn(),
          activity: {
            from: { aadObjectId: 'aad-1' },
            channelData: { tenant: { id: 't' } },
            conversation: { conversationType: 'personal', id: 'conv-1' },
            replyToId: 'card-1',
            value: { action: { data: { action: 'tool', tool: 'teams__post_reaction' } } },
          },
        } as never);
        await vi.waitFor(() => expect(updates).toHaveLength(1));
        expect(JSON.stringify(updates[0].activity)).toContain('boom');
      } finally {
        await connector.stop();
      }
    });

    it('runs a group-chat tool as the clicker in the mapped group conversation', async () => {
      const { app, deps, updates } = setup();
      const factory = vi.fn<TeamsAppFactory>(() => app);
      const dir = await mkdtemp(join(tmpdir(), 'teams-tool-group-'));
      const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
      const callTool = vi.fn(async () => ({
        result: { status: 'success', data: { reaction: 'like' } },
        conversationId: 'legion-group',
      }));
      await connector.start({ callTool } as never);
      try {
        connector['state']!.legionConversations['app:team-eng:19:g@thread.v2'] = 'legion-group';
        const [entry, handlers] = factory.mock.calls[0];
        await handlers.onToolAction(entry, {
          send: vi.fn(),
          activity: {
            from: { aadObjectId: 'aad-1', name: 'Alice' },
            channelData: { tenant: { id: 't' } },
            conversation: { conversationType: 'groupChat', id: '19:g@thread.v2' },
            replyToId: 'card-1',
            value: {
              action: {
                data: { action: 'tool', tool: 'teams__post_reaction', args: { reaction: 'like' } },
              },
            },
          },
        } as never);
        expect(callTool).toHaveBeenCalledWith(
          'alice',
          'teams__post_reaction',
          { reaction: 'like' },
          { conversationId: 'legion-group' },
        );
        await vi.waitFor(() => expect(updates).toHaveLength(1));
        expect(updates[0]).toMatchObject({ conversationId: '19:g@thread.v2', activityId: 'card-1' });
      } finally {
        await connector.stop();
      }
    });

    it('falls back to an empty conversation id when no group participant resolves', async () => {
      const { app, deps, updates } = setup();
      const factory = vi.fn<TeamsAppFactory>(() => app);
      const dir = await mkdtemp(join(tmpdir(), 'teams-tool-group-unknown-'));
      const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
      const callTool = vi.fn(async () => ({ result: { status: 'success' }, conversationId: 'c' }));
      await connector.start({ callTool } as never);
      try {
        const [entry, handlers] = factory.mock.calls[0];
        await handlers.onToolAction(entry, {
          send: vi.fn(),
          activity: {
            from: { aadObjectId: 'aad-1' },
            channelData: { tenant: { id: 't' } },
            conversation: { conversationType: 'groupChat', id: '19:unknown@thread.v2' },
            replyToId: 'card-1',
            value: { action: { data: { action: 'tool', tool: 'teams__post_reaction' } } },
          },
        } as never);
        expect(callTool).toHaveBeenCalledWith(
          'alice',
          'teams__post_reaction',
          {},
          { conversationId: '' },
        );
        await vi.waitFor(() => expect(updates).toHaveLength(1));
      } finally {
        await connector.stop();
      }
    });

    it('logs and swallows a result-card build failure instead of rejecting', async () => {
      const { app, deps, updates } = setup();
      const factory = vi.fn<TeamsAppFactory>(() => app);
      const dir = await mkdtemp(join(tmpdir(), 'teams-tool-circular-'));
      const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
      const circular: Record<string, unknown> = {};
      circular.self = circular;
      const callTool = vi.fn(async () => ({
        result: { status: 'success', data: [circular] },
        conversationId: 'c1',
      }));
      await connector.start({ callTool } as never);
      const errorSpy = vi.spyOn(console, 'error').mockImplementation(() => {});
      try {
        const [entry, handlers] = factory.mock.calls[0];
        const response = await handlers.onToolAction(entry, {
          send: vi.fn(),
          activity: {
            from: { aadObjectId: 'aad-1' },
            channelData: { tenant: { id: 't' } },
            conversation: { conversationType: 'personal', id: 'conv-1' },
            replyToId: 'card-1',
            value: { action: { data: { action: 'tool', tool: 'teams__post_reaction' } } },
          },
        } as never);
        expect(response).toMatchObject({
          status: 200,
          body: { statusCode: 200, type: 'application/vnd.microsoft.card.adaptive' },
        });
        await vi.waitFor(() =>
          expect(errorSpy).toHaveBeenCalledWith(
            expect.stringContaining('Teams card action result'),
            expect.stringContaining('circular'),
          ),
        );
        expect(updates).toHaveLength(0);
      } finally {
        await connector.stop();
        errorSpy.mockRestore();
      }
    });
  });

  it('switches the chat to a chosen conversation and updates the card', async () => {
    const { app, deps, updates } = setup();
    const factory = vi.fn<TeamsAppFactory>(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-switch-'));
    const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
    const callTool = vi.fn(async () => ({
      result: { status: 'success', data: { conversations: [
        { id: 'legion-1', resolvedTitle: 'First', messageCount: 4,
          updatedAt: '2026-11-24T00:00:00.000Z', status: 'active' },
        { id: 'legion-2', resolvedTitle: 'Second', messageCount: 2,
          updatedAt: '2026-11-25T00:00:00.000Z', status: 'active' },
      ] } },
      conversationId: 'c',
    }));
    await connector.start({ callTool } as never);
    try {
      connector['state']!.legionConversations['app:alice'] = 'legion-1';
      connector['state']!.legionConversationTargets['legion-1'] = 'app:alice';
      const [entry, handlers] = factory.mock.calls[0];
      const response = await handlers.onConversationAction(entry, {
        send: vi.fn(),
        activity: {
          from: { aadObjectId: 'aad-1' },
          channelData: { tenant: { id: 't' } },
          conversation: { conversationType: 'personal', id: 'conv-1' },
          replyToId: 'card-1',
          value: { action: { data: {
            action: 'switch', conversationId: 'legion-2', key: 'app:alice',
          } } },
        },
      } as never);
      expect(response).toMatchObject({
        status: 200,
        body: { statusCode: 200, type: 'application/vnd.microsoft.card.adaptive' },
      });
      expect(JSON.stringify(response.body)).toContain('Running switch');
      await vi.waitFor(() => expect(updates).toHaveLength(1));
      expect(updates[0]).toMatchObject({ conversationId: 'conv-1', activityId: 'card-1' });
      expect(JSON.stringify(updates[0].activity)).toContain('Switched conversation');
      expect(connector['state']!.legionConversations['app:alice']).toBe('legion-2');
      expect(connector['state']!.legionConversationTargets['legion-2']).toBe('app:alice');
      expect(connector['state']!.legionConversationTargets['legion-1']).toBeUndefined();
    } finally {
      await connector.stop();
    }
  });

  it('restores the previous mapping when saving a switch fails', async () => {
    const { app, deps, updates } = setup();
    const factory = vi.fn<TeamsAppFactory>(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-switch-save-fail-'));
    const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
    const callTool = vi.fn(async () => ({
      result: { status: 'success', data: { conversations: [
        { id: 'legion-1', resolvedTitle: 'First', messageCount: 4,
          updatedAt: '2026-11-24T00:00:00.000Z', status: 'active' },
        { id: 'legion-2', resolvedTitle: 'Second', messageCount: 2,
          updatedAt: '2026-11-25T00:00:00.000Z', status: 'active' },
      ] } },
      conversationId: 'c',
    }));
    await connector.start({ callTool } as never);
    try {
      const stateKey = 'app:alice';
      connector['state']!.legionConversations[stateKey] = 'legion-1';
      connector['state']!.legionConversationTargets['legion-1'] = stateKey;
      connector['state']!.legionConversationTargets['legion-2'] = 'app:bob';
      vi.spyOn(connector['store']!, 'save').mockRejectedValueOnce(new Error('disk full'));
      const [entry, handlers] = factory.mock.calls[0];
      await handlers.onConversationAction(entry, {
        send: vi.fn(),
        activity: {
          from: { aadObjectId: 'aad-1' },
          channelData: { tenant: { id: 't' } },
          conversation: { conversationType: 'personal', id: 'conv-1' },
          replyToId: 'card-1',
          value: { action: { data: {
            action: 'switch', conversationId: 'legion-2', key: stateKey,
          } } },
        },
      } as never);
      await vi.waitFor(() => expect(updates).toHaveLength(1));
      expect(JSON.stringify(updates[0].activity)).toContain('Could not switch conversation.');
      expect(connector['state']!.legionConversations[stateKey]).toBe('legion-1');
      expect(connector['state']!.legionConversationTargets['legion-1']).toBe(stateKey);
      expect(connector['state']!.legionConversationTargets['legion-2']).toBe('app:bob');
    } finally {
      await connector.stop();
    }
  });

  it('pages the picker without changing state', async () => {
    const { app, deps, updates } = setup();
    const factory = vi.fn<TeamsAppFactory>(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-switch-page-'));
    const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
    const conversations = Array.from({ length: 7 }, (_, index) => ({
      id: `legion-${index}`,
      resolvedTitle: `Conversation ${index}`,
      messageCount: 1,
      updatedAt: `2026-11-${String(20 + index).padStart(2, '0')}T00:00:00.000Z`,
      status: 'active',
    }));
    const callTool = vi.fn(async () => ({
      result: { status: 'success', data: { conversations } },
      conversationId: 'c',
    }));
    await connector.start({ callTool } as never);
    try {
      connector['state']!.legionConversations['app:alice'] = 'legion-0';
      const [entry, handlers] = factory.mock.calls[0];
      await handlers.onConversationAction(entry, {
        send: vi.fn(),
        activity: {
          from: { aadObjectId: 'aad-1' },
          channelData: { tenant: { id: 't' } },
          conversation: { conversationType: 'personal', id: 'conv-1' },
          replyToId: 'card-1',
          value: { action: { data: { action: 'switch', offset: 5, key: 'app:alice' } } },
        },
      } as never);
      await vi.waitFor(() => expect(updates).toHaveLength(1));
      expect(JSON.stringify(updates[0].activity)).toContain('Showing 6–7 of 7');
      expect(connector['state']!.legionConversations['app:alice']).toBe('legion-0');
    } finally {
      await connector.stop();
    }
  });

  it('shows an error card for a conversation outside the active list', async () => {
    const { app, deps, updates } = setup();
    const factory = vi.fn<TeamsAppFactory>(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-switch-missing-'));
    const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
    const callTool = vi.fn(async () => ({
      result: { status: 'success', data: { conversations: [] } },
      conversationId: 'c',
    }));
    await connector.start({ callTool } as never);
    try {
      const [entry, handlers] = factory.mock.calls[0];
      await handlers.onConversationAction(entry, {
        send: vi.fn(),
        activity: {
          from: { aadObjectId: 'aad-1' },
          channelData: { tenant: { id: 't' } },
          conversation: { conversationType: 'personal', id: 'conv-1' },
          replyToId: 'card-1',
          value: { action: { data: {
            action: 'switch', conversationId: 'legion-x', key: 'app:alice',
          } } },
        },
      } as never);
      await vi.waitFor(() => expect(updates).toHaveLength(1));
      expect(JSON.stringify(updates[0].activity)).toContain('Conversation not found.');
    } finally {
      await connector.stop();
    }
  });

  it('rejects an invalid switch payload without listing conversations', async () => {
    const { app, deps, updates } = setup();
    const factory = vi.fn<TeamsAppFactory>(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-switch-invalid-'));
    const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
    const callTool = vi.fn(async () => ({ result: { status: 'success' }, conversationId: 'c' }));
    await connector.start({ callTool } as never);
    try {
      const [entry, handlers] = factory.mock.calls[0];
      const invoke = (data: Record<string, unknown>) => handlers.onConversationAction(entry, {
        send: vi.fn(),
        activity: {
          from: { aadObjectId: 'aad-1' },
          channelData: { tenant: { id: 't' } },
          conversation: { conversationType: 'personal', id: 'conv-1' },
          replyToId: 'card-1',
          value: { action: { data } },
        },
      } as never);
      expect(await invoke({ action: 'switch' })).toHaveProperty('body.value', 'Invalid switch payload.');
      expect(await invoke({ action: 'switch', key: 'app:bob', conversationId: 'c1' }))
        .toHaveProperty('body.value', 'Invalid switch payload.');
      expect(await invoke({ action: 'switch', conversationId: 'x'.repeat(257) }))
        .toHaveProperty('body.value', 'Invalid switch payload.');
      expect(await invoke({ action: 'switch', offset: '5' }))
        .toHaveProperty('body.value', 'Invalid switch payload.');
      expect(callTool).not.toHaveBeenCalled();
      expect(updates).toHaveLength(0);
    } finally {
      await connector.stop();
    }
  });

  it('rejects tenant and conversation-type mismatches for switch', async () => {
    const { app, deps, updates } = setup();
    const factory = vi.fn<TeamsAppFactory>(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-switch-scope-'));
    const connector = new TeamsConnector({ stateDir: dir, transport: 'socket', channels: false }, deps, factory);
    const callTool = vi.fn(async () => ({ result: { status: 'success' }, conversationId: 'c' }));
    await connector.start({ callTool } as never);
    try {
      const [entry, handlers] = factory.mock.calls[0];
      const invoke = (tenant: string, conversationType: string) => handlers.onConversationAction(entry, {
        send: vi.fn(),
        activity: {
          from: { aadObjectId: 'aad-1' },
          channelData: { tenant: { id: tenant } },
          conversation: { conversationType, id: 'conv-1' },
          value: { action: { data: { action: 'switch', offset: 0 } } },
        },
      } as never);
      expect(await invoke('other', 'personal'))
        .toHaveProperty('body.value', 'This bot is not available in your tenant.');
      expect(await invoke('t', 'channel'))
        .toHaveProperty('body.value', 'Only personal chats and group chats are supported.');
      expect(callTool).not.toHaveBeenCalled();
      expect(updates).toHaveLength(0);
    } finally {
      await connector.stop();
    }
  });

  it('rejects unregistered personal and group clickers', async () => {
    const { app, deps } = setup();
    const factory = vi.fn<TeamsAppFactory>(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-switch-unknown-'));
    const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
    const callTool = vi.fn(async () => ({ result: { status: 'success' }, conversationId: 'c' }));
    await connector.start({ callTool } as never);
    try {
      const [entry, handlers] = factory.mock.calls[0];
      const invoke = (conversationType: string, id: string) => handlers.onConversationAction(entry, {
        send: vi.fn(),
        activity: {
          from: { aadObjectId: 'aad-9' },
          channelData: { tenant: { id: 't' } },
          conversation: { conversationType, id },
          value: { action: { data: { action: 'switch', offset: 0 } } },
        },
      } as never);
      expect(await invoke('personal', 'conv-1')).toHaveProperty('body.value', 'Not registered.');
      expect(await invoke('groupChat', '19:unknown@thread.v2'))
        .toHaveProperty('body.value', 'This group is not registered.');
      expect(callTool).not.toHaveBeenCalled();
    } finally {
      await connector.stop();
    }
  });

  it('switches a group chat under the group key', async () => {
    const { app, deps, updates } = setup();
    const factory = vi.fn<TeamsAppFactory>(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-switch-group-'));
    const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
    const callTool = vi.fn(async () => ({
      result: { status: 'success', data: { conversations: [{
        id: 'legion-group-2', resolvedTitle: 'Group thread', messageCount: 2,
        updatedAt: '2026-11-25T00:00:00.000Z', status: 'active',
      }] } },
      conversationId: 'c',
    }));
    await connector.start({ callTool } as never);
    try {
      connector['state']!.legionConversations['app:team-eng:19:g@thread.v2'] = 'legion-group-1';
      const [entry, handlers] = factory.mock.calls[0];
      await handlers.onConversationAction(entry, {
        send: vi.fn(),
        activity: {
          from: { aadObjectId: 'aad-1' },
          channelData: { tenant: { id: 't' } },
          conversation: { conversationType: 'groupChat', id: '19:g@thread.v2' },
          replyToId: 'card-1',
          value: { action: { data: {
            action: 'switch', conversationId: 'legion-group-2',
            key: 'app:team-eng:19:g@thread.v2',
          } } },
        },
      } as never);
      await vi.waitFor(() => expect(updates).toHaveLength(1));
      expect(callTool).toHaveBeenCalledWith('team-eng', 'list_conversations', expect.anything());
      expect(connector['state']!.legionConversations['app:team-eng:19:g@thread.v2'])
        .toBe('legion-group-2');
    } finally {
      await connector.stop();
    }
  });

  it('uses the fallback participant for an unknown personal clicker', async () => {
    const { app, deps, participants, updates } = setup();
    participants.push({
      id: 'operator', name: 'Operator', type: 'user', tools: {}, status: 'active',
      identities: [{ connector: 'teams', externalId: 'aad-op' }],
    });
    const factory = vi.fn<TeamsAppFactory>(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-switch-fallback-'));
    const connector = new TeamsConnector({
      stateDir: dir,
      transport: 'socket',
      unknownUserPolicy: 'fallback',
      fallbackUserId: 'operator',
    }, deps, factory);
    const callTool = vi.fn(async () => ({
      result: { status: 'success', data: { conversations: [{
        id: 'legion-op', resolvedTitle: 'Fallback thread', messageCount: 1,
        updatedAt: '2026-11-25T00:00:00.000Z', status: 'active',
      }] } },
      conversationId: 'c',
    }));
    await connector.start({ callTool } as never);
    try {
      const [entry, handlers] = factory.mock.calls[0];
      await handlers.onConversationAction(entry, {
        send: vi.fn(),
        activity: {
          from: { aadObjectId: 'aad-9' },
          channelData: { tenant: { id: 't' } },
          conversation: { conversationType: 'personal', id: 'conv-1' },
          replyToId: 'card-1',
          value: { action: { data: {
            action: 'switch', conversationId: 'legion-op', key: 'app:operator:aad-9',
          } } },
        },
      } as never);
      await vi.waitFor(() => expect(updates).toHaveLength(1));
      expect(callTool).toHaveBeenCalledWith('operator', 'list_conversations', expect.anything());
      expect(connector['state']!.legionConversations['app:operator:aad-9']).toBe('legion-op');
    } finally {
      await connector.stop();
    }
  });

  it('sends a follow-up card when replyToId is absent', async () => {
    const { app, deps, sent } = setup();
    const factory = vi.fn<TeamsAppFactory>(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-switch-followup-'));
    const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
    const callTool = vi.fn(async () => ({
      result: { status: 'success', data: { conversations: [{
        id: 'legion-2', resolvedTitle: 'Second', messageCount: 1,
        updatedAt: '2026-11-25T00:00:00.000Z', status: 'active',
      }] } },
      conversationId: 'c',
    }));
    await connector.start({ callTool } as never);
    try {
      const [entry, handlers] = factory.mock.calls[0];
      await handlers.onConversationAction(entry, {
        send: vi.fn(),
        activity: {
          from: { aadObjectId: 'aad-1' },
          channelData: { tenant: { id: 't' } },
          conversation: { conversationType: 'personal', id: 'conv-1' },
          value: { action: { data: {
            action: 'switch', conversationId: 'legion-2', key: 'app:alice',
          } } },
        },
      } as never);
      await vi.waitFor(() => expect(sent).toHaveLength(1));
      expect(sent[0].conversationId).toBe('conv-1');
      expect(JSON.stringify(sent[0].activity)).toContain('Switched conversation');
    } finally {
      await connector.stop();
    }
  });

  it('serializes a switch behind an in-flight turn for the same chat', async () => {
    const { app, deps, updates } = setup();
    const factory = vi.fn<TeamsAppFactory>(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-switch-queue-'));
    const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
    const callTool = vi.fn(async () => ({
      result: { status: 'success', data: { conversations: [{
        id: 'legion-2', resolvedTitle: 'Second', messageCount: 1,
        updatedAt: '2026-11-25T00:00:00.000Z', status: 'active',
      }] } },
      conversationId: 'c',
    }));
    await connector.start({ callTool } as never);
    try {
      let release!: () => void;
      const gate = new Promise<void>((resolve) => { release = resolve; });
      // The inbound key for aad-1's personal chat: app:<aadObjectId>. The switch
      // must queue on this exact key, so holding it blocks the handler's work.
      const turn = connector['queue'].run('app:aad-1', async () => { await gate; });
      const [entry, handlers] = factory.mock.calls[0];
      await handlers.onConversationAction(entry, {
        send: vi.fn(),
        activity: {
          from: { aadObjectId: 'aad-1' },
          channelData: { tenant: { id: 't' } },
          conversation: { conversationType: 'personal', id: 'conv-1' },
          replyToId: 'card-1',
          value: { action: { data: {
            action: 'switch', conversationId: 'legion-2', key: 'app:alice',
          } } },
        },
      } as never);
      // The handler lists conversations inside queue.run. If the switch used a
      // different key it would start immediately and call the tool despite the
      // in-flight turn still being blocked.
      expect(callTool).not.toHaveBeenCalled();
      expect(updates).toHaveLength(0);
      release();
      await turn;
      await vi.waitFor(() => expect(callTool).toHaveBeenCalledTimes(1));
      expect(callTool).toHaveBeenCalledWith('alice', 'list_conversations', expect.anything());
      await vi.waitFor(() => expect(updates).toHaveLength(1));
    } finally {
      await connector.stop();
    }
  });

  it('can deliver to a channel participant', async () => {
    const { app, deps } = setup();
    const factory = vi.fn<TeamsAppFactory>(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-channel-deliver-'));
    const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
    await connector.start({} as never);
    try {
      expect(connector.canDeliver('team-general')).toBe(true);
      expect(connector.canDeliver('alice')).toBe(true);
    } finally {
      await connector.stop();
    }
  });

  it('accepts an approval action in a channel', async () => {
    const { app, deps } = setup();
    const factory = vi.fn<TeamsAppFactory>(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-channel-approval-'));
    const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
    const callTool = vi.fn(async () => ({
      result: { status: 'success', data: { results: [{ approvalId: 'ap-1', outcome: 'approve' }] } },
    }));
    await connector.start({ callTool } as never);
    try {
      const [entry, handlers] = factory.mock.calls[0];
      const send = vi.fn();
      const response = await handlers.onApproval(entry, {
        send,
        activity: {
          from: { aadObjectId: 'aad-1', name: 'Alice' },
          channelData: {
            tenant: { id: 't' },
            channel: { id: '19:channel@thread.tacv2', name: 'General', type: 'standard' },
            team: { id: 'team-1', name: 'Engineering' },
            replyChain: { id: 'root' },
          },
          conversation: {
            id: '19:channel@thread.tacv2;messageid=root',
            conversationType: 'channel',
          },
          value: { action: { data: {
            approvalId: 'ap-1',
            tool: 'file_write',
            argsText: '{"path":"test.txt"}',
            requesterId: 'assistant',
          } } },
        },
      } as never, 'approve');
      expect(callTool).toHaveBeenCalledWith('alice', 'approval_response', expect.objectContaining({
        decisions: [{ approvalId: 'ap-1', decision: 'approve' }],
      }));
      expect(response).toHaveProperty('body.type', 'application/vnd.microsoft.card.adaptive');
    } finally {
      await connector.stop();
    }
  });

  it('uses the channel thread key for a tool action', async () => {
    const { app, deps } = setup();
    const factory = vi.fn<TeamsAppFactory>(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-channel-tool-'));
    const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
    const callTool = vi.fn(async () => ({ result: { status: 'success' }, conversationId: 'c' }));
    await connector.start({ callTool } as never);
    try {
      const key = 'app:team-general:19:channel@thread.tacv2;messageid=root';
      connector['state']!.legionConversations[key] = 'legion-1';
      const [entry, handlers] = factory.mock.calls[0];
      await handlers.onToolAction(entry, {
        send: vi.fn(),
        activity: {
          from: { aadObjectId: 'aad-1', name: 'Alice' },
          channelData: {
            tenant: { id: 't' },
            channel: { id: '19:channel@thread.tacv2', name: 'General', type: 'standard' },
            team: { id: 'team-1', name: 'Engineering' },
            replyChain: { id: 'root' },
          },
          conversation: {
            id: '19:channel@thread.tacv2;messageid=root',
            conversationType: 'channel',
          },
          replyToId: 'card-1',
          value: { action: { data: { tool: 'teams__post_reaction' } } },
        },
      } as never);
      await vi.waitFor(() => expect(callTool).toHaveBeenCalledWith(
        'alice',
        'teams__post_reaction',
        {},
        { conversationId: 'legion-1' },
      ));
    } finally {
      await connector.stop();
    }
  });

  it('uses the thread key when a channel reply chain supplies the message id', async () => {
    const { app, deps, updates } = setup();
    const factory = vi.fn<TeamsAppFactory>(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-channel-tool-thread-'));
    const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
    const callTool = vi.fn(async () => ({ result: { status: 'success' }, conversationId: 'c' }));
    await connector.start({ callTool } as never);
    try {
      const key = 'app:team-general:19:channel@thread.tacv2;messageid=root';
      connector['state']!.legionConversations[key] = 'legion-1';
      const [entry, handlers] = factory.mock.calls[0];
      await handlers.onToolAction(entry, {
        send: vi.fn(),
        activity: {
          from: { aadObjectId: 'aad-1', name: 'Alice' },
          channelData: {
            tenant: { id: 't' },
            channel: { id: '19:channel@thread.tacv2', name: 'General', type: 'standard' },
            team: { id: 'team-1', name: 'Engineering' },
            replyChain: { id: 'root' },
          },
          conversation: {
            id: '19:channel@thread.tacv2',
            conversationType: 'channel',
          },
          replyToId: 'card-1',
          value: { action: { data: { tool: 'teams__post_reaction' } } },
        },
      } as never);
      await vi.waitFor(() => expect(callTool).toHaveBeenCalledWith(
        'alice',
        'teams__post_reaction',
        {},
        { conversationId: 'legion-1' },
      ));
      await vi.waitFor(() => expect(updates).toHaveLength(1));
      expect(updates[0]).toMatchObject({
        conversationId: '19:channel@thread.tacv2;messageid=root',
        activityId: 'card-1',
      });
    } finally {
      await connector.stop();
    }
  });

  it('rejects an unknown channel switch clicker before listing or binding', async () => {
    const { app, deps, updates } = setup();
    const factory = vi.fn<TeamsAppFactory>(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-channel-switch-unknown-'));
    const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
    const callTool = vi.fn(async () => ({
      result: { status: 'success', data: { conversations: [
        { id: 'legion-2', resolvedTitle: 'Second', messageCount: 2,
          updatedAt: '2026-11-25T00:00:00.000Z', status: 'active' },
      ] } },
      conversationId: 'c',
    }));
    await connector.start({ callTool } as never);
    try {
      const key = 'app:team-general:19:channel@thread.tacv2;messageid=root';
      connector['state']!.legionConversations[key] = 'legion-1';
      const [entry, handlers] = factory.mock.calls[0];
      const invoke = (data: Record<string, unknown>) => handlers.onConversationAction(entry, {
        send: vi.fn(),
        activity: {
          from: { aadObjectId: 'aad-9', name: 'Mallory' },
          channelData: {
            tenant: { id: 't' },
            channel: { id: '19:channel@thread.tacv2', name: 'General', type: 'standard' },
            team: { id: 'team-1', name: 'Engineering' },
            replyChain: { id: 'root' },
          },
          conversation: {
            id: '19:channel@thread.tacv2;messageid=root',
            conversationType: 'channel',
          },
          replyToId: 'card-1',
          value: { action: { data } },
        },
      } as never);
      expect(await invoke({ action: 'switch', offset: 0 }))
        .toHaveProperty('body.value', 'Not registered.');
      expect(await invoke({ action: 'switch', conversationId: 'legion-2', key }))
        .toHaveProperty('body.value', 'Not registered.');
      expect(callTool).not.toHaveBeenCalled();
      expect(updates).toHaveLength(0);
      expect(connector['state']!.legionConversations[key]).toBe('legion-1');
    } finally {
      await connector.stop();
    }
  });

  it('rejects private and shared channels for approval, tool, and switch invokes', async () => {
    const { app, deps, updates } = setup();
    const factory = vi.fn<TeamsAppFactory>(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-channel-type-'));
    const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
    const callTool = vi.fn(async (_user: string, tool: string) =>
      tool === 'approval_response'
        ? { result: { status: 'success', data: {
          results: [{ approvalId: 'ap-1', outcome: 'approve' }],
        } } }
        : { result: { status: 'success' }, conversationId: 'c' });
    await connector.start({ callTool } as never);
    try {
      const [entry, handlers] = factory.mock.calls[0];
      const activity = (type: string | undefined, value: unknown) => ({
        from: { aadObjectId: 'aad-1', name: 'Alice' },
        channelData: {
          tenant: { id: 't' },
          channel: {
            id: '19:channel@thread.tacv2',
            name: 'General',
            ...(type === undefined ? {} : { type }),
          },
          team: { id: 'team-1', name: 'Engineering' },
          replyChain: { id: 'root' },
        },
        conversation: {
          id: '19:channel@thread.tacv2;messageid=root',
          conversationType: 'channel',
        },
        replyToId: 'card-1',
        value: { action: { data: value } },
      });
      for (const type of ['private', 'shared']) {
        expect(await handlers.onApproval(
          entry,
          { send: vi.fn(), activity: activity(type, { approvalId: 'ap-1' }) } as never,
          'approve',
        )).toHaveProperty('body.value', 'Only standard channels are supported.');
        expect(await handlers.onToolAction(
          entry,
          { send: vi.fn(), activity: activity(type, { tool: 'teams__post_reaction' }) } as never,
        )).toHaveProperty('body.value', 'Only standard channels are supported.');
        expect(await handlers.onConversationAction(
          entry,
          { send: vi.fn(), activity: activity(type, { action: 'switch', offset: 0 }) } as never,
        )).toHaveProperty('body.value', 'Only standard channels are supported.');
      }
      expect(callTool).not.toHaveBeenCalled();
      expect(updates).toHaveLength(0);
      // A missing channel type is treated as standard.
      const approved = await handlers.onApproval(
        entry,
        { send: vi.fn(), activity: activity(undefined, { approvalId: 'ap-1' }) } as never,
        'approve',
      );
      expect(approved).toHaveProperty('body.type', 'application/vnd.microsoft.card.adaptive');
      expect(callTool).toHaveBeenCalledOnce();
    } finally {
      await connector.stop();
    }
  });

  it('rejects a channel card action with a bare conversation id and no reply chain', async () => {
    const { app, deps, updates } = setup();
    const factory = vi.fn<TeamsAppFactory>(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-channel-card-missing-thread-'));
    const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
    const callTool = vi.fn(async () => ({ result: { status: 'success' }, conversationId: 'c' }));
    await connector.start({ callTool } as never);
    try {
      const [entry, handlers] = factory.mock.calls[0];
      const activity = (value: unknown) => ({
        from: { aadObjectId: 'aad-1', name: 'Alice' },
        channelData: {
          tenant: { id: 't' },
          channel: { id: '19:channel@thread.tacv2', name: 'General', type: 'standard' },
          team: { id: 'team-1', name: 'Engineering' },
        },
        conversation: { id: '19:channel@thread.tacv2', conversationType: 'channel' },
        replyToId: 'card-1',
        value: { action: { data: value } },
      });
      expect(await handlers.onToolAction(
        entry,
        { send: vi.fn(), activity: activity({ tool: 'teams__post_reaction' }) } as never,
      )).toHaveProperty('body.value', 'Unable to read the channel conversation.');
      expect(await handlers.onConversationAction(
        entry,
        { send: vi.fn(), activity: activity({ action: 'switch', offset: 0 }) } as never,
      )).toHaveProperty('body.value', 'Unable to read the channel conversation.');
      expect(callTool).not.toHaveBeenCalled();
      expect(updates).toHaveLength(0);
    } finally {
      await connector.stop();
    }
  });

  it('does not report a channel participant deliverable when channels are disabled', async () => {
    const { app, deps, participants } = setup();
    participants.push({
      id: 'team-mixed', name: 'Mixed', type: 'user', tools: {}, status: 'active',
      identities: [
        { connector: 'teams-channel', externalId: '19:channel@thread.tacv2' },
        { connector: 'teams-group', externalId: '19:g@thread.v2' },
      ],
    });
    const factory = vi.fn<TeamsAppFactory>(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-channel-can-deliver-'));
    const connector = new TeamsConnector(
      { stateDir: dir, transport: 'socket', channels: false }, deps, factory,
    );
    await connector.start({} as never);
    try {
      expect(connector.canDeliver('team-general')).toBe(false);
      expect(connector.canDeliver('team-mixed')).toBe(true);
      expect(connector.canDeliver('alice')).toBe(true);
    } finally {
      await connector.stop();
    }
  });

});

describe('TeamsConnector account requests', () => {
  it.each(['Approve', 'Decline'] as const)('dispatches the nested %s confirmation through the SDK router', async (title) => {
    const s = await accountSetup();
    try {
      const request = accountRequest(personalDelivery);
      s.state.accountRequests[request.id] = request;
      const form = accountReviewCard(request, {}).actions?.find((action) => action.title === title);
      if (form?.type !== 'Action.ShowCard' || !form.card) throw new Error(`Missing ${title} form`);
      const inputs: Record<string, string> = title === 'Approve'
        ? { name: 'Edited Taylor', groups: '["staff"]', contacts: '[]', contactGroups: '["helpdesk"]',
          tools: '{}', workspaceRoot: 'teams' }
        : { reason: 'Duplicate request' };
      const inputIds = form.card.body?.filter((element) => element.type === 'Input.Text').map(({ id }) => id);
      expect(inputIds).toEqual(expect.arrayContaining(Object.keys(inputs)));
      const responses = await dispatchCard(s, reviewActivity(personalDelivery, {}), executeButton(form.card, 'Confirm'), inputs);

      expect(responses).toEqual([expect.objectContaining({ body: expect.objectContaining({ value: 'Reviewing account request…' }) })]);
      const action = title === 'Approve' ? 'approve' : 'decline';
      await vi.waitFor(() => expect(s.sent).toHaveLength(1));
      expect(s.toolCalls[0]).toEqual({ participant: 'reviewer', tool: 'teams__review_account_request',
        args: { requestId: request.id, action } });
      if (title === 'Approve') {
        expect(s.state.accountRequests[request.id].status).toBe('approved');
        expect(s.toolCalls.find((call) => call.tool === 'create_user')?.args).toEqual({
          id: `teams-request-${request.id}`, name: 'Edited Taylor', groups: ['staff'], contacts: [],
          contactGroups: ['helpdesk'], tools: {}, workspaceRoot: 'teams',
        });
      } else {
        expect(s.state.accountRequests[request.id]).toMatchObject({ status: 'declined', declineReason: 'Duplicate request' });
        expect(s.toolCalls).toHaveLength(1);
      }
    } finally { await s.connector.stop(); }
  });

  it.each(['approve', 'decline'] as const)(
    'sends %s through the review tool and leaves the request pending when AuthEngine denies it',
    async (action) => {
      const s = await accountSetup();
      const log = vi.spyOn(console, 'error').mockImplementation(() => {});
      try {
        s.state.accountRequests[accountRequestId] = accountRequest(personalDelivery);
        s.denyReview(true);
        const response = await s.handlers.onAccountReview(s.entry, {
          send: vi.fn(),
          activity: reviewActivity(personalDelivery, action === 'approve' ? approveData() : declineData),
        } as never);

        expect(JSON.stringify(response.body)).toContain('Reviewing account request');
        await vi.waitFor(() => expect(s.updates.length).toBeGreaterThan(0));
        expect(s.callTool).toHaveBeenCalledWith(
          'reviewer', 'teams__review_account_request',
          expect.objectContaining({ requestId: accountRequestId, action }), { conversationId: '' },
        );
        expect(s.callTool.mock.calls.map((call) => call[1])).not.toContain('create_user');
        expect(s.callTool.mock.calls.map((call) => call[1])).not.toContain('pair');
        expect(s.state.accountRequests[accountRequestId].status).toBe('pending');
        expect(JSON.stringify(s.updates.at(-1)!.activity)).toContain('Account request pending review');
      } finally {
        log.mockRestore();
        await s.connector.stop();
      }
    },
  );

  it('has no connector reviewer allowlist; AuthEngine authorizes any paired user', async () => {
    const s = await accountSetup();
    try {
      s.state.accountRequests[accountRequestId] = accountRequest(personalDelivery);
      await s.handlers.onAccountReview(s.entry, {
        send: vi.fn(),
        activity: reviewActivity(personalDelivery, approveData(), 'aad-1'),
      } as never);

      await vi.waitFor(() => expect(s.state.accountRequests[accountRequestId].status).toBe('approved'));
      await vi.waitFor(() => expect(s.sent.length).toBeGreaterThan(0));
      expect(s.callTool).toHaveBeenCalledWith(
        'alice', 'teams__review_account_request',
        expect.objectContaining({ requestId: accountRequestId, action: 'approve' }), { conversationId: '' },
      );
      expect(s.toolCalls.filter((call) => call.tool === 'create_user')).toEqual([
        expect.objectContaining({ participant: 'alice' }),
      ]);
      expect(s.toolCalls.filter((call) => call.tool === 'pair')).toEqual([
        expect.objectContaining({ participant: 'alice' }),
      ]);
    } finally { await s.connector.stop(); }
  });

  it.each([
    ['personal', 'reviewer', personalDelivery],
    ['group', 'team-eng', groupDelivery],
    ['channel', 'team-general', channelDelivery],
  ] as const)('lets an authorized reviewer decide in a %s destination', async (_type, destination, delivery) => {
    const s = await accountSetup({ accountRequests: { reviewDestinationParticipantId: destination } });
    try {
      s.state.accountRequests[accountRequestId] = accountRequest(delivery);
      const response = await s.handlers.onAccountReview(s.entry, {
        send: vi.fn(), activity: reviewActivity(delivery, approveData()),
      } as never);

      expect(JSON.stringify(response.body)).toContain('Reviewing account request');
      await vi.waitFor(() => expect(s.state.accountRequests[accountRequestId].status).toBe('approved'));
      await vi.waitFor(() => expect(s.updates.length).toBeGreaterThan(0));
      await vi.waitFor(() => expect(s.sent.length).toBeGreaterThan(0));
      const update = s.updates.at(-1)!;
      // Channel cards live in a reply thread; the SDK update must target the
      // thread conversation id, never the bare channel root.
      const target = delivery.conversationType === 'channel'
        ? delivery.threadId ?? delivery.conversationId
        : delivery.conversationId;
      expect(update).toMatchObject({ conversationId: target, activityId: 'card-1' });
      if (delivery.conversationType === 'channel') {
        expect(s.updates.map((entry) => entry.conversationId)).not.toContain(delivery.conversationId);
      }
      expect(JSON.stringify(update.activity)).toContain('Account request approved');
      expect((update.activity as { attachments?: Array<{ content?: { actions?: unknown[] } }> })
        .attachments?.[0]?.content?.actions ?? []).toHaveLength(0);
    } finally { await s.connector.stop(); }
  });

  it('keeps a pending request actionable when create_user is denied', async () => {
    const s = await accountSetup();
    const log = vi.spyOn(console, 'error').mockImplementation(() => {});
    try {
      s.state.accountRequests[accountRequestId] = accountRequest(personalDelivery);
      s.failures.create = 'requires_approval';
      await s.handlers.onAccountReview(s.entry, {
        send: vi.fn(), activity: reviewActivity(personalDelivery, approveData()),
      } as never);

      await vi.waitFor(() => expect(s.updates.length).toBeGreaterThan(0));
      expect(s.state.accountRequests[accountRequestId].status).toBe('pending');
      const card = JSON.stringify(s.updates.at(-1)!.activity);
      expect(card).toContain('Account request pending review');
      expect(card).toContain('"title":"Approve"');
      expect(card).not.toContain('requires_approval');
    } finally {
      log.mockRestore();
      await s.connector.stop();
    }
  });

  it('offers a retry-pairing action after the account was created but pairing was denied', async () => {
    const s = await accountSetup();
    const log = vi.spyOn(console, 'error').mockImplementation(() => {});
    try {
      s.state.accountRequests[accountRequestId] = accountRequest(personalDelivery);
      s.failures.pair = 'denied by policy for Taylor';
      await s.handlers.onAccountReview(s.entry, {
        send: vi.fn(), activity: reviewActivity(personalDelivery, approveData()),
      } as never);

      await vi.waitFor(() => expect(s.updates.length).toBeGreaterThan(0));
      const request = s.state.accountRequests[accountRequestId];
      expect(request.status).toBe('created');
      const card = JSON.stringify(s.updates.at(-1)!.activity);
      expect(card).toContain('Account created; Teams pairing pending');
      expect(card).toContain('Retry pairing');
      expect(card).not.toContain('denied by policy');
      expect(card).not.toContain('Input.Text');

      s.failures.pair = undefined;
      const button = executeButton(attachedCard(s.updates.at(-1)!.activity), 'Retry pairing');
      const responses = await dispatchCard(s, reviewActivity(personalDelivery, {}), button);
      expect(JSON.stringify(responses)).toContain('Retrying account pairing');
      await vi.waitFor(() => expect(s.sent).toHaveLength(1));
      expect(s.state.accountRequests[accountRequestId].status).toBe('approved');
      expect(s.toolCalls.filter((call) => call.tool === 'create_user')).toHaveLength(1);
    } finally {
      log.mockRestore();
      await s.connector.stop();
    }
  });

  it.each(['unpaired', 'retired'] as const)('rejects a reviewer %s while the decision waits behind a card update', async (change) => {
    const s = await accountSetup();
    const log = vi.spyOn(console, 'error').mockImplementation(() => {});
    const updating = deferred<void>();
    const release = deferred<void>();
    try {
      const request = accountRequest(personalDelivery);
      s.state.accountRequests[accountRequestId] = request;
      s.app.api.conversations.updateActivity = async () => {
        updating.resolve();
        await release.promise;
      };
      s.denyReview(true);
      await s.handlers.onAccountReview(s.entry, { activity: reviewActivity(personalDelivery, approveData(), 'aad-1') } as never);
      await updating.promise;
      s.denyReview(false);
      const queued = await s.handlers.onAccountReview(s.entry, { activity: reviewActivity(personalDelivery, approveData()) } as never);
      expect(queued).toHaveProperty('body.value', 'Reviewing account request…');
      const actor = s.participants.find(({ id }) => id === reviewer.id)!;
      if (change === 'unpaired') actor.identities = [];
      else actor.status = 'retired';
      release.resolve();
      await new Promise<void>((resolve) => setImmediate(resolve));

      expect(s.toolCalls.map(({ participant, tool }) => [participant, tool])).toEqual([
        ['alice', 'teams__review_account_request'],
      ]);
      expect(s.state.accountRequests[accountRequestId]).toEqual(request);
    } finally {
      release.resolve();
      // If the regression executes, let its background update drain before closing the test.
      if (s.callTool.mock.calls.length > 1) await vi.waitFor(() => expect(s.sent).toHaveLength(1));
      log.mockRestore();
      await s.connector.stop();
    }
  });

  it.each(['groups', 'contacts', 'contactGroups', 'tools', 'workspaceRoot'] as const)(
    'rejects oversized UTF-8 review data in %s before calling any tool', async (field) => {
      const s = await accountSetup({ maxCardBytes: 1024 });
      try {
        const request = accountRequest(personalDelivery);
        s.state.accountRequests[request.id] = request;
        const wide = '界'.repeat(400);
        const value = field === 'workspaceRoot' ? wide
          : JSON.stringify(field === 'tools' ? { [wide]: 'auto' } : [wide]);
        const data = approveData({ [field]: value });
        expect(JSON.stringify(data).length).toBeLessThan(1024);
        const response = await s.handlers.onAccountReview(s.entry, { activity: reviewActivity(personalDelivery, data) } as never);

        expect(response).toHaveProperty('body.value', 'Check the review fields and try again.');
        expect(s.callTool).not.toHaveBeenCalled();
        expect(s.state.accountRequests[request.id]).toEqual(request);
      } finally {
        if (s.callTool.mock.calls.length > 0) await vi.waitFor(() => expect(s.sent).toHaveLength(1));
        await s.connector.stop();
      }
    },
  );

  it('constructs a retry decision from the saved creation without parsing card inputs', async () => {
    const s = await accountSetup();
    try {
      const creation = {
        id: `teams-request-${accountRequestId}`,
        name: 'Saved Taylor',
        settings: { workspaceRoot: 'teams' },
      };
      s.state.accountRequests[accountRequestId] = accountRequest(personalDelivery, {
        status: 'created',
        creation,
        resolvedAt: undefined,
      });
      s.participants.push({
        id: creation.id, name: creation.name, type: 'user', tools: {}, status: 'active', identities: [],
      });
      await s.handlers.onAccountReview(s.entry, {
        send: vi.fn(),
        activity: reviewActivity(personalDelivery, {
          requestId: accountRequestId, action: 'account-review', decision: 'approve', tools: '{invalid',
        }),
      } as never);

      await vi.waitFor(() => expect(s.state.accountRequests[accountRequestId].status).toBe('approved'));
      await vi.waitFor(() => expect(s.sent.length).toBeGreaterThan(0));
      expect(s.state.accountRequests[accountRequestId].creation).toEqual(creation);
      expect(s.toolCalls.filter((call) => call.tool === 'create_user')).toHaveLength(0);
      expect(s.toolCalls.filter((call) => call.tool === 'pair')).toHaveLength(1);
    } finally { await s.connector.stop(); }
  });

  it.each([
    ['unlinked', []],
    ['mismatched', [{ connector: 'teams', externalId: 'aad-someone-else' }]],
  ] as const)(
    'fails an uncertain creating retry safely when the reserved participant is %s',
    async (kind, identities) => {
      const s = await accountSetup();
      const log = vi.spyOn(console, 'error').mockImplementation(() => {});
      try {
        const creation = {
          id: `teams-request-${accountRequestId}`,
          name: 'Saved Taylor',
          settings: { workspaceRoot: 'teams' },
        };
        s.state.accountRequests[accountRequestId] = accountRequest(personalDelivery, {
          status: 'creating',
          creation,
        });
        s.participants.push({
          id: creation.id,
          name: kind === 'mismatched' ? 'Different Taylor' : creation.name,
          type: 'user', tools: {}, status: 'active',
          identities: identities.map((identity) => ({ ...identity })),
        });

        await s.handlers.onAccountReview(s.entry, {
          send: vi.fn(),
          activity: reviewActivity(personalDelivery, {
            requestId: accountRequestId, action: 'account-review', decision: 'approve',
          }),
        } as never);

        await vi.waitFor(() => expect(s.updates.length).toBeGreaterThan(0));
        expect(s.state.accountRequests[accountRequestId].status).toBe('creating');
        const card = JSON.stringify(s.updates.at(-1)!.activity);
        expect(card).toContain('Account creation in progress');
        expect(card).toContain('Retry pairing');
        expect(card).toContain(`"requestId":"${accountRequestId}"`);
        expect(card).toContain('"decision":"approve"');
        expect(card).not.toContain('Input.Text');
        expect(log).toHaveBeenCalledWith(
          expect.stringContaining('review failed'), expect.stringMatching(/operator/i),
        );
        expect(s.toolCalls.filter(
          (call) => call.tool === 'create_user' || call.tool === 'pair',
        )).toEqual([]);
      } finally {
        log.mockRestore();
        await s.connector.stop();
      }
    },
  );

  it('reconciles a creating retry after an operator manually pairs the reserved participant', async () => {
    const s = await accountSetup();
    const log = vi.spyOn(console, 'error').mockImplementation(() => {});
    try {
      const creation = {
        id: `teams-request-${accountRequestId}`,
        name: 'Saved Taylor',
        settings: { workspaceRoot: 'teams' },
      };
      s.state.accountRequests[accountRequestId] = accountRequest(personalDelivery, {
        status: 'creating',
        creation,
      });
      const target = {
        id: creation.id, name: creation.name, type: 'user', tools: {}, status: 'active',
        identities: [] as Array<{ connector: string; externalId: string }>,
      };
      s.participants.push(target);

      // Before manual pairing the retry fails for operator attention.
      await s.handlers.onAccountReview(s.entry, {
        send: vi.fn(),
        activity: reviewActivity(personalDelivery, {
          requestId: accountRequestId, action: 'account-review', decision: 'approve',
        }),
      } as never);
      await vi.waitFor(() => expect(s.updates.length).toBeGreaterThan(0));
      expect(s.state.accountRequests[accountRequestId].status).toBe('creating');
      const retryCard = JSON.stringify(s.updates.at(-1)!.activity);
      expect(retryCard).toContain('Account creation in progress');
      expect(retryCard).toContain('Retry pairing');
      expect(retryCard).not.toContain('Input.Text');

      // The operator verifies and links the exact reserved participant, then
      // the reviewer retries without any editable card inputs.
      target.identities = [{ connector: 'teams', externalId: requester.externalId }];
      await s.handlers.onAccountReview(s.entry, {
        send: vi.fn(),
        activity: reviewActivity(personalDelivery, {
          requestId: accountRequestId, action: 'account-review', decision: 'approve',
        }),
      } as never);

      await vi.waitFor(() => expect(s.state.accountRequests[accountRequestId].status).toBe('approved'));
      await vi.waitFor(() => expect(s.sent.length).toBeGreaterThan(0));
      const card = JSON.stringify(s.updates.at(-1)!.activity);
      expect(card).toContain('Account request approved');
      expect(card).not.toContain('Input.Text');
      expect(s.toolCalls.filter((call) => call.tool === 'create_user')).toHaveLength(0);
      expect(s.toolCalls.filter((call) => call.tool === 'pair')).toHaveLength(0);
    } finally {
      log.mockRestore();
      await s.connector.stop();
    }
  });

  it('rejects an unpaired or retired actor without calling the review tool', async () => {
    const s = await accountSetup();
    try {
      s.state.accountRequests[accountRequestId] = accountRequest(personalDelivery);
      const unpaired = await s.handlers.onAccountReview(s.entry, {
        send: vi.fn(),
        activity: reviewActivity(personalDelivery, approveData(), 'aad-unknown'),
      } as never);
      expect(unpaired).toHaveProperty('body.value', 'Not registered.');

      s.participants.push({
        id: 'retired-reviewer', name: 'Former', type: 'user', tools: {}, status: 'retired',
        identities: [{ connector: 'teams', externalId: 'aad-retired' }],
      });
      const retired = await s.handlers.onAccountReview(s.entry, {
        send: vi.fn(),
        activity: reviewActivity(personalDelivery, approveData(), 'aad-retired'),
      } as never);
      expect(retired).toHaveProperty('body.value', 'Not registered.');
      expect(s.callTool).not.toHaveBeenCalled();
      expect(s.state.accountRequests[accountRequestId].status).toBe('pending');
    } finally { await s.connector.stop(); }
  });

  it('denies direct generic execution of the review tool without a card invocation', async () => {
    const s = await accountSetup();
    try {
      s.state.accountRequests[accountRequestId] = accountRequest(personalDelivery);
      const tool = s.connector.tools().find(
        (candidate) => candidate.name === 'teams__review_account_request',
      ) as Tool;
      expect(tool).toBeDefined();
      const result = await tool.execute(
        { requestId: accountRequestId, action: 'approve' },
        { participant: { id: 'reviewer' } } as never,
      );
      expect(result).toMatchObject({ status: 'error' });
      expect(s.state.accountRequests[accountRequestId].status).toBe('pending');
      expect(s.callTool).not.toHaveBeenCalled();
    } finally { await s.connector.stop(); }
  });

  it.each([
    ['an expired request', accountRequest(personalDelivery, {
      createdAt: new Date(Date.now() - 8 * 24 * 60 * 60 * 1000).toISOString(),
    }), personalDelivery, 'This account request is no longer available.'],
    ['a wrong-route card', accountRequest(personalDelivery),
      { ...personalDelivery, activityId: 'other-card' }, 'This review card is no longer valid.'],
    ['a card for a closed request', accountRequest(personalDelivery, { status: 'declined', resolvedAt: new Date().toISOString() }),
      personalDelivery, 'Account request declined'],
  ] as const)('rejects %s before dispatch', async (_name, request, delivery, expected) => {
    const s = await accountSetup();
    try {
      s.state.accountRequests[accountRequestId] = request;
      const response = await s.handlers.onAccountReview(s.entry, {
        send: vi.fn(), activity: reviewActivity(delivery, approveData()),
      } as never);
      expect(JSON.stringify(response.body)).toContain(expected);
      expect(s.callTool).not.toHaveBeenCalled();
    } finally { await s.connector.stop(); }
  });

  it('acks a review click before the deferred core call resolves', async () => {
    const s = await accountSetup();
    const log = vi.spyOn(console, 'error').mockImplementation(() => {});
    try {
      s.state.accountRequests[accountRequestId] = accountRequest(personalDelivery);
      const pending = deferred<{ result: { status: string; error?: string }; conversationId: string }>();
      s.callTool.mockImplementationOnce(() => pending.promise);
      const response = await s.handlers.onAccountReview(s.entry, {
        send: vi.fn(), activity: reviewActivity(personalDelivery, approveData()),
      } as never);

      expect(JSON.stringify(response.body)).toContain('Reviewing account request');
      expect(s.callTool).toHaveBeenCalledOnce();
      expect(s.updates).toHaveLength(0);

      pending.resolve({ result: { status: 'error', error: 'hidden' }, conversationId: '' });
      await vi.waitFor(() => expect(s.updates.length).toBeGreaterThan(0));
      expect(s.state.accountRequests[accountRequestId].status).toBe('pending');
    } finally {
      log.mockRestore();
      await s.connector.stop();
    }
  });

  it('keeps the final decision when the requester DM notification fails and a later retry shows it', async () => {
    const s = await accountSetup();
    const log = vi.spyOn(console, 'error').mockImplementation(() => {});
    try {
      s.state.accountRequests[accountRequestId] = accountRequest(personalDelivery);
      s.app.send = vi.fn(async (conversationId: string) => {
        if (conversationId === 'request-dm') throw new Error('DM unavailable');
        s.sent.push({ conversationId, activity: undefined });
        return { id: 'sent-1' };
      });
      await s.handlers.onAccountReview(s.entry, {
        send: vi.fn(), activity: reviewActivity(personalDelivery, approveData()),
      } as never);

      await vi.waitFor(() => expect(s.state.accountRequests[accountRequestId].status).toBe('approved'));
      await vi.waitFor(() => expect(s.updates.length).toBeGreaterThan(0));
      await vi.waitFor(() => expect(s.app.send).toHaveBeenCalledWith('request-dm', expect.anything()));
      const retried = await s.handlers.onAccountRequestRetry(s.entry, {
        send: vi.fn(),
        activity: {
          from: { aadObjectId: 'aad-requester', name: 'Taylor' },
          channelData: { tenant: { id: 't' } },
          conversation: { id: 'request-dm', conversationType: 'personal' },
          replyToId: 'request-card',
          value: { action: { data: {} } },
        },
      } as never);
      expect(JSON.stringify(retried.body)).toContain('Account request approved');
      expect(s.state.accountRequests[accountRequestId].status).toBe('approved');
    } finally {
      log.mockRestore();
      await s.connector.stop();
    }
  });

  it.each([
    ['group', 'team-eng', groupDelivery],
    ['channel', 'team-general', channelDelivery],
  ] as const)(
    'posts a safe read-only follow-up in a %s destination when the card update fails',
    async (_type, destination, delivery) => {
      const s = await accountSetup({ accountRequests: { reviewDestinationParticipantId: destination } });
      const log = vi.spyOn(console, 'error').mockImplementation(() => {});
      try {
        s.state.accountRequests[accountRequestId] = accountRequest(delivery);
        s.failures.pair = 'pair denied for Taylor';
        s.app.api.conversations.updateActivity = vi.fn(async () => {
          throw new Error('card update failed');
        });
        await s.handlers.onAccountReview(s.entry, {
          send: vi.fn(), activity: reviewActivity(delivery, approveData()),
        } as never);

        await vi.waitFor(() => expect(s.sent.length).toBeGreaterThan(0));
        const fallback = JSON.stringify(s.sent.at(-1)!.activity);
        expect(fallback).toContain('Account created; Teams pairing pending');
        expect(fallback).not.toContain('Action.Execute');
        expect(fallback).not.toContain('pair denied');
        expect(fallback).not.toContain('Input.Text');
        const target = delivery.conversationType === 'channel'
          ? delivery.threadId ?? delivery.conversationId
          : delivery.conversationId;
        expect(s.sent.at(-1)!.conversationId).toBe(target);
        if (delivery.conversationType === 'channel') {
          expect(s.sent.map((entry) => entry.conversationId)).not.toContain(delivery.conversationId);
        }
      } finally {
        log.mockRestore();
        await s.connector.stop();
      }
    },
  );

  it('acks a submission, persists the request, then delivers and records the review', async () => {
    const s = await accountSetup();
    try {
      const button = executeButton(accountRequestCard('Taylor', 'ABCD1234'), 'Submit request');
      const responses = await dispatchCard(s, requesterActivity(), button, { name: 'Taylor', note: 'New starter' });

      expect(JSON.stringify(responses)).toContain('Submitting your account request');
      expect(JSON.stringify(responses)).not.toContain('pending review');
      // The Team API is not touched until after the invoke has been acknowledged.
      expect(s.sent).toHaveLength(0);
      await vi.waitFor(() => {
        const request = Object.values(s.state.accountRequests)[0];
        expect(request?.reviewDelivery).toBeDefined();
      });
      const request = Object.values(s.state.accountRequests)[0];
      expect(request).toMatchObject({
        name: 'Taylor', note: 'New starter', status: 'pending',
        requester: { appId: 'app', tenantId: 't', externalId: 'aad-requester', conversationId: 'request-dm' },
        reviewDelivery: {
          appId: 'app', tenantId: 't', conversationType: 'personal',
          conversationId: 'conv-new', activityId: 'activity-1',
        },
      });
      expect(s.sent.some((entry) => entry.conversationId === 'conv-new')).toBe(true);
      await vi.waitFor(() => expect(s.updates.length).toBeGreaterThan(0));
      expect(JSON.stringify(s.updates.at(-1)!.activity)).toContain('pending review');
    } finally { await s.connector.stop(); }
  });

  it('returns only generic pending status for an existing request from another bot and DM', async () => {
    const s = await accountSetup();
    try {
      s.state.accountRequests[accountRequestId] = accountRequest(undefined, {
        requester: { ...requester, appId: 'other-app', conversationId: 'other-dm' },
      });
      const response = await s.handlers.onAccountRequest(s.entry, {
        send: vi.fn(),
        activity: {
          from: { aadObjectId: 'aad-requester', name: 'Taylor' },
          channelData: { tenant: { id: 't' } },
          conversation: { id: 'request-dm', conversationType: 'personal' },
          replyToId: 'request-card',
          value: { action: { data: { name: 'Taylor' } } },
        },
      } as never);

      expect(JSON.stringify(response.body)).toContain('already pending review');
      expect(Object.keys(s.state.accountRequests)).toEqual([accountRequestId]);
      expect(s.state.accountRequests[accountRequestId].reviewDelivery).toBeUndefined();
      expect(s.sent).toHaveLength(0);
      expect(s.callTool).not.toHaveBeenCalled();
    } finally { await s.connector.stop(); }
  });

  it('retries delivery of an undelivered request and records the receipt', async () => {
    const s = await accountSetup();
    try {
      s.state.accountRequests[accountRequestId] = accountRequest(undefined);
      const button = executeButton(accountRequestStatusCard('Could not deliver.', true), 'Retry delivery');
      const responses = await dispatchCard(s, requesterActivity(), button);

      expect(JSON.stringify(responses)).toContain('Retrying account request delivery');
      await vi.waitFor(() => expect(s.state.accountRequests[accountRequestId].reviewDelivery).toBeDefined());
      expect(s.state.accountRequests[accountRequestId].requester).toEqual(requester);
    } finally { await s.connector.stop(); }
  });

  it.each(['reserved', 'creating', 'created'] as const)(
    'resends a %s review via the original DM after an invalid receipt is dropped on reload', async (status) => {
      const s = await accountSetup();
      try {
        const creation = { id: `teams-request-${accountRequestId}`, name: 'Saved Taylor', settings: { groups: ['staff'] } };
        s.state.accountRequests[accountRequestId] = accountRequest({ ...personalDelivery, activityId: ' ' }, { status, creation });
        const store = new StateStore(s.dir);
        await store.save(s.state);
        s.state.accountRequests = (await store.load()).accountRequests;
        expect(s.state.accountRequests[accountRequestId].reviewDelivery).toBeUndefined();

        const otherDm = await s.handlers.onAccountRequestRetry(s.entry, { activity: requesterActivity({}, 'other-dm') } as never);
        expect(JSON.stringify(otherDm)).not.toContain('Retrying');
        expect(JSON.stringify(otherDm)).not.toContain('Retry delivery');

        const send = vi.fn(async (_activity: unknown) => ({ id: 'status-card' }));
        await s.handlers.onMessage(s.entry, { activity: { ...requesterActivity(), text: 'Status?' }, send } as never);
        const prompt = attachedCard(send.mock.calls[0][0]);
        expect(JSON.stringify(prompt)).toContain('Retry delivery');
        const response = await s.handlers.onAccountRequestRetry(s.entry, { activity: requesterActivity() } as never);
        expect(JSON.stringify(response)).toContain('Retrying account request delivery');
        await vi.waitFor(() => expect(s.updates).toHaveLength(1));

        expect(s.sent).toHaveLength(1);
        const card = attachedCard(s.sent[0].activity);
        const button = executeButton(card, 'Retry pairing');
        expect(JSON.stringify(card)).not.toContain('Input.Text');
        const current = s.state.accountRequests[accountRequestId];
        expect(current).toMatchObject({ status, creation, reviewDelivery: { activityId: 'activity-1' } });
        const old = await s.handlers.onAccountReview(s.entry, { activity: reviewActivity(personalDelivery, approveData()) } as never);
        expect(old).toHaveProperty('body.value', 'This review card is no longer valid.');
        expect(s.callTool).not.toHaveBeenCalled();
        if (status === 'reserved') {
          const responses = await dispatchCard(s, reviewActivity(current.reviewDelivery!, {}), button);
          expect(JSON.stringify(responses)).toContain('Retrying account pairing');
          await vi.waitFor(() => expect(s.sent).toHaveLength(2));
          expect(s.state.accountRequests[accountRequestId].status).toBe('approved');
          expect(s.toolCalls.find((call) => call.tool === 'create_user')?.args).toEqual({
            id: creation.id, name: creation.name, ...creation.settings,
          });
        }
      } finally { await s.connector.stop(); }
    },
  );

  it('keeps a requester follow-up read-only if the delivery and requester card update both fail', async () => {
    const s = await accountSetup();
    const log = vi.spyOn(console, 'error').mockImplementation(() => {});
    try {
      s.state.accountRequests[accountRequestId] = accountRequest(undefined);
      const send = s.app.send.bind(s.app);
      s.app.send = vi.fn(send).mockRejectedValueOnce(new Error('cannot post review card'));
      s.app.api.conversations.updateActivity = async () => { throw new Error('cannot update requester card'); };
      await s.handlers.onAccountRequestRetry(s.entry, { activity: requesterActivity() } as never);
      await vi.waitFor(() => expect(s.sent).toHaveLength(1));
      expect(attachedCard(s.sent[0].activity).actions ?? []).toEqual([]);
      expect(s.state.accountRequests[accountRequestId].reviewDelivery).toBeUndefined();
    } finally {
      log.mockRestore();
      await s.connector.stop();
    }
  });

  it('offers in-place Retry pairing when a review leaves the saved reservation intact', async () => {
    const s = await accountSetup();
    const log = vi.spyOn(console, 'error').mockImplementation(() => {});
    try {
      s.state.accountRequests[accountRequestId] = accountRequest(personalDelivery, {
        status: 'reserved', creation: { id: `teams-request-${accountRequestId}`, name: 'Saved Taylor', settings: {} },
      });
      s.denyReview(true);
      const context = { activity: reviewActivity(personalDelivery, approveData()) } as never;
      await s.handlers.onAccountReview(s.entry, context);
      await vi.waitFor(() => expect(s.updates).toHaveLength(1));

      const card = attachedCard(s.updates[0].activity);
      expect(card.actions).toEqual([expect.objectContaining({ title: 'Retry pairing' })]);
      expect(JSON.stringify(card)).not.toContain('Input.Text');
      expect(s.state.accountRequests[accountRequestId].status).toBe('reserved');
    } finally {
      log.mockRestore();
      await s.connector.stop();
    }
  });

  it.each(['blocked', 'declined'] as const)('does not resend a %s review without a receipt', async (status) => {
    const s = await accountSetup();
    try {
      s.state.accountRequests[accountRequestId] = accountRequest(undefined, {
        status,
        ...(status === 'blocked'
          ? { creation: { id: `teams-request-${accountRequestId}`, name: 'Saved Taylor', settings: {} } }
          : { resolvedAt: new Date().toISOString() }),
      });
      const response = await s.handlers.onAccountRequestRetry(s.entry, { activity: requesterActivity() } as never);
      expect(JSON.stringify(response)).not.toContain('Retry');
      expect(s.sent).toHaveLength(0);
      expect(s.callTool).not.toHaveBeenCalled();
    } finally { await s.connector.stop(); }
  });

  it('shows recoverable status on a stale submission from a requester who is now registered', async () => {
    const s = await accountSetup();
    try {
      s.state.accountRequests[accountRequestId] = accountRequest(undefined, {
        status: 'approved',
        resolvedAt: new Date().toISOString(),
        requester: { ...requester, externalId: 'aad-1', conversationId: 'conv-1' },
      });
      const response = await s.handlers.onAccountRequest(s.entry, {
        send: vi.fn(),
        activity: {
          from: { aadObjectId: 'aad-1', name: 'Alice' },
          channelData: { tenant: { id: 't' } },
          conversation: { id: 'conv-1', conversationType: 'personal' },
          replyToId: 'stale-card',
          value: { action: { data: { name: 'Alice' } } },
        },
      } as never);
      expect(JSON.stringify(response.body)).toContain('Account request approved');
      expect(Object.keys(s.state.accountRequests)).toEqual([accountRequestId]);
      expect(s.sent).toHaveLength(0);
    } finally { await s.connector.stop(); }
  });

  it('returns a disabled result and registers no review tool when account requests are inactive', async () => {
    const s = await accountSetup({ accountRequests: undefined });
    try {
      const response = await s.handlers.onAccountReview(s.entry, {
        send: vi.fn(), activity: reviewActivity(personalDelivery, approveData()),
      } as never);
      expect(response).toHaveProperty('body.value', 'Account requests are not enabled for this bot.');
      expect(s.connector.tools().map((tool) => tool.name)).not.toContain('teams__review_account_request');
      expect(s.callTool).not.toHaveBeenCalled();
    } finally { await s.connector.stop(); }
  });
});

it('exposes only the configured Teams tools after start', async () => {
  const { app, deps } = setup();
  const dir = await mkdtemp(join(tmpdir(), 'teams-tools-'));
  const connector = new TeamsConnector(
    { stateDir: dir, port: 0, tools: ['cards'] },
    deps,
    () => app,
  );
  await connector.start({} as never);
  try {
    expect(connector.tools().map((tool) => tool.name)).toEqual([
      'teams__send_card',
      'teams__update_card',
    ]);
  } finally {
    await connector.stop();
  }
});

it('exposes all Teams tools by default after start', async () => {
  const { app, deps } = setup();
  const dir = await mkdtemp(join(tmpdir(), 'teams-tools-default-'));
  const connector = new TeamsConnector({ stateDir: dir, port: 0 }, deps, () => app);
  await connector.start({} as never);
  try {
    expect(connector.tools().map((tool) => tool.name)).toEqual([
      'teams__send_card',
      'teams__update_card',
      'teams__post_reaction',
      'teams__list_conversations',
    ]);
  } finally {
    await connector.stop();
  }
});

it('exposes no tools before start', () => {
  const { app, deps } = setup();
  const connector = new TeamsConnector({ stateDir: '/tmp/x' }, deps, () => app);
  expect(connector.tools()).toEqual([]);
});
