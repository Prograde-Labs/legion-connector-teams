import { describe, expect, it, vi } from 'vitest';
import type { ToolContext, ToolResult } from '@legion-collective/core';
import type { BotPool, TeamsAppLike } from './bot-pool.js';
import type { CollectiveLike } from './directory.js';
import { resolveOptions } from './options.js';
import { emptyState, type StateStore, type TeamsState } from './state.js';
import {
  buildTeamsTools,
  sendCardTool,
  updateCardTool,
  postReactionTool,
  listConversationsTool,
} from './tools.js';
import { recordMessage } from './tool-state.js';

function setup(
  args: {
    participants?: Array<Record<string, unknown>>;
    conversations?: TeamsState['conversations'];
    options?: Record<string, unknown>;
  } = {},
) {
  const participants = args.participants ?? [
    { id: 'assistant', identities: [{ connector: 'teams-bot', externalId: 'app' }] },
    { id: 'alice', identities: [{ connector: 'teams', externalId: 'aad-1' }] },
    { id: 'team-eng', identities: [{ connector: 'teams-group', externalId: '19:g@thread.v2' }] },
  ];
  const sent: Array<{ conversationId: string; activity: unknown }> = [];
  const reactions = {
    add: vi.fn(async () => undefined),
    delete: vi.fn(async () => undefined),
  };
  const create = vi.fn(async () => ({ id: 'conv-new' }));
  const app: TeamsAppLike = {
    initialize: async () => undefined,
    start: async () => undefined,
    stop: async () => undefined,
    send: async (conversationId, activity) => {
      sent.push({ conversationId, activity });
      return { id: `act-${sent.length}` };
    },
    api: {
      conversations: {
        create,
        updateActivity: async () => undefined,
      },
      reactions,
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
    options: resolveOptions({ stateDir: '/tmp/x', tenantId: 'tenant-1', ...args.options }),
  };
  const context = { participant: { id: 'assistant' } } as unknown as ToolContext;
  return { deps, context, app, sent, reactions, create };
}

async function run(tool: ReturnType<typeof sendCardTool>, context: ToolContext, args: unknown) {
  return (await tool.execute(args, context)) as ToolResult;
}

describe('teams__send_card', () => {
  it('sends an Adaptive Card to a participant and records the activity id', async () => {
    const s = setup({
      conversations: {
        'app:alice': {
          conversationId: 'conv-1',
          conversationType: 'personal',
          updatedAt: '2026-01-01T00:00:00.000Z',
        },
      },
    });

    const result = await run(sendCardTool(s.deps), s.context, {
      participantId: 'alice',
      card: { type: 'AdaptiveCard', version: '1.4', body: [] },
    });

    expect(result.status).toBe('success');
    expect(s.sent[0]?.conversationId).toBe('conv-1');
    const activity = s.sent[0]?.activity as {
      attachments?: Array<{ contentType: string }>;
    };
    expect(activity.attachments?.[0]?.contentType).toBe('application/vnd.microsoft.card.adaptive');
    expect(s.deps.state.messages['app:act-1']).toMatchObject({
      direction: 'outbound',
      conversationId: 'conv-1',
    });
    expect(result.data).toMatchObject({ conversationId: 'conv-1', activityId: 'act-1' });
  });

  it('sends to a raw Teams conversation that belongs to the caller', async () => {
    const s = setup({
      conversations: {
        'app:alice': {
          conversationId: 'conv-1',
          conversationType: 'personal',
          updatedAt: '2026-01-01T00:00:00.000Z',
        },
      },
    });
    const result = await run(sendCardTool(s.deps), s.context, {
      conversationId: 'conv-1',
      card: { type: 'AdaptiveCard', version: '1.4', body: [] },
    });
    expect(result.status).toBe('success');
    expect(s.sent[0]?.conversationId).toBe('conv-1');
  });

  it('rejects a caller without a live bot', async () => {
    const s = setup({
      participants: [{ id: 'alice', identities: [{ connector: 'teams', externalId: 'aad-1' }] }],
    });
    const result = await run(sendCardTool(s.deps), s.context, {
      participantId: 'alice',
      card: { type: 'AdaptiveCard', version: '1.4', body: [] },
    });
    expect(result.status).toBe('error');
    expect(result.error).toContain('no Teams bot');
  });

  it('rejects an unknown recipient', async () => {
    const s = setup();
    const result = await run(sendCardTool(s.deps), s.context, {
      participantId: 'ghost',
      card: { type: 'AdaptiveCard', version: '1.4', body: [] },
    });
    expect(result.status).toBe('error');
    expect(result.error).toContain('not found');
  });

  it('rejects a card larger than maxCardBytes', async () => {
    const s = setup({ options: { maxCardBytes: 10 } });
    const result = await run(sendCardTool(s.deps), s.context, {
      participantId: 'alice',
      card: { type: 'AdaptiveCard', version: '1.4', body: [] },
    });
    expect(result.status).toBe('error');
    expect(result.error).toContain('max');
  });

  it('reports SDK send failures as tool errors', async () => {
    const s = setup({
      conversations: {
        'app:alice': {
          conversationId: 'conv-1',
          conversationType: 'personal',
          updatedAt: '2026-01-01T00:00:00.000Z',
        },
      },
    });
    s.app.send = vi.fn(async () => {
      throw new Error('boom');
    });
    const result = await run(sendCardTool(s.deps), s.context, {
      participantId: 'alice',
      card: { type: 'AdaptiveCard', version: '1.4', body: [] },
    });
    expect(result.status).toBe('error');
    expect(result.error).toContain('boom');
  });

  it('requires exactly one target', async () => {
    const s = setup();
    const result = await run(sendCardTool(s.deps), s.context, {
      card: { type: 'AdaptiveCard', version: '1.4', body: [] },
    });
    expect(result.status).toBe('error');
    expect(result.error).toContain('exactly one');
  });

  it('appends tool buttons to the card actions', async () => {
    const s = setup({
      conversations: {
        'app:alice': {
          conversationId: 'conv-1',
          conversationType: 'personal',
          updatedAt: '2026-01-01T00:00:00.000Z',
        },
      },
    });
    const result = await run(sendCardTool(s.deps), s.context, {
      participantId: 'alice',
      card: { type: 'AdaptiveCard', version: '1.4', body: [] },
      buttons: [
        { title: 'Add 👍', tool: 'teams__post_reaction', args: { reaction: 'like' } },
      ],
    });
    expect(result.status).toBe('success');
    const activity = s.sent[0]?.activity as {
      attachments?: Array<{ content: { actions?: unknown[] } }>;
    };
    expect(activity.attachments?.[0]?.content?.actions).toEqual([
      {
        type: 'Action.Execute',
        title: 'Add 👍',
        data: { action: 'tool', tool: 'teams__post_reaction', args: { reaction: 'like' } },
      },
    ]);
  });

  it('rejects more than six buttons', async () => {
    const s = setup({
      conversations: {
        'app:alice': {
          conversationId: 'conv-1',
          conversationType: 'personal',
          updatedAt: '2026-01-01T00:00:00.000Z',
        },
      },
    });
    const result = await run(sendCardTool(s.deps), s.context, {
      participantId: 'alice',
      card: { type: 'AdaptiveCard', version: '1.4', body: [] },
      buttons: Array.from({ length: 7 }, (_, index) => ({ title: `B${index}`, tool: 't' })),
    });
    expect(result.status).toBe('error');
    expect(result.error).toContain('at most 6');
  });

  it('rejects a button without a title or tool', async () => {
    const s = setup({
      conversations: {
        'app:alice': {
          conversationId: 'conv-1',
          conversationType: 'personal',
          updatedAt: '2026-01-01T00:00:00.000Z',
        },
      },
    });
    const noTitle = await run(sendCardTool(s.deps), s.context, {
      participantId: 'alice',
      card: { type: 'AdaptiveCard', version: '1.4', body: [] },
      buttons: [{ tool: 'teams__post_reaction' }],
    });
    expect(noTitle.status).toBe('error');
    expect(noTitle.error).toContain('title');
    const noTool = await run(sendCardTool(s.deps), s.context, {
      participantId: 'alice',
      card: { type: 'AdaptiveCard', version: '1.4', body: [] },
      buttons: [{ title: 'Go' }],
    });
    expect(noTool.status).toBe('error');
    expect(noTool.error).toContain('tool');
  });

  it('rejects non-object args and resultCard', async () => {
    const s = setup({
      conversations: {
        'app:alice': {
          conversationId: 'conv-1',
          conversationType: 'personal',
          updatedAt: '2026-01-01T00:00:00.000Z',
        },
      },
    });
    const badArgs = await run(sendCardTool(s.deps), s.context, {
      participantId: 'alice',
      card: { type: 'AdaptiveCard', version: '1.4', body: [] },
      buttons: [{ title: 'Go', tool: 't', args: [] }],
    });
    expect(badArgs.status).toBe('error');
    expect(badArgs.error).toContain('args');
    const badCard = await run(sendCardTool(s.deps), s.context, {
      participantId: 'alice',
      card: { type: 'AdaptiveCard', version: '1.4', body: [] },
      buttons: [{ title: 'Go', tool: 't', resultCard: 'nope' }],
    });
    expect(badCard.status).toBe('error');
    expect(badCard.error).toContain('resultCard');
  });

  it('rejects a card whose existing actions plus buttons exceed six', async () => {
    const s = setup({
      conversations: {
        'app:alice': {
          conversationId: 'conv-1',
          conversationType: 'personal',
          updatedAt: '2026-01-01T00:00:00.000Z',
        },
      },
    });
    const result = await run(sendCardTool(s.deps), s.context, {
      participantId: 'alice',
      card: {
        type: 'AdaptiveCard',
        version: '1.4',
        body: [],
        actions: Array.from({ length: 5 }, () => ({
          type: 'Action.Execute',
          title: 'x',
          data: {},
        })),
      },
      buttons: [
        { title: 'A', tool: 't' },
        { title: 'B', tool: 't' },
      ],
    });
    expect(result.status).toBe('error');
    expect(result.error).toContain('at most 6 actions');
  });

  it('enforces maxCardBytes after adding buttons', async () => {
    const s = setup({
      conversations: {
        'app:alice': {
          conversationId: 'conv-1',
          conversationType: 'personal',
          updatedAt: '2026-01-01T00:00:00.000Z',
        },
      },
      options: { maxCardBytes: 200 },
    });
    const result = await run(sendCardTool(s.deps), s.context, {
      participantId: 'alice',
      card: {
        type: 'AdaptiveCard',
        version: '1.4',
        body: [{ type: 'TextBlock', text: 'x'.repeat(100) }],
      },
      buttons: [{ title: 'Go', tool: 'teams__post_reaction', args: { note: 'y'.repeat(150) } }],
    });
    expect(result.status).toBe('error');
    expect(result.error).toContain('max 200');
  });

  it('posts a new top-level card to a channel participant', async () => {
    const s = setup({
      participants: [
        { id: 'assistant', identities: [{ connector: 'teams-bot', externalId: 'app' }] },
        { id: 'team-general', identities: [{ connector: 'teams-channel', externalId: '19:channel@thread.tacv2' }] },
      ],
    });
    const result = await run(sendCardTool(s.deps), s.context, {
      participantId: 'team-general',
      card: { type: 'AdaptiveCard', version: '1.4', body: [] },
    });
    expect(result.status).toBe('success');
    expect(s.sent).toHaveLength(1);
    expect(s.sent[0].conversationId).toBe('19:channel@thread.tacv2');
    expect(s.deps.state.conversations['app:team-general:19:channel@thread.tacv2']).toMatchObject({
      conversationType: 'channel',
      channelId: '19:channel@thread.tacv2',
    });
  });
});

describe('teams__update_card', () => {
  const card = { type: 'AdaptiveCard', version: '1.4', body: [] };
  const conversations: TeamsState['conversations'] = {
    'app:alice': {
      conversationId: 'conv-1',
      conversationType: 'personal',
      updatedAt: '2026-01-01T00:00:00.000Z',
    },
  };

  it('updates a card by a recorded activity id without a conversation', async () => {
    const s = setup({ conversations });
    recordMessage(
      s.deps.state,
      { appId: 'app', conversationId: 'conv-1', activityId: 'act-out', direction: 'outbound' },
      10,
    );

    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: 'act-out',
      card,
    });

    expect(result.status).toBe('success');
    expect(result.data).toMatchObject({ conversationId: 'conv-1', activityId: 'act-out' });
    expect(s.sent).toHaveLength(1);
    expect(s.sent[0]?.conversationId).toBe('conv-1');
    const activity = s.sent[0]?.activity as {
      id?: string;
      attachments?: Array<{ contentType: string; content: { type?: string } }>;
    };
    expect(activity.id).toBe('act-out');
    expect(activity.attachments?.[0]?.contentType).toBe(
      'application/vnd.microsoft.card.adaptive',
    );
    expect(activity.attachments?.[0]?.content?.type).toBe('AdaptiveCard');
  });

  it('updates a raw activity id with a conversation', async () => {
    const s = setup({ conversations });
    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: 'act-raw',
      conversationId: 'conv-1',
      card,
    });
    expect(result.status).toBe('success');
    expect(s.sent[0]?.conversationId).toBe('conv-1');
    expect((s.sent[0]?.activity as { id?: string }).id).toBe('act-raw');
  });

  it('updates a card by a recorded outbound Legion message id', async () => {
    const s = setup({ conversations });
    recordMessage(
      s.deps.state,
      {
        appId: 'app',
        conversationId: 'conv-1',
        activityId: 'act-out',
        direction: 'outbound',
        legionMessageId: 'msg-out',
      },
      10,
    );
    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: 'msg-out',
      card,
    });
    expect(result.status).toBe('success');
    expect(result.data).toMatchObject({ conversationId: 'conv-1', activityId: 'act-out' });
    expect((s.sent[0]?.activity as { id?: string }).id).toBe('act-out');
  });

  it('applies the fallback summary and AI label', async () => {
    const s = setup({ conversations });
    recordMessage(
      s.deps.state,
      { appId: 'app', conversationId: 'conv-1', activityId: 'act-out', direction: 'outbound' },
      10,
    );
    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: 'act-out',
      card,
      fallbackText: 'Working on it',
    });
    expect(result.status).toBe('success');
    const activity = s.sent[0]?.activity as {
      summary?: string;
      entities?: Array<{ additionalType?: string[] }>;
    };
    expect(activity.summary).toBe('Working on it');
    expect(
      activity.entities?.some((entity) => entity.additionalType?.includes('AIGeneratedContent')),
    ).toBe(true);
  });

  it('omits the AI label when aiLabel is false', async () => {
    const s = setup({ conversations });
    recordMessage(
      s.deps.state,
      { appId: 'app', conversationId: 'conv-1', activityId: 'act-out', direction: 'outbound' },
      10,
    );
    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: 'act-out',
      card,
      aiLabel: false,
    });
    expect(result.status).toBe('success');
    const activity = s.sent[0]?.activity as {
      entities?: Array<{ additionalType?: string[] }>;
    };
    expect(
      activity.entities?.some((entity) => entity.additionalType?.includes('AIGeneratedContent')),
    ).not.toBe(true);
  });

  it('lets aiLabel true override the connector default of false', async () => {
    const s = setup({ conversations, options: { aiLabel: false } });
    recordMessage(
      s.deps.state,
      { appId: 'app', conversationId: 'conv-1', activityId: 'act-out', direction: 'outbound' },
      10,
    );
    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: 'act-out',
      card,
      aiLabel: true,
    });
    expect(result.status).toBe('success');
    const activity = s.sent[0]?.activity as {
      entities?: Array<{ additionalType?: string[] }>;
    };
    expect(
      activity.entities?.some((entity) => entity.additionalType?.includes('AIGeneratedContent')),
    ).toBe(true);
  });

  it('uses the supplied card as the complete card and appends buttons', async () => {
    const s = setup({ conversations });
    recordMessage(
      s.deps.state,
      { appId: 'app', conversationId: 'conv-1', activityId: 'act-out', direction: 'outbound' },
      10,
    );
    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: 'act-out',
      card: {
        type: 'AdaptiveCard',
        version: '1.4',
        body: [{ type: 'TextBlock', text: 'Done' }],
      },
      buttons: [{ title: 'Refresh', tool: 'teams__list_conversations' }],
    });
    expect(result.status).toBe('success');
    const activity = s.sent[0]?.activity as {
      attachments?: Array<{ content: { actions?: unknown[] } }>;
    };
    expect(activity.attachments?.[0]?.content).toMatchObject({
      type: 'AdaptiveCard',
      version: '1.4',
      body: [{ type: 'TextBlock', text: 'Done' }],
    });
    expect(activity.attachments?.[0]?.content?.actions).toEqual([
      {
        type: 'Action.Execute',
        title: 'Refresh',
        data: { action: 'tool', tool: 'teams__list_conversations' },
      },
    ]);
  });

  it('keeps an existing action and appends one button under the cap', async () => {
    const s = setup({ conversations });
    recordMessage(
      s.deps.state,
      { appId: 'app', conversationId: 'conv-1', activityId: 'act-out', direction: 'outbound' },
      10,
    );
    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: 'act-out',
      card: {
        type: 'AdaptiveCard',
        version: '1.4',
        body: [],
        actions: [{ type: 'Action.OpenUrl', title: 'Docs', url: 'https://example.com' }],
      },
      buttons: [{ title: 'Refresh', tool: 'teams__list_conversations' }],
    });
    expect(result.status).toBe('success');
    const activity = s.sent[0]?.activity as {
      attachments?: Array<{ content: { actions?: unknown[] } }>;
    };
    expect(activity.attachments?.[0]?.content?.actions).toEqual([
      { type: 'Action.OpenUrl', title: 'Docs', url: 'https://example.com' },
      {
        type: 'Action.Execute',
        title: 'Refresh',
        data: { action: 'tool', tool: 'teams__list_conversations' },
      },
    ]);
  });

  it('does not write state after a successful update', async () => {
    const s = setup({ conversations });
    recordMessage(
      s.deps.state,
      { appId: 'app', conversationId: 'conv-1', activityId: 'act-out', direction: 'outbound' },
      10,
    );
    const before = JSON.stringify(s.deps.state.messages);
    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: 'act-out',
      card,
    });
    expect(result.status).toBe('success');
    expect(s.deps.store.save).not.toHaveBeenCalled();
    expect(JSON.stringify(s.deps.state.messages)).toBe(before);
  });

  it('rejects an unknown message id', async () => {
    const s = setup();
    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: 'nope',
      card,
    });
    expect(result.status).toBe('error');
    expect(result.error).toContain('not found');
  });

  it('rejects a blank message id', async () => {
    const s = setup({ conversations });
    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: '   ',
      card,
    });
    expect(result.status).toBe('error');
    expect(result.error).toContain('messageId is required');
  });

  it('rejects a message recorded for another bot', async () => {
    const s = setup();
    recordMessage(
      s.deps.state,
      {
        appId: 'other',
        conversationId: 'conv-1',
        activityId: 'act-other',
        direction: 'outbound',
        legionMessageId: 'msg-other',
      },
      10,
    );
    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: 'msg-other',
      card,
    });
    expect(result.status).toBe('error');
    expect(result.error).toContain('another bot');
  });

  it('rejects a recorded inbound Legion message id', async () => {
    const s = setup({ conversations });
    recordMessage(
      s.deps.state,
      {
        appId: 'app',
        conversationId: 'conv-1',
        activityId: 'act-in',
        direction: 'inbound',
        legionMessageId: 'msg-in',
      },
      10,
    );
    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: 'msg-in',
      card,
    });
    expect(result.status).toBe('error');
    expect(result.error).toContain('was not sent by');
  });

  it('rejects a non-object card', async () => {
    const s = setup({ conversations });
    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: 'act-out',
      card: [],
    });
    expect(result.status).toBe('error');
    expect(result.error).toContain('card must be an object');
  });

  it('rejects invalid buttons and more than six buttons', async () => {
    const s = setup({ conversations });
    recordMessage(
      s.deps.state,
      { appId: 'app', conversationId: 'conv-1', activityId: 'act-out', direction: 'outbound' },
      10,
    );
    const noTitle = await run(updateCardTool(s.deps), s.context, {
      messageId: 'act-out',
      card,
      buttons: [{ tool: 'teams__post_reaction' }],
    });
    expect(noTitle.status).toBe('error');
    expect(noTitle.error).toContain('title');

    const tooMany = await run(updateCardTool(s.deps), s.context, {
      messageId: 'act-out',
      card,
      buttons: Array.from({ length: 7 }, (_, index) => ({ title: `B${index}`, tool: 't' })),
    });
    expect(tooMany.status).toBe('error');
    expect(tooMany.error).toContain('at most 6');
  });

  it('rejects a card whose existing actions plus buttons exceed six', async () => {
    const s = setup({ conversations });
    recordMessage(
      s.deps.state,
      { appId: 'app', conversationId: 'conv-1', activityId: 'act-out', direction: 'outbound' },
      10,
    );
    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: 'act-out',
      card: {
        type: 'AdaptiveCard',
        version: '1.4',
        body: [],
        actions: Array.from({ length: 5 }, () => ({
          type: 'Action.Execute',
          title: 'x',
          data: {},
        })),
      },
      buttons: [
        { title: 'A', tool: 't' },
        { title: 'B', tool: 't' },
      ],
    });
    expect(result.status).toBe('error');
    expect(result.error).toContain('at most 6 actions');
  });

  it('enforces maxCardBytes', async () => {
    const s = setup({ conversations, options: { maxCardBytes: 10 } });
    recordMessage(
      s.deps.state,
      { appId: 'app', conversationId: 'conv-1', activityId: 'act-out', direction: 'outbound' },
      10,
    );
    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: 'act-out',
      card,
    });
    expect(result.status).toBe('error');
    expect(result.error).toContain('max 10');
  });

  it('reports SDK update failures and does not send a second message', async () => {
    const s = setup({ conversations });
    recordMessage(
      s.deps.state,
      { appId: 'app', conversationId: 'conv-1', activityId: 'act-out', direction: 'outbound' },
      10,
    );
    const send = vi.fn(async () => {
      throw new Error('update boom');
    });
    s.app.send = send;

    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: 'act-out',
      card,
    });

    expect(result.status).toBe('error');
    expect(result.error).toContain('update boom');
    expect(send).toHaveBeenCalledTimes(1);
  });

  it('updates a recorded channel thread card in place', async () => {
    const threadId = '19:channel@thread.tacv2;messageid=root';
    const s = setup({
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
    recordMessage(s.deps.state, {
      appId: 'app',
      conversationId: threadId,
      activityId: 'act-msg',
      direction: 'outbound',
      legionMessageId: 'msg-1',
    }, 10);
    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: 'msg-1',
      card: { type: 'AdaptiveCard', version: '1.4', body: [] },
    });
    expect(result.status).toBe('success');
    expect(s.sent).toHaveLength(1);
    expect(s.sent[0].conversationId).toBe(threadId);
    expect((s.sent[0].activity as { id?: string }).id).toBe('act-msg');
  });
});

describe('teams__post_reaction', () => {
  it('adds a reaction by Legion message id', async () => {
    const s = setup({
      conversations: {
        'app:alice': {
          conversationId: 'conv-1',
          conversationType: 'personal',
          updatedAt: '2026-01-01T00:00:00.000Z',
        },
      },
    });
    recordMessage(
      s.deps.state,
      {
        appId: 'app',
        conversationId: 'conv-1',
        activityId: 'act-msg',
        direction: 'inbound',
        legionMessageId: 'msg-1',
      },
      10,
    );

    const result = await run(postReactionTool(s.deps), s.context, {
      messageId: 'msg-1',
      reaction: 'like',
    });

    expect(result.status).toBe('success');
    expect(s.reactions.add).toHaveBeenCalledWith('conv-1', 'act-msg', 'like');
  });

  it('removes a reaction when remove is true', async () => {
    const s = setup({
      conversations: {
        'app:alice': {
          conversationId: 'conv-1',
          conversationType: 'personal',
          updatedAt: '2026-01-01T00:00:00.000Z',
        },
      },
    });
    recordMessage(
      s.deps.state,
      {
        appId: 'app',
        conversationId: 'conv-1',
        activityId: 'act-msg',
        direction: 'inbound',
        legionMessageId: 'msg-1',
      },
      10,
    );

    const result = await run(postReactionTool(s.deps), s.context, {
      messageId: 'msg-1',
      reaction: 'heart',
      remove: true,
    });

    expect(result.status).toBe('success');
    expect(s.reactions.delete).toHaveBeenCalledWith('conv-1', 'act-msg', 'heart');
  });

  it('accepts a raw activity id with a conversation', async () => {
    const s = setup({
      conversations: {
        'app:alice': {
          conversationId: 'conv-1',
          conversationType: 'personal',
          updatedAt: '2026-01-01T00:00:00.000Z',
        },
      },
    });

    const result = await run(postReactionTool(s.deps), s.context, {
      messageId: 'act-raw',
      reaction: 'launch',
      conversationId: 'conv-1',
    });

    expect(result.status).toBe('success');
    expect(s.reactions.add).toHaveBeenCalledWith('conv-1', 'act-raw', 'launch');
  });

  it('rejects an unknown message', async () => {
    const s = setup();
    const result = await run(postReactionTool(s.deps), s.context, {
      messageId: 'nope',
      reaction: 'like',
    });
    expect(result.status).toBe('error');
    expect(result.error).toContain('not found');
  });

  it('rejects a message recorded for another bot', async () => {
    const s = setup();
    recordMessage(
      s.deps.state,
      {
        appId: 'other',
        conversationId: 'conv-1',
        activityId: 'act-msg',
        direction: 'inbound',
        legionMessageId: 'msg-1',
      },
      10,
    );
    const result = await run(postReactionTool(s.deps), s.context, {
      messageId: 'msg-1',
      reaction: 'like',
    });
    expect(result.status).toBe('error');
    expect(result.error).toContain('another bot');
  });

  it('reports SDK reaction failures as tool errors', async () => {
    const s = setup({
      conversations: {
        'app:alice': {
          conversationId: 'conv-1',
          conversationType: 'personal',
          updatedAt: '2026-01-01T00:00:00.000Z',
        },
      },
    });
    recordMessage(
      s.deps.state,
      {
        appId: 'app',
        conversationId: 'conv-1',
        activityId: 'act-msg',
        direction: 'inbound',
        legionMessageId: 'msg-1',
      },
      10,
    );
    s.reactions.add.mockRejectedValue(new Error('reaction failed'));

    const result = await run(postReactionTool(s.deps), s.context, {
      messageId: 'msg-1',
      reaction: 'like',
    });
    expect(result.status).toBe('error');
    expect(result.error).toContain('reaction failed');
  });

  it('posts a reaction on a recorded channel thread message', async () => {
    const threadId = '19:channel@thread.tacv2;messageid=root';
    const s = setup({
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
    recordMessage(s.deps.state, {
      appId: 'app',
      conversationId: threadId,
      activityId: 'act-msg',
      direction: 'outbound',
      legionMessageId: 'msg-1',
    }, 10);
    const result = await run(postReactionTool(s.deps), s.context, {
      messageId: 'msg-1',
      reaction: 'like',
    });
    expect(result.status).toBe('success');
    expect(s.reactions.add).toHaveBeenCalledWith(threadId, 'act-msg', 'like');
  });
});

describe('teams__list_conversations', () => {
  const conversations: TeamsState['conversations'] = {
    'app:alice': {
      conversationId: 'conv-1',
      conversationType: 'personal',
      externalId: 'aad-1',
      displayName: 'Alice',
      updatedAt: '2026-01-02T00:00:00.000Z',
    },
    'app:team-eng': {
      conversationId: '19:g@thread.v2',
      conversationType: 'groupChat',
      externalId: '19:g@thread.v2',
      name: 'Engineering',
      updatedAt: '2026-01-01T00:00:00.000Z',
    },
    'other:alice': {
      conversationId: 'conv-3',
      conversationType: 'personal',
      updatedAt: '2026-01-03T00:00:00.000Z',
    },
    'app:team-general:19:channel@thread.tacv2;messageid=root': {
      conversationId: '19:channel@thread.tacv2;messageid=root',
      conversationType: 'channel',
      externalId: '19:channel@thread.tacv2',
      channelId: '19:channel@thread.tacv2',
      channelName: 'General',
      channelType: 'standard',
      teamId: 'team-1',
      teamName: 'Engineering',
      rootMessageId: 'root',
      updatedAt: '2026-01-03T00:00:00.000Z',
    },
  };

  it("lists only the caller bot's conversations, newest first", async () => {
    const s = setup({ conversations });
    const result = await run(listConversationsTool(s.deps), s.context, {});
    expect(result.status).toBe('success');
    const listed = (result.data as { conversations: Array<{ key: string }> }).conversations;
    expect(listed.map((entry) => entry.key)).toEqual([
      'app:team-general:19:channel@thread.tacv2;messageid=root',
      'app:alice',
      'app:team-eng',
    ]);
  });

  it('lists channel records with channel metadata', async () => {
    const s = setup({ conversations });
    const result = await run(listConversationsTool(s.deps), s.context, {
      conversationType: 'channel',
    });
    expect(result.status).toBe('success');
    const listed = (result.data as { conversations: Array<Record<string, unknown>> }).conversations;
    expect(listed).toHaveLength(1);
    expect(listed[0]).toMatchObject({
      conversationType: 'channel',
      externalId: '19:channel@thread.tacv2',
      channelId: '19:channel@thread.tacv2',
      channelName: 'General',
      channelType: 'standard',
      teamId: 'team-1',
      teamName: 'Engineering',
      rootMessageId: 'root',
    });
  });

  it('filters by conversation type', async () => {
    const s = setup({ conversations });
    const result = await run(listConversationsTool(s.deps), s.context, {
      conversationType: 'groupChat',
    });
    const listed = (result.data as { conversations: Array<{ key: string }> }).conversations;
    expect(listed.map((entry) => entry.key)).toEqual(['app:team-eng']);
  });

  it('caps the limit at 200 and applies a smaller limit', async () => {
    const s = setup({ conversations });
    const limited = await run(listConversationsTool(s.deps), s.context, { limit: 1 });
    expect((limited.data as { conversations: unknown[] }).conversations).toHaveLength(1);

    const capped = await run(listConversationsTool(s.deps), s.context, { limit: 500 });
    expect((capped.data as { conversations: unknown[] }).conversations).toHaveLength(3);
  });

  it('returns an empty list when the bot has no conversations', async () => {
    const s = setup();
    const result = await run(listConversationsTool(s.deps), s.context, {});
    expect(result.data).toEqual({ conversations: [] });
  });

  it('rejects an invalid conversation type', async () => {
    const s = setup();
    const result = await run(listConversationsTool(s.deps), s.context, {
      conversationType: 'meeting',
    });
    expect(result.status).toBe('error');
    expect(result.error).toContain('conversationType');
  });
});

describe('buildTeamsTools selection', () => {
  it('returns all four tools by default', () => {
    const s = setup();
    expect(buildTeamsTools(s.deps).map((tool) => tool.name)).toEqual([
      'teams__send_card',
      'teams__update_card',
      'teams__post_reaction',
      'teams__list_conversations',
    ]);
  });

  it('contributes both card tools when cards is enabled', () => {
    const s = setup({ options: { tools: ['cards'] } });
    expect(buildTeamsTools(s.deps).map((tool) => tool.name)).toEqual([
      'teams__send_card',
      'teams__update_card',
    ]);
  });

  it('returns only the enabled tools', () => {
    const s = setup({ options: { tools: ['reactions'] } });
    expect(buildTeamsTools(s.deps).map((tool) => tool.name)).toEqual(['teams__post_reaction']);
  });

  it('returns no tools when disabled', () => {
    const s = setup({ options: { tools: false } });
    expect(buildTeamsTools(s.deps)).toEqual([]);
  });
});

describe('card mentions', () => {
  const assistant = {
    id: 'assistant', name: 'Assistant', type: 'agent', tools: {},
    identities: [{ connector: 'teams-bot', externalId: 'app' }],
  };
  const bob = {
    id: 'bob', name: 'Bob', type: 'user', tools: {}, status: 'active',
    identities: [{ connector: 'teams', externalId: 'aad-bob' }],
  };
  const alice = {
    id: 'alice', name: 'Alice', type: 'user', tools: {}, status: 'active',
    identities: [{ connector: 'teams', externalId: 'aad-alice' }],
  };
  const teamEng = {
    id: 'team-eng', name: 'Engineering', type: 'user', tools: {}, status: 'active',
    identities: [{ connector: 'teams-group', externalId: '19:g@thread.v2' }],
  };
  const bobEntity = {
    type: 'mention',
    text: '<at>Bob</at>',
    mentioned: { id: 'aad-bob', name: 'Bob', role: 'user' },
  };
  const aliceEntity = {
    type: 'mention',
    text: '<at>Alice</at>',
    mentioned: { id: 'aad-alice', name: 'Alice', role: 'user' },
  };

  function sentCard(s: ReturnType<typeof setup>): Record<string, unknown> | undefined {
    const activity = s.sent[0]?.activity as {
      attachments?: Array<{ content?: Record<string, unknown> }>;
    };
    return activity.attachments?.[0]?.content;
  }

  it('expands TextBlock and FactSet mentions in a group-chat card and merges entities', async () => {
    const s = setup({ participants: [assistant, teamEng, bob, alice] });
    const input: Record<string, unknown> = {
      type: 'AdaptiveCard',
      version: '1.4',
      msteams: {
        width: 'full',
        entities: [{
          type: 'mention',
          text: '<at>Existing</at>',
          mentioned: { id: 'existing', name: 'Existing' },
        }],
      },
      body: [
        { type: 'TextBlock', text: 'Hi @bob' },
        { type: 'FactSet', facts: [{ title: 'Owner', value: '@alice' }] },
      ],
      actions: [{ type: 'Action.Execute', title: '@bob', data: { note: '@bob' } }],
    };
    const result = await run(sendCardTool(s.deps), s.context, {
      participantId: 'team-eng',
      card: input,
    });
    expect(result.status).toBe('success');
    const card = sentCard(s);
    expect(card?.body).toEqual([
      { type: 'TextBlock', text: 'Hi <at>Bob</at>' },
      { type: 'FactSet', facts: [{ title: 'Owner', value: '<at>Alice</at>' }] },
    ]);
    expect(card?.msteams).toEqual({
      width: 'full',
      entities: [
        {
          type: 'mention',
          text: '<at>Existing</at>',
          mentioned: { id: 'existing', name: 'Existing' },
        },
        bobEntity,
        aliceEntity,
      ],
    });
    expect(card?.actions).toEqual([
      { type: 'Action.Execute', title: '@bob', data: { note: '@bob' } },
    ]);
    expect((input.body as Array<{ text?: string }>)[0].text).toBe('Hi @bob');
  });

  it('resolves mentions for a raw group conversation target using its stored type', async () => {
    const conversationId = '19:g@thread.v2';
    const s = setup({
      participants: [assistant, bob],
      conversations: {
        [`app:team-eng:${conversationId}`]: {
          conversationId,
          conversationType: 'groupChat',
          updatedAt: '2026-01-01T00:00:00.000Z',
        },
      },
    });
    const result = await run(sendCardTool(s.deps), s.context, {
      conversationId,
      card: {
        type: 'AdaptiveCard',
        version: '1.4',
        body: [{ type: 'TextBlock', text: 'Hi @bob' }],
      },
    });
    expect(result.status).toBe('success');
    const card = sentCard(s);
    expect(card?.body).toEqual([{ type: 'TextBlock', text: 'Hi <at>Bob</at>' }]);
    expect(card?.msteams).toEqual({ entities: [bobEntity] });
  });

  it('expands mentions in an updated channel-thread card', async () => {
    const threadId = '19:channel@thread.tacv2;messageid=root';
    const s = setup({
      participants: [assistant, bob],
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
    recordMessage(s.deps.state, {
      appId: 'app',
      conversationId: threadId,
      activityId: 'act-msg',
      direction: 'outbound',
      legionMessageId: 'msg-1',
    }, 10);
    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: 'msg-1',
      card: {
        type: 'AdaptiveCard',
        version: '1.4',
        body: [{ type: 'TextBlock', text: 'Hi @bob' }],
      },
    });
    expect(result.status).toBe('success');
    const card = sentCard(s);
    expect(card?.body).toEqual([{ type: 'TextBlock', text: 'Hi <at>Bob</at>' }]);
    expect(card?.msteams).toEqual({ entities: [bobEntity] });
  });

  it('leaves mention tokens literal in personal cards', async () => {
    const s = setup({
      participants: [assistant, alice, bob],
      conversations: {
        'app:alice': {
          conversationId: 'conv-1',
          conversationType: 'personal',
          updatedAt: '2026-01-01T00:00:00.000Z',
        },
      },
    });
    const result = await run(sendCardTool(s.deps), s.context, {
      participantId: 'alice',
      card: {
        type: 'AdaptiveCard',
        version: '1.4',
        body: [{ type: 'TextBlock', text: 'Hi @bob' }],
      },
    });
    expect(result.status).toBe('success');
    const card = sentCard(s);
    expect(card?.body).toEqual([{ type: 'TextBlock', text: 'Hi @bob' }]);
    expect(card?.msteams).toBeUndefined();
  });

  it('enforces maxCardBytes after mention expansion', async () => {
    const s = setup({
      participants: [assistant, teamEng, bob],
      options: { maxCardBytes: 140 },
    });
    const result = await run(sendCardTool(s.deps), s.context, {
      participantId: 'team-eng',
      card: {
        type: 'AdaptiveCard',
        version: '1.4',
        body: [{ type: 'TextBlock', text: 'Hi @bob' }],
      },
    });
    expect(result.status).toBe('error');
    expect(result.error).toContain('max');
  });
});
