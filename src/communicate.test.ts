// src/communicate.test.ts
import { describe, expect, it, vi } from 'vitest';
import { runCommunicate, type TeamsStreamer } from './communicate.js';
import { resolveOptions } from './options.js';
import type { ConnectorContext, StreamChunk } from '@legion-collective/core';
import type { MessageActivityInput } from '@microsoft/teams.api';
import type { CollectiveLike } from './directory.js';

function fakeCtx(chunks: StreamChunk[]) {
  return {
    streamTool: vi.fn(async () => ({
      conversationId: 'conv-1',
      gen: (async function* () {
        for (const chunk of chunks) yield chunk;
      })(),
    })),
    callTool: vi.fn(),
  } as unknown as ConnectorContext;
}

function fakeStream() {
  const stream = {
    emitted: [] as string[],
    activities: [] as MessageActivityInput[],
    messages: [] as string[],
    updates: [] as string[],
    open: '',
    closes: 0,
    clears: 0,
    closeTimes: [] as number[],
    failCloseOnce: false,
    closeError: undefined as unknown,
    closeUndefinedOnce: false,
    hangCloseMs: 0,
    emit(activity: MessageActivityInput | string) {
      const text = typeof activity === 'string' ? activity : activity.text ?? '';
      stream.emitted.push(text);
      stream.open += text;
      if (typeof activity !== 'string') stream.activities.push(activity);
    },
    update(text: string) {
      stream.updates.push(text);
    },
    clearText() {
      stream.clears++;
      stream.open = '';
      stream.emitted.length = 0;
      stream.activities.length = 0;
    },
    async close() {
      stream.closes++;
      stream.closeTimes.push(Date.now());
      if (stream.hangCloseMs) await new Promise((resolve) => setTimeout(resolve, stream.hangCloseMs));
      if (stream.closeError !== undefined) {
        const error = stream.closeError;
        stream.closeError = undefined;
        throw error;
      }
      if (stream.closeUndefinedOnce) {
        stream.closeUndefinedOnce = false;
        return undefined;
      }
      if (stream.failCloseOnce) {
        stream.failCloseOnce = false;
        throw new Error('Bearer secret-token');
      }
      const text = stream.open;
      stream.open = '';
      if (text) stream.messages.push(text);
      return { id: `m${stream.closes}` };
    },
  };
  return stream;
}

/** Shape of an Axios error from the Teams SDK, for retry tests. */
function axiosError(status: number, headers: Record<string, string> = {}) {
  return Object.assign(new Error(`Request failed with status code ${status}`), {
    isAxiosError: true,
    response: { status, headers },
  });
}

const options = (overrides = {}) =>
  resolveOptions({ stateDir: '/tmp/x', segmentPacingMs: 0, ...overrides });
const aiLabel = { entities: [expect.objectContaining({ additionalType: ['AIGeneratedContent'] })] };

const mentionCollective = {
  list: () => [
    {
      id: 'assistant', name: 'Assistant', status: 'active',
      identities: [{ connector: 'teams-bot', externalId: 'app' }],
    },
    {
      id: 'bob', name: 'Bob', status: 'active',
      identities: [{ connector: 'teams', externalId: 'aad-bob' }],
    },
  ],
  get: () => undefined,
  findByIdentity: () => undefined,
} as unknown as CollectiveLike;
const groupMentions = { collective: mentionCollective, conversationType: 'groupChat' as const };
const bobMention = {
  type: 'mention',
  text: '<at>Bob</at>',
  mentioned: { id: 'aad-bob', name: 'Bob', role: 'user' },
};

describe('runCommunicate', () => {
  it('replaces native stream text on a snapshot', async () => {
    const stream = fakeStream();
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'text_delta', delta: 'draft' },
        { type: 'message_snapshot', content: 'final' },
        { type: 'text_delta', delta: '!' },
        { type: 'stream:done', result: { status: 'success' } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi', options: options(), stream,
      send: async () => undefined,
    });
    expect(stream.emitted).toEqual(['final', '!']);
    expect(stream.messages).toEqual(['final!']);
  });

  it('stops typing before the final streamed message', async () => {
    const order: string[] = [];
    const stream: TeamsStreamer = {
      emit() {},
      update() {},
      async close() { order.push('close'); return { id: 'm1' }; },
    };
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'text_delta', delta: 'Answer' },
        { type: 'stream:done', result: { status: 'success' } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi', options: options(), stream,
      send: async () => undefined,
      stopTyping: () => order.push('stopTyping'),
    });
    expect(order).toContain('stopTyping');
    expect(order).toContain('close');
    expect(order.indexOf('stopTyping')).toBeLessThan(order.indexOf('close'));
  });

  it('refreshes one card per tool with its own accumulated arguments', async () => {
    let nextId = 0;
    const send = vi.fn(async (activity: MessageActivityInput) => ({ id: activity.id ?? `card-${++nextId}` }));
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'tool_call_start', index: 0, id: 't1', name: 'search' },
        { type: 'tool_call_args_delta', index: 0, delta: '{"q":' },
        { type: 'tool_call_args_delta', index: 0, delta: '"hi"}' },
        { type: 'tool_call_start', index: 1, id: 't2', name: 'get' },
        { type: 'tool_call_args_delta', index: 1, delta: '{"id":2}' },
        { type: 'stream:done', result: { status: 'success' } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi', options: options({ toolDisplay: 'cards' }), send,
    });
    const cards = send.mock.calls.map(([activity]) => ({ id: activity.id, card: activity.attachments?.[0] }));
    const card = (title: string, args: string, id?: string) => ({ id, card: expect.objectContaining({
      contentType: 'application/vnd.microsoft.card.adaptive',
      content: expect.objectContaining({ body: [expect.objectContaining({ text: `🛠️ ${title}` }), expect.objectContaining({ text: args })] }),
    }) });
    expect(cards).toEqual([
      card('search', '(args pending)'), card('search', '{"q":"hi"}', 'card-1'),
      card('get', '(args pending)'), card('get', '{"id":2}', 'card-2'),
    ]);
  });

  it('uses the successful result response as labeled text when no deltas arrived', async () => {
    const send = vi.fn(async (_activity: MessageActivityInput) => undefined);
    const { conversationId } = await runCommunicate({
      ctx: fakeCtx([{ type: 'stream:done', result: { status: 'success', data: { response: 'Answer' } } }]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi', options: options(), stream: fakeStream(), send,
    });
    expect(send).toHaveBeenCalledOnce();
    expect(send).toHaveBeenCalledWith(expect.objectContaining({ text: 'Answer', ...aiLabel }));
    expect(conversationId).toBe('conv-1');
  });

  it('does not send an extra message when the final response matches the streamed answer', async () => {
    const stream = fakeStream();
    const send = vi.fn(async () => undefined);
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'text_delta', delta: 'Answer' },
        { type: 'stream:done', result: { status: 'success', data: { response: 'Answer' } } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi', options: options(), stream, send,
    });
    expect(stream.messages).toEqual(['Answer']);
    expect(send).not.toHaveBeenCalled();
  });

  it.each(['initial send', 'edit'])('closes the stream and returns the thread after a tool card %s fails', async (stage) => {
    const stream = fakeStream();
    const send = vi.fn(async (activity: MessageActivityInput) => {
      if (Boolean(activity.id) === (stage === 'edit')) throw new Error('Bearer secret-token');
      return { id: 'card-1' };
    });
    const log = vi.spyOn(console, 'error').mockImplementation(() => {});
    try {
      const { conversationId } = await runCommunicate({
        ctx: fakeCtx([
          { type: 'text_delta', delta: 'Checking.' },
          { type: 'tool_call_start', index: 0, id: 't1', name: 'search' },
          { type: 'tool_call_args_delta', index: 0, delta: 'query' },
          { type: 'stream:done', result: { status: 'success', data: { conversationId: 'thread-1' } } },
        ]),
        userId: 'alice', botOwnerId: 'assistant', text: 'hi', options: options({ toolDisplay: 'cards' }), stream, send,
      });
      expect(stream.closes).toBe(1);
      expect(conversationId).toBe('thread-1');
      expect(log).toHaveBeenCalled();
      expect(JSON.stringify(log.mock.calls)).not.toContain('secret-token');
    } finally { log.mockRestore(); }
  });

  it('limits accumulated tool card arguments to 500 characters', async () => {
    const send = vi.fn(async (_activity: MessageActivityInput) => ({ id: 'card-1' }));
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'tool_call_start', index: 0, id: 't1', name: 'search' },
        { type: 'tool_call_args_delta', index: 0, delta: 'a'.repeat(250) },
        { type: 'tool_call_args_delta', index: 0, delta: 'b'.repeat(251) },
        { type: 'stream:done', result: { status: 'success' } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi', options: options({ toolDisplay: 'cards' }), send,
    });
    expect(send.mock.lastCall?.[0].attachments?.[0].content).toMatchObject({
      body: [expect.anything(), { text: 'a'.repeat(250) + 'b'.repeat(250) }],
    });
  });

  it('sends a labeled partial response once before reporting a timeout error', async () => {
    const send = vi.fn(async (_activity: MessageActivityInput) => undefined);
    const { conversationId } = await runCommunicate({
      ctx: fakeCtx([{ type: 'stream:done', result: {
        status: 'error', error: 'timed out', data: { response: 'partial' },
      } }]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi', options: options(), send,
    });
    expect(send.mock.calls).toEqual([
      [expect.objectContaining({ text: 'partial', ...aiLabel })],
      [expect.objectContaining({ text: 'Error: timed out', ...aiLabel })],
    ]);
    expect(conversationId).toBeUndefined();
  });

  it('labels timeout and error text', async () => {
    const send = vi.fn(async (_activity: MessageActivityInput) => undefined);
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'call_timeout', timeoutMs: 500 },
        { type: 'stream:done', result: { status: 'error', error: 'failed' } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi', options: options(), send,
    });
    expect(send.mock.calls).toEqual([
      [expect.objectContaining({ text: 'Timed out after 500 ms.', ...aiLabel })],
      [expect.objectContaining({ text: 'Error: failed', ...aiLabel })],
    ]);
  });
  it('streams text deltas and closes the stream', async () => {
    const stream = fakeStream();
    const send = vi.fn(async () => undefined);
    const result = await runCommunicate({
      ctx: fakeCtx([
        { type: 'iteration_start', iteration: 1 },
        { type: 'text_delta', delta: 'Hello ' },
        { type: 'text_delta', delta: 'world' },
        { type: 'stream:done', result: { status: 'success', data: { conversationId: 'thread-1' } } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi', options: options(), stream, send,
    });
    expect(result.conversationId).toBe('thread-1');
    expect(stream.emitted).toEqual(['Hello ', 'world']);
    expect(stream.updates).toContain('Thinking…');
    expect(stream.closes).toBe(1);
  });

  it('buffers and sends once for minimal detail', async () => {
    const stream = fakeStream();
    const send = vi.fn(async () => undefined);
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'text_delta', delta: 'Hello ' },
        { type: 'text_delta', delta: 'world' },
        { type: 'stream:done', result: { status: 'success', data: {} } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi',
      options: options({ maxDetail: 'minimal' }), stream, send,
    });
    expect(stream.emitted).toEqual([]);
    expect(send).toHaveBeenCalledTimes(1);
    expect(send).toHaveBeenCalledWith(expect.objectContaining({ text: 'Hello world', ...aiLabel }));
  });

  it.each([
    ['the final response', 'Final answer', 'Final answer'],
    ['the last segment', undefined, 'Answer'],
  ] as const)('sends only the final response for minimal detail using %s', async (_label, response, expected) => {
    const stream = fakeStream();
    const send = vi.fn(async () => undefined);
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'iteration_start', iteration: 1 },
        { type: 'text_delta', delta: 'Let me check.' },
        { type: 'tool_call_start', index: 0, id: 't1', name: 'search' },
        { type: 'iteration_start', iteration: 2 },
        { type: 'text_delta', delta: 'Answer' },
        { type: 'stream:done', result: { status: 'success', data: response ? { response } : {} } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi',
      options: options({ maxDetail: 'minimal' }), stream, send,
    });
    expect(send).toHaveBeenCalledOnce();
    expect(send).toHaveBeenCalledWith(expect.objectContaining({ text: expected, ...aiLabel }));
    expect(stream.messages).toEqual([]);
    expect(stream.updates).toEqual([]);
  });

  it('sends buffered text for minimal detail without a streamer', async () => {
    const send = vi.fn(async () => undefined);
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'text_delta', delta: 'Answer' },
        { type: 'stream:done', result: { status: 'success', data: {} } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi',
      options: options({ maxDetail: 'minimal' }), send,
    });
    expect(send).toHaveBeenCalledOnce();
    expect(send).toHaveBeenCalledWith(expect.objectContaining({ text: 'Answer', ...aiLabel }));
  });

  it('renders approval cards for pending_approval', async () => {
    const send = vi.fn(async () => undefined);
    const stream = fakeStream();
    await runCommunicate({
      ctx: fakeCtx([
        {
          type: 'stream:done',
          result: {
            status: 'pending_approval',
            data: {
              approvalRequests: [
                { approvalId: 'ap-1', requesterId: 'assistant', tool: 'communicate', args: {} },
              ],
            },
          },
        },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi',
      options: options(), stream, send,
    });
    expect(send).toHaveBeenCalledTimes(1);
    expect(stream.updates).toContain('Awaiting approval…');
  });

  it('shows tool status before text', async () => {
    const stream = fakeStream();
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'tool_call_start', index: 0, id: 't1', name: 'search' },
        { type: 'stream:done', result: { status: 'success', data: {} } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi',
      options: options({ toolDisplay: 'status' }), stream, send: async () => undefined,
    });
    expect(stream.updates).toContain('Calling search…');
  });

  it.each(['status', 'cards'] as const)('hides tool calls at minimal detail with %s display', async (toolDisplay) => {
    const stream = fakeStream();
    const send = vi.fn(async () => undefined);
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'tool_call_start', index: 0, id: 't1', name: 'search' },
        { type: 'stream:done', result: { status: 'success', data: {} } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi',
      options: options({ maxDetail: 'minimal', toolDisplay }), stream, send,
    });
    expect(stream.updates).toEqual([]);
    expect(send).not.toHaveBeenCalled();
  });

  it('sends only one error for a stream error followed by an error result', async () => {
    const send = vi.fn(async () => undefined);
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'stream:error', error: 'failed' },
        { type: 'stream:done', result: { status: 'error', error: 'failed' } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi',
      options: options(), stream: fakeStream(), send,
    });
    expect(send).toHaveBeenCalledTimes(1);
  });

  it('reports an empty stream error immediately with a fallback', async () => {
    const send = vi.fn(async (_activity: MessageActivityInput) => undefined);
    const ctx = fakeCtx([]);
    vi.mocked(ctx.streamTool).mockResolvedValue({
      conversationId: 'conv-1',
      gen: (async function* (): AsyncGenerator<StreamChunk> {
        yield { type: 'stream:error', error: '' };
        expect(send).toHaveBeenCalledTimes(1);
        expect(send.mock.calls[0][0].text).toContain('unknown error');
      })(),
    });
    const { result } = await runCommunicate({
      ctx, userId: 'alice', botOwnerId: 'assistant', text: 'hi',
      options: options(), stream: fakeStream(), send,
    });
    expect(send).toHaveBeenCalledTimes(1);
    expect(result.status).toBe('error');
  });

  it('sends buffered text when no streamer is supplied', async () => {
    const send = vi.fn(async (_activity: MessageActivityInput) => undefined);
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'text_delta', delta: 'Hello ' },
        { type: 'text_delta', delta: 'world' },
        { type: 'stream:done', result: { status: 'success' } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi', options: options(), send,
    });
    expect(send).toHaveBeenCalledTimes(1);
    expect(send.mock.calls[0][0].text).toBe('Hello world');
    expect(send.mock.calls[0][0]).toMatchObject(aiLabel);
  });

  it('closes immediately on stream done and only once after generator end', async () => {
    const stream = fakeStream();
    const ctx = fakeCtx([]);
    vi.mocked(ctx.streamTool).mockResolvedValue({
      conversationId: 'conv-1',
      gen: (async function* (): AsyncGenerator<StreamChunk> {
        yield { type: 'text_delta', delta: 'Answer' };
        yield { type: 'stream:done', result: { status: 'success' } };
        expect(stream.closes).toBe(1);
      })(),
    });
    await runCommunicate({
      ctx, userId: 'alice', botOwnerId: 'assistant', text: 'hi',
      options: options(), stream, send: async () => undefined,
    });
    expect(stream.closes).toBe(1);
  });

  it('starts a new message for each iteration', async () => {
    const stream = fakeStream();
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'iteration_start', iteration: 1 },
        { type: 'text_delta', delta: 'First' },
        { type: 'iteration_start', iteration: 2 },
        { type: 'text_delta', delta: 'Second' },
        { type: 'stream:done', result: { status: 'success' } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi', options: options(), stream,
      send: async () => undefined,
    });
    expect(stream.messages).toEqual(['First', 'Second']);
    expect(stream.closes).toBe(2);
  });

  it('falls back to labeled text when closing a segment fails', async () => {
    const stream = fakeStream();
    stream.failCloseOnce = true;
    const send = vi.fn(async (_activity: MessageActivityInput) => undefined);
    const log = vi.spyOn(console, 'error').mockImplementation(() => {});
    try {
      const { outboundActivityId } = await runCommunicate({
        ctx: fakeCtx([
          { type: 'text_delta', delta: 'First' },
          { type: 'tool_call_start', index: 0, id: 't1', name: 'search' },
          { type: 'text_delta', delta: 'Second' },
          { type: 'stream:done', result: { status: 'success' } },
        ]),
        userId: 'alice', botOwnerId: 'assistant', text: 'hi',
        options: options({ toolDisplay: 'off' }), stream, send,
      });
      expect(send).toHaveBeenCalledTimes(2);
      expect(send.mock.calls.map(([activity]) => activity.text)).toEqual(['First', 'Second']);
      expect(stream.messages).toEqual([]);
      expect(outboundActivityId).toBeUndefined();
      expect(log).toHaveBeenCalledWith(expect.stringContaining('[teams] stream close failed'));
      expect(JSON.stringify(log.mock.calls)).not.toContain('secret-token');
    } finally {
      log.mockRestore();
    }
  });

  it('keeps the last successful activity id when a later segment fails to close', async () => {
    const stream = fakeStream();
    const send = vi.fn(async () => undefined);
    const log = vi.spyOn(console, 'error').mockImplementation(() => {});
    const ctx = fakeCtx([]);
    vi.mocked(ctx.streamTool).mockResolvedValue({
      conversationId: 'conv-1',
      gen: (async function* (): AsyncGenerator<StreamChunk> {
        yield { type: 'text_delta', delta: 'First' };
        yield { type: 'iteration_start', iteration: 2 };
        stream.failCloseOnce = true;
        yield { type: 'text_delta', delta: 'Second' };
        yield { type: 'iteration_start', iteration: 3 };
        yield { type: 'stream:done', result: { status: 'success' } };
      })(),
    });
    try {
      const { outboundActivityId } = await runCommunicate({
        ctx, userId: 'alice', botOwnerId: 'assistant', text: 'hi',
        options: options(), stream, send,
      });
      expect(stream.messages).toEqual(['First']);
      expect(send).toHaveBeenCalledOnce();
      expect(send).toHaveBeenCalledWith(expect.objectContaining({ text: 'Second', ...aiLabel }));
      expect(outboundActivityId).toBe('m1');
    } finally {
      log.mockRestore();
    }
  });

  it('closes the narration before sending a tool card', async () => {
    const order: string[] = [];
    const stream = fakeStream();
    const close = stream.close.bind(stream);
    stream.close = async () => {
      order.push('close');
      return close();
    };
    const send = vi.fn(async () => {
      order.push('send');
      return { id: 'card-1' };
    });
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'text_delta', delta: 'Checking.' },
        { type: 'tool_call_start', index: 0, id: 't1', name: 'search' },
        { type: 'iteration_start', iteration: 2 },
        { type: 'text_delta', delta: 'Answer' },
        { type: 'stream:done', result: { status: 'success' } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi',
      options: options({ toolDisplay: 'cards' }), stream, send,
    });
    expect(stream.messages).toEqual(['Checking.', 'Answer']);
    expect(order).toEqual(['close', 'send', 'close']);
  });

  it('does not close or send for an empty iteration', async () => {
    const stream = fakeStream();
    const send = vi.fn(async () => undefined);
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'iteration_start', iteration: 1 },
        { type: 'iteration_start', iteration: 2 },
        { type: 'stream:done', result: { status: 'success' } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi', options: options(), stream, send,
    });
    expect(stream.messages).toEqual([]);
    expect(stream.closes).toBe(0);
    expect(send).not.toHaveBeenCalled();
  });

  it('clears a whitespace-only segment instead of sending it', async () => {
    const stream = fakeStream();
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'iteration_start', iteration: 1 },
        { type: 'text_delta', delta: '   ' },
        { type: 'iteration_start', iteration: 2 },
        { type: 'text_delta', delta: 'Answer' },
        { type: 'stream:done', result: { status: 'success' } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi', options: options(), stream,
      send: async () => undefined,
    });
    expect(stream.clears).toBe(1);
    expect(stream.messages).toEqual(['Answer']);
  });

  it('closes text before showing the next tool status', async () => {
    const order: string[] = [];
    const stream = fakeStream();
    const close = stream.close.bind(stream);
    stream.close = async () => {
      order.push('close');
      return close();
    };
    const update = stream.update.bind(stream);
    stream.update = (text) => {
      if (text.startsWith('Calling')) order.push('calling');
      update(text);
    };
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'text_delta', delta: 'Checking.' },
        { type: 'tool_call_start', index: 0, id: 't1', name: 'search' },
        { type: 'stream:done', result: { status: 'success' } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi',
      options: options({ toolDisplay: 'status' }), stream, send: async () => undefined,
    });
    expect(stream.messages).toEqual(['Checking.']);
    expect(order).toEqual(['close', 'calling']);
  });

  it('finalizes text before awaiting approval and sending approval cards', async () => {
    const order: string[] = [];
    const stream = fakeStream();
    const close = stream.close.bind(stream);
    stream.close = async () => {
      order.push('close');
      return close();
    };
    const update = stream.update.bind(stream);
    stream.update = (text) => {
      order.push(`update:${text}`);
      update(text);
    };
    const send = vi.fn(async () => {
      order.push('send');
      return undefined;
    });
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'text_delta', delta: 'Working' },
        {
          type: 'stream:done',
          result: {
            status: 'pending_approval',
            data: {
              approvalRequests: [
                { approvalId: 'ap-1', requesterId: 'assistant', tool: 'communicate', args: {} },
              ],
            },
          },
        },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi', options: options(), stream, send,
    });
    expect(stream.messages).toEqual(['Working']);
    expect(order).toEqual(['close', 'update:Awaiting approval…', 'send']);
  });

  it('closes streamed text before a timeout notice', async () => {
    const stream = fakeStream();
    const send = vi.fn(async () => undefined);
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'text_delta', delta: 'Partial' },
        { type: 'call_timeout', timeoutMs: 500 },
        { type: 'stream:done', result: { status: 'success' } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi', options: options(), stream, send,
    });
    expect(stream.messages).toEqual(['Partial']);
    expect(send).toHaveBeenCalledWith(expect.objectContaining({
      text: 'Timed out after 500 ms.', ...aiLabel,
    }));
  });

  it('closes streamed text before reporting a stream error', async () => {
    const stream = fakeStream();
    const send = vi.fn(async () => undefined);
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'text_delta', delta: 'Partial' },
        { type: 'stream:error', error: 'failed' },
        { type: 'stream:done', result: { status: 'error', error: 'failed' } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi', options: options(), stream, send,
    });
    expect(stream.messages).toEqual(['Partial']);
    expect(send).toHaveBeenCalledOnce();
    expect(send).toHaveBeenCalledWith(expect.objectContaining({ text: 'Error: failed', ...aiLabel }));
  });
});

describe('runCommunicate activity ids', () => {
  it('returns the stored Legion message id and the last streamed activity id', async () => {
    const stream = fakeStream();
    const ctx = fakeCtx([
      { type: 'iteration_start', iteration: 1 },
      { type: 'text_delta', delta: 'First' },
      { type: 'iteration_start', iteration: 2 },
      { type: 'text_delta', delta: 'Second' },
      {
        type: 'stream:done',
        result: {
          status: 'success',
          data: { conversationId: 'thread-1', storedMessageId: 'msg-1' },
        },
      },
    ]);
    const result = await runCommunicate({
      ctx,
      userId: 'alice',
      botOwnerId: 'assistant',
      text: 'hi',
      options: options(),
      stream,
      send: async () => undefined,
    });
    expect(result.storedMessageId).toBe('msg-1');
    expect(result.outboundActivityId).toBe('m2');
  });
});

describe('runCommunicate stream resilience', () => {
  it('falls back to labeled text when close resolves without an activity', async () => {
    const stream = fakeStream();
    stream.closeUndefinedOnce = true;
    const send = vi.fn(async () => ({ id: 'plain-1' }));
    const log = vi.spyOn(console, 'error').mockImplementation(() => {});
    try {
      const { outboundActivityId } = await runCommunicate({
        ctx: fakeCtx([
          { type: 'text_delta', delta: 'Answer' },
          { type: 'stream:done', result: { status: 'success' } },
        ]),
        userId: 'alice', botOwnerId: 'assistant', text: 'hi', options: options(), stream, send,
      });
      expect(stream.closes).toBe(1);
      expect(stream.clears).toBeGreaterThanOrEqual(1);
      expect(send).toHaveBeenCalledWith(expect.objectContaining({ text: 'Answer', ...aiLabel }));
      expect(outboundActivityId).toBe('plain-1');
      expect(log).toHaveBeenCalledWith(expect.stringContaining('[teams] stream close failed'));
    } finally {
      log.mockRestore();
    }
  });

  it('retries a throttled close and honors Retry-After', async () => {
    const stream = fakeStream();
    stream.closeError = axiosError(429, { 'retry-after': '0' });
    const send = vi.fn(async () => undefined);
    const log = vi.spyOn(console, 'error').mockImplementation(() => {});
    try {
      const { outboundActivityId } = await runCommunicate({
        ctx: fakeCtx([
          { type: 'text_delta', delta: 'Answer' },
          { type: 'stream:done', result: { status: 'success' } },
        ]),
        userId: 'alice', botOwnerId: 'assistant', text: 'hi',
        options: options({ streamRetryWindowMs: 1000 }), stream, send,
      });
      expect(stream.closes).toBe(2);
      expect(stream.messages).toEqual(['Answer']);
      expect(send).not.toHaveBeenCalled();
      expect(outboundActivityId).toBe('m2');
      expect(log).not.toHaveBeenCalled();
    } finally {
      log.mockRestore();
    }
  });

  it('falls back when a close hangs past the close timeout', async () => {
    const stream = fakeStream();
    stream.hangCloseMs = 200;
    const send = vi.fn(async () => ({ id: 'plain-1' }));
    const log = vi.spyOn(console, 'error').mockImplementation(() => {});
    try {
      const { outboundActivityId } = await runCommunicate({
        ctx: fakeCtx([
          { type: 'text_delta', delta: 'Answer' },
          { type: 'stream:done', result: { status: 'success' } },
        ]),
        userId: 'alice', botOwnerId: 'assistant', text: 'hi',
        options: options({ streamCloseTimeoutMs: 20 }), stream, send,
      });
      expect(send).toHaveBeenCalledWith(expect.objectContaining({ text: 'Answer', ...aiLabel }));
      expect(outboundActivityId).toBe('plain-1');
      expect(stream.clears).toBeGreaterThanOrEqual(1);
      expect(log).toHaveBeenCalledWith(expect.stringContaining('exceeded 20 ms'));
    } finally {
      log.mockRestore();
    }
  });

  it('retries a throttled plain-text fallback instead of aborting the turn', async () => {
    const stream = fakeStream();
    stream.closeUndefinedOnce = true;
    let first = true;
    const send = vi.fn(async () => {
      if (first) {
        first = false;
        throw axiosError(429, { 'retry-after': '0' });
      }
      return { id: 'plain-1' };
    });
    const log = vi.spyOn(console, 'error').mockImplementation(() => {});
    try {
      const { outboundActivityId } = await runCommunicate({
        ctx: fakeCtx([
          { type: 'text_delta', delta: 'Answer' },
          { type: 'stream:done', result: { status: 'success' } },
        ]),
        userId: 'alice', botOwnerId: 'assistant', text: 'hi',
        options: options({ streamRetryWindowMs: 1000 }), stream, send,
      });
      expect(send).toHaveBeenCalledTimes(2);
      expect(send).toHaveBeenLastCalledWith(expect.objectContaining({ text: 'Answer', ...aiLabel }));
      expect(outboundActivityId).toBe('plain-1');
    } finally {
      log.mockRestore();
    }
  });

  it('logs the bot, conversation, inbound activity and Legion message id without secrets', async () => {
    const stream = fakeStream();
    stream.closeError = Object.assign(new Error('Bearer secret-token client-secret-1'), {
      isAxiosError: true,
      response: { status: 403, headers: {} },
    });
    const log = vi.spyOn(console, 'error').mockImplementation(() => {});
    try {
      await runCommunicate({
        ctx: fakeCtx([
          { type: 'text_delta', delta: 'Answer' },
          { type: 'stream:done', result: { status: 'success', data: { storedMessageId: 'msg-1' } } },
        ]),
        userId: 'alice', botOwnerId: 'assistant', text: 'hi',
        conversationId: 'legion-conv-1',
        logContext: {
          botAppId: 'bot-1',
          teamsConversationId: 'teams-conv-1',
          inboundActivityId: 'activity-1',
          clientSecret: 'client-secret-1',
        },
        options: options(), stream, send: async () => undefined,
      });
      const calls = log.mock.calls.map(([line]) => String(line));
      expect(stream.closes).toBe(1);
      expect(calls.some((line) =>
        line.includes('bot=bot-1') &&
        line.includes('conversation=teams-conv-1') &&
        line.includes('legionConversation=legion-conv-1') &&
        line.includes('inbound=activity-1'))).toBe(true);
      expect(calls.some((line) => line.includes('legionMessageId=msg-1'))).toBe(true);
      expect(calls.join('\n')).not.toContain('secret-token');
      expect(calls.join('\n')).not.toContain('client-secret-1');
    } finally {
      log.mockRestore();
    }
  });

  it('paces consecutive segment closes', async () => {
    const stream = fakeStream();
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'iteration_start', iteration: 1 },
        { type: 'text_delta', delta: 'First' },
        { type: 'iteration_start', iteration: 2 },
        { type: 'text_delta', delta: 'Second' },
        { type: 'stream:done', result: { status: 'success' } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi',
      options: options({ segmentPacingMs: 60 }), stream, send: async () => undefined,
    });
    expect(stream.closes).toBe(2);
    expect(stream.closeTimes[1] - stream.closeTimes[0]).toBeGreaterThanOrEqual(50);
  });

  it('degrades to plain sends after a timed-out close so a stale close cannot take the next segment', async () => {
    const stream = fakeStream();
    stream.hangCloseMs = 80;
    const send = vi.fn(async (activity: MessageActivityInput) => ({ id: `plain-${activity.text}` }));
    const log = vi.spyOn(console, 'error').mockImplementation(() => {});
    try {
      const { outboundActivityId } = await runCommunicate({
        ctx: fakeCtx([
          { type: 'text_delta', delta: 'First' },
          { type: 'iteration_start', iteration: 2 },
          { type: 'text_delta', delta: 'Second' },
          { type: 'stream:done', result: { status: 'success' } },
        ]),
        userId: 'alice', botOwnerId: 'assistant', text: 'hi',
        options: options({ streamCloseTimeoutMs: 20 }), stream, send,
      });
      // Let the stale close settle.
      await new Promise((resolve) => setTimeout(resolve, 100));
      expect(stream.closes).toBe(1);
      expect(stream.emitted).toEqual([]);
      expect(stream.messages).toEqual([]);
      expect(send).toHaveBeenCalledTimes(2);
      expect(send.mock.calls.map(([activity]) => activity.text)).toEqual(['First', 'Second']);
      expect(outboundActivityId).toBe('plain-Second');
    } finally {
      log.mockRestore();
    }
  });

  it('prefers x-ms-retry-after-ms over Retry-After', async () => {
    const stream = fakeStream();
    stream.closeError = axiosError(429, {
      'x-ms-retry-after-ms': '0',
      'retry-after': '30',
    });
    const started = Date.now();
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'text_delta', delta: 'Answer' },
        { type: 'stream:done', result: { status: 'success' } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi',
      options: options({ streamRetryWindowMs: 60000 }), stream, send: async () => undefined,
    });
    expect(stream.closes).toBe(2);
    expect(Date.now() - started).toBeLessThan(1000);
  });

  it('retries transport errors without a response', async () => {
    const stream = fakeStream();
    stream.closeError = Object.assign(new Error('socket hang up'), { code: 'ECONNRESET' });
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'text_delta', delta: 'Answer' },
        { type: 'stream:done', result: { status: 'success' } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi',
      options: options({ streamRetryWindowMs: 1000 }), stream, send: async () => undefined,
    });
    expect(stream.closes).toBe(2);
    expect(stream.messages).toEqual(['Answer']);
  });

  it('keeps the turn going when the fallback send also fails', async () => {
    const stream = fakeStream();
    stream.closeUndefinedOnce = true;
    const send = vi.fn(async () => {
      throw new Error('down');
    });
    const log = vi.spyOn(console, 'error').mockImplementation(() => {});
    try {
      const { result, outboundActivityId } = await runCommunicate({
        ctx: fakeCtx([
          { type: 'text_delta', delta: 'Answer' },
          { type: 'stream:done', result: { status: 'success' } },
        ]),
        userId: 'alice', botOwnerId: 'assistant', text: 'hi',
        options: options(), stream, send,
      });
      expect(result.status).toBe('success');
      expect(outboundActivityId).toBeUndefined();
      expect(log.mock.calls.map(([line]) => String(line)))
        .toContain('[teams] delivery failures=2 legionMessageId=-');
    } finally {
      log.mockRestore();
    }
  });

  it('retries a throttled final send without a streamer', async () => {
    let first = true;
    const send = vi.fn(async () => {
      if (first) {
        first = false;
        throw axiosError(429, { 'retry-after': '0' });
      }
      return { id: 'm1' };
    });
    const { outboundActivityId } = await runCommunicate({
      ctx: fakeCtx([
        { type: 'text_delta', delta: 'Answer' },
        { type: 'stream:done', result: { status: 'success' } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi',
      options: options({ streamRetryWindowMs: 1000 }), send,
    });
    expect(send).toHaveBeenCalledTimes(2);
    expect(outboundActivityId).toBe('m1');
  });

  it('retries a throttled tool card send', async () => {
    let cardAttempts = 0;
    const send = vi.fn(async (activity: MessageActivityInput) => {
      if (activity.attachments?.length && cardAttempts === 0) {
        cardAttempts += 1;
        throw axiosError(429, { 'retry-after': '0' });
      }
      return { id: activity.id ?? 'card-1' };
    });
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'tool_call_start', index: 0, id: 't1', name: 'search' },
        { type: 'tool_call_args_delta', index: 0, delta: '{"q":"hi"}' },
        { type: 'stream:done', result: { status: 'success' } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi',
      options: options({ toolDisplay: 'cards', streamRetryWindowMs: 1000 }),
      stream: fakeStream(), send,
    });
    expect(send).toHaveBeenCalledTimes(3);
    expect(send.mock.lastCall?.[0]).toMatchObject({ id: 'card-1' });
  });
});

describe('runCommunicate reply hint', () => {
  const hint = 'Reply with @Assistant to continue this thread.';

  it('appends the hint to the final text without a streamer', async () => {
    const send = vi.fn(async (_activity: unknown) => ({ id: 'act-1' }));
    const ctx = {
      streamTool: vi.fn(async () => ({
        conversationId: 'conv-1',
        gen: (async function* () {
          yield { type: 'text_delta', delta: 'Hi' };
          yield { type: 'stream:done', result: { status: 'success', data: { conversationId: 'thread-1' } } };
        })(),
      })),
    };
    await runCommunicate({
      ctx: ctx as never,
      userId: 'alice',
      botOwnerId: 'assistant',
      text: 'hello',
      options: resolveOptions({ stateDir: '/tmp/x', segmentPacingMs: 0 }),
      send,
      finalTextSuffix: hint,
    });
    expect(send).toHaveBeenLastCalledWith(expect.objectContaining({
      text: `Hi\n\n${hint}`,
    }));
  });

  it('appends the hint to a separate final response after streaming', async () => {
    const send = vi.fn(async (_activity: unknown) => ({ id: 'act-1' }));
    const emit = vi.fn();
    const ctx = {
      streamTool: vi.fn(async () => ({
        conversationId: 'conv-1',
        gen: (async function* () {
          yield { type: 'text_delta', delta: 'partial' };
          yield {
            type: 'stream:done',
            result: { status: 'success', data: { conversationId: 'thread-1', response: 'Final answer' } },
          };
        })(),
      })),
    };
    await runCommunicate({
      ctx: ctx as never,
      userId: 'alice',
      botOwnerId: 'assistant',
      text: 'hello',
      options: resolveOptions({ stateDir: '/tmp/x', segmentPacingMs: 0 }),
      stream: {
        emit,
        update() {},
        async close() { return { id: 'act-stream' }; },
      },
      send,
      finalTextSuffix: hint,
    });
    expect(send).toHaveBeenLastCalledWith(expect.objectContaining({
      text: `Final answer\n\n${hint}`,
    }));
  });

  it('appends the hint to the final streamed segment', async () => {
    const send = vi.fn(async (_activity: unknown) => ({ id: 'act-1' }));
    const emit = vi.fn();
    const ctx = {
      streamTool: vi.fn(async () => ({
        conversationId: 'conv-1',
        gen: (async function* () {
          yield { type: 'text_delta', delta: 'Hi' };
          yield { type: 'stream:done', result: { status: 'success', data: { conversationId: 'thread-1' } } };
        })(),
      })),
    };
    await runCommunicate({
      ctx: ctx as never,
      userId: 'alice',
      botOwnerId: 'assistant',
      text: 'hello',
      options: resolveOptions({ stateDir: '/tmp/x', segmentPacingMs: 0 }),
      stream: {
        emit,
        update() {},
        async close() { return { id: 'act-stream' }; },
      },
      send,
      finalTextSuffix: hint,
    });
    expect(emit).toHaveBeenCalledWith(`\n\n${hint}`);
  });

  it('does not append the hint when it is disabled', async () => {
    const send = vi.fn(async (_activity: unknown) => ({ id: 'act-1' }));
    const ctx = {
      streamTool: vi.fn(async () => ({
        conversationId: 'conv-1',
        gen: (async function* () {
          yield { type: 'text_delta', delta: 'Hi' };
          yield { type: 'stream:done', result: { status: 'success', data: { conversationId: 'thread-1' } } };
        })(),
      })),
    };
    await runCommunicate({
      ctx: ctx as never,
      userId: 'alice',
      botOwnerId: 'assistant',
      text: 'hello',
      options: resolveOptions({ stateDir: '/tmp/x', segmentPacingMs: 0 }),
      send,
      finalTextSuffix: undefined,
    });
    expect(send).toHaveBeenLastCalledWith(expect.objectContaining({ text: 'Hi' }));
  });
});

describe('runCommunicate reply hint edge cases', () => {
  const hint = 'Reply with @Assistant to continue this thread.';

  it('appends the hint to the streamed segment when the final response echoes it', async () => {
    const send = vi.fn(async (_activity: unknown) => ({ id: 'act-1' }));
    const stream = fakeStream();
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'text_delta', delta: 'Answer' },
        { type: 'stream:done', result: { status: 'success', data: { conversationId: 'thread-1', response: 'Answer' } } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hello',
      options: options(), stream, send,
      finalTextSuffix: hint,
    });
    expect(stream.emitted).toContain(`\n\n${hint}`);
    expect(stream.messages).toEqual([`Answer\n\n${hint}`]);
    expect(send).not.toHaveBeenCalled();
  });

  it('does not append the hint to a status error turn with a streamer', async () => {
    const send = vi.fn(async (_activity: unknown) => ({ id: 'act-1' }));
    const stream = fakeStream();
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'text_delta', delta: 'Partial' },
        { type: 'stream:done', result: { status: 'error', error: 'boom', data: { conversationId: 'thread-1' } } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hello',
      options: options(), stream, send,
      finalTextSuffix: hint,
    });
    expect(stream.emitted).not.toContain(`\n\n${hint}`);
    expect(send).toHaveBeenCalledTimes(1);
    expect(send).toHaveBeenCalledWith(expect.objectContaining({ text: 'Error: boom' }));
    const texts = send.mock.calls.map((call) => (call[0] as { text?: string }).text ?? '');
    expect(texts.every((text) => !text.includes(hint))).toBe(true);
  });

  it('does not append the hint to a no-streamer status error response', async () => {
    const send = vi.fn(async (_activity: unknown) => ({ id: 'act-1' }));
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'text_delta', delta: 'Partial' },
        { type: 'stream:done', result: { status: 'error', error: 'boom', data: { response: 'Partial answer' } } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hello',
      options: options(), send,
      finalTextSuffix: hint,
    });
    expect(send).toHaveBeenCalledWith(expect.objectContaining({ text: 'Partial' }));
    expect(send).toHaveBeenCalledWith(expect.objectContaining({ text: 'Error: boom' }));
    const texts = send.mock.calls.map((call) => (call[0] as { text?: string }).text ?? '');
    expect(texts.every((text) => !text.includes(hint))).toBe(true);
  });

  it('does not send the hint when the turn delivered no text', async () => {
    const send = vi.fn(async (_activity: unknown) => ({ id: 'act-1' }));
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'stream:done', result: { status: 'success', data: { conversationId: 'thread-1' } } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hello',
      options: options(), send,
      finalTextSuffix: hint,
    });
    expect(send).not.toHaveBeenCalled();
  });

  it('updates the delivered text in place when the streamed text was already delivered', async () => {
    const send = vi.fn(async (_activity: unknown) => ({ id: 'act-1' }));
    const stream = fakeStream();
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'text_delta', delta: 'Answer' },
        { type: 'iteration_start', iteration: 1 },
        { type: 'stream:done', result: { status: 'success', data: { conversationId: 'thread-1', response: 'Answer' } } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hello',
      options: options(), stream, send,
      finalTextSuffix: hint,
    });
    // The segment was flushed at the iteration boundary, so the hint must
    // update that activity rather than arrive as a second message.
    expect(send).toHaveBeenCalledTimes(1);
    expect(send).toHaveBeenCalledWith(expect.objectContaining({
      id: 'm1',
      text: `Answer\n\n${hint}`,
    }));
    expect(stream.messages).toEqual(['Answer']);
  });
});

describe('runCommunicate mentions', () => {
  it('resolves mentions in a plain final response and keeps the AI label', async () => {
    const send = vi.fn(async (_activity: MessageActivityInput) => undefined);
    await runCommunicate({
      ctx: fakeCtx([{
        type: 'stream:done',
        result: { status: 'success', data: { response: 'Hi @bob' } },
      }]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi', options: options(), send,
      mentions: groupMentions,
    });
    expect(send).toHaveBeenCalledWith(expect.objectContaining({
      text: 'Hi <at>Bob</at>',
      entities: [
        expect.objectContaining({ additionalType: ['AIGeneratedContent'] }),
        bobMention,
      ],
    }));
  });

  it('streams a mention-bearing segment as monotonic prepared text with entities', async () => {
    const stream = fakeStream();
    const send = vi.fn(async (_activity: MessageActivityInput) => undefined);
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'text_delta', delta: 'Hi @bob' },
        { type: 'stream:done', result: { status: 'success' } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi',
      options: options(), stream, send, mentions: groupMentions,
    });
    expect(stream.clears).toBe(0);
    expect(stream.emitted.join('')).toBe('Hi <at>Bob</at>');
    expect(stream.emitted.join('')).not.toContain('@bob');
    expect(stream.activities).toHaveLength(1);
    expect(stream.activities[0]).toMatchObject({
      text: '',
      entities: [bobMention],
    });
    expect(stream.messages).toEqual(['Hi <at>Bob</at>']);
    expect(send).not.toHaveBeenCalled();
  });

  it('holds split mention tokens until they resolve instead of streaming raw @ text', async () => {
    const stream = fakeStream();
    const send = vi.fn(async (_activity: MessageActivityInput) => undefined);
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'text_delta', delta: 'Hi @bo' },
        { type: 'text_delta', delta: 'b!' },
        { type: 'stream:done', result: { status: 'success' } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi',
      options: options(), stream, send, mentions: groupMentions,
    });
    expect(stream.emitted).toEqual(['Hi ', '<at>Bob</at>!', '']);
    expect(stream.messages).toEqual(['Hi <at>Bob</at>!']);
    expect(stream.activities.at(-1)?.entities).toEqual([bobMention]);
  });

  it('does not stream a raw @ prefix while a mention at the start of a turn resolves', async () => {
    const stream = fakeStream();
    const send = vi.fn(async (_activity: MessageActivityInput) => undefined);
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'text_delta', delta: '@' },
        { type: 'text_delta', delta: 'bob hello' },
        { type: 'stream:done', result: { status: 'success' } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi',
      options: options(), stream, send, mentions: groupMentions,
    });
    expect(stream.emitted).toEqual(['<at>Bob</at> hello', '']);
    expect(stream.messages).toEqual(['<at>Bob</at> hello']);
    expect(stream.activities.at(-1)?.entities).toEqual([bobMention]);
  });

  it('uses prepared mention entities on the plain fallback after a failed stream close', async () => {
    const stream = fakeStream();
    stream.failCloseOnce = true;
    const send = vi.fn(async (_activity: MessageActivityInput) => ({ id: 'fallback-1' }));
    const log = vi.spyOn(console, 'error').mockImplementation(() => undefined);
    try {
      await runCommunicate({
        ctx: fakeCtx([
          { type: 'text_delta', delta: 'Hi @bob' },
          { type: 'stream:done', result: { status: 'success' } },
        ]),
        userId: 'alice', botOwnerId: 'assistant', text: 'hi',
        options: options(), stream, send, mentions: groupMentions,
      });
      expect(send).toHaveBeenCalledWith(expect.objectContaining({
        text: 'Hi <at>Bob</at>',
        entities: [
          expect.objectContaining({ additionalType: ['AIGeneratedContent'] }),
          bobMention,
        ],
      }));
    } finally { log.mockRestore(); }
  });

  it('does not resolve mentions in error replies', async () => {
    const send = vi.fn(async (_activity: MessageActivityInput) => undefined);
    await runCommunicate({
      ctx: fakeCtx([{ type: 'stream:error', error: '@bob failed' }]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi', options: options(), send,
      mentions: groupMentions,
    });
    const activity = send.mock.calls.at(-1)?.[0] as {
      text?: string;
      entities?: Array<{ type?: string }>;
    };
    expect(activity.text).toBe('Error: @bob failed');
    expect(activity.entities?.some((entity) => entity.type === 'mention')).toBe(false);
  });

  it('does not resolve mentions in rejected replies', async () => {
    const send = vi.fn(async (_activity: MessageActivityInput) => undefined);
    await runCommunicate({
      ctx: fakeCtx([{
        type: 'stream:done',
        result: { status: 'rejected', message: 'Rejected @bob' },
      }]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi', options: options(), send,
      mentions: groupMentions,
    });
    const activity = send.mock.calls.at(-1)?.[0] as {
      text?: string;
      entities?: Array<{ type?: string }>;
    };
    expect(activity.text).toBe('Rejected @bob');
    expect(activity.entities?.some((entity) => entity.type === 'mention')).toBe(false);
  });

  it('does not resolve the channel hint and preserves mention entities', async () => {
    const stream = fakeStream();
    const send = vi.fn(async (_activity: MessageActivityInput) => undefined);
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'text_delta', delta: 'Hi @bob' },
        { type: 'stream:done', result: { status: 'success', data: { response: 'Hi @bob' } } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi', options: options(),
      stream, send, finalTextSuffix: 'Ping @bob to continue.',
      mentions: { collective: mentionCollective, conversationType: 'channel' },
    });
    expect(stream.messages).toEqual(['Hi <at>Bob</at>\n\nPing @bob to continue.']);
    expect(stream.activities.at(-1)?.entities).toEqual([bobMention]);
    expect(send).not.toHaveBeenCalled();
  });

  it('keeps mention entities when updating a delivered answer with the channel hint', async () => {
    const send = vi.fn(async (_activity: MessageActivityInput) => ({ id: 'act-1' }));
    const stream = fakeStream();
    const hint = 'Ping @bob to continue.';
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'text_delta', delta: 'Hi @bob' },
        { type: 'iteration_start', iteration: 1 },
        { type: 'stream:done', result: { status: 'success', data: { response: 'Hi @bob' } } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi', options: options(),
      stream, send, finalTextSuffix: hint,
      mentions: { collective: mentionCollective, conversationType: 'channel' },
    });
    expect(send).toHaveBeenCalledTimes(1);
    expect(send).toHaveBeenCalledWith(expect.objectContaining({
      id: 'm1',
      text: `Hi <at>Bob</at>\n\n${hint}`,
      entities: [
        expect.objectContaining({ additionalType: ['AIGeneratedContent'] }),
        bobMention,
      ],
    }));
  });

  it('keeps mention tokens literal in personal chats', async () => {
    const send = vi.fn(async (_activity: MessageActivityInput) => undefined);
    await runCommunicate({
      ctx: fakeCtx([{
        type: 'stream:done',
        result: { status: 'success', data: { response: 'Hi @bob' } },
      }]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi', options: options(), send,
      mentions: { collective: mentionCollective, conversationType: 'personal' },
    });
    const activity = send.mock.calls[0][0] as MessageActivityInput;
    expect(activity.text).toBe('Hi @bob');
    expect(activity.entities?.some((entity) => entity.type === 'mention')).toBe(false);
  });
});
