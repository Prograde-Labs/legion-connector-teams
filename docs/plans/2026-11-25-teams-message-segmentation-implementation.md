# Teams Message Segmentation Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Stream each assistant text block as its own Teams message, with tool cards and status updates interleaved in the same reply chain.

**Architecture:** `runCommunicate` keeps the text for the open segment in `current` and closes it with `stream.close()` at `iteration_start` and `tool_call_start`. Closing resets the Teams SDK stream cycle, so the next `emit`/`update` starts a new message that replies to the original inbound activity. Completed text is tracked in `segments`; minimal detail selects only the final segment (or `final.data.response`) and sends it as one labeled message.

**Tech Stack:** TypeScript ESM/NodeNext, Node 22, `@microsoft/teams.apps` 2.2.1, `@microsoft/teams.api` 2.2.1, Vitest.

**Spec:** `docs/specs/2026-11-25-teams-message-segmentation-design.md`

## Global Constraints

- Node **22.x**. Teams SDK packages stay pinned to **2.2.1**.
- **No Legion core changes.** Core already emits `iteration_start` and `tool_call_start` boundaries.
- Every assistant text block becomes its own Teams message, in order, in the same Teams reply chain.
- Tool cards and `toolDisplay: "status"` updates appear between text blocks, never inside the previous block.
- `maxDetail: "minimal"` sends only the final response, matching Telegram v2.
- Empty and whitespace-only segments never create Teams messages.
- `outboundActivityId` remains the id of the last successfully closed text segment.
- Existing approvals, commands, card tool buttons, outbound delivery, and state schema **v3** must remain unchanged.
- Out of scope: core protocol changes, other connectors, approval-resume narration, AI-labeling streamed messages, card activity-id tracking, team channels.
- Connector test command: `npm test` (Vitest). Single file: `npx vitest run src/communicate.test.ts`.
- Typecheck: `npm run typecheck`. Build: `npm run build`.
- Work in `threads/2026-11-25-teams-message-segmentation/legion-connector-teams` on branch `feat/teams-message-segmentation`.
- Every task ends with its tests passing and a commit.

## File Structure

**Modified**

- `src/communicate.ts` — segmentation state, `flushSegment()`, boundary flushing, minimal final-response selection, close-failure fallback.
- `src/communicate.test.ts` — fake streamer that models close-then-emit cycles; segmentation, ordering, minimal, and failure tests.
- `README.md` — streaming paragraph describing per-block messages and minimal behavior.

No new runtime modules or dependencies.

## Setup

- [ ] **Step 1: Provide the Legion core package path**

The thread worktree resolves `file:../legion/packages/core` relative to its own directory. Link the canonical checkout if it is missing:

```bash
test -e ../legion || ln -s /home/chris/workspace/repos/legion ../legion
```

- [ ] **Step 2: Install dependencies**

```bash
npm ci
```

Expected: `node_modules` is created and `node_modules/@legion-collective/core` resolves through the link.

- [ ] **Step 3: Confirm the baseline**

```bash
npx vitest run src/communicate.test.ts
```

Expected: all existing `runCommunicate` tests pass before changes.

---

### Task 1: Segment text at iteration and tool boundaries

**Files:**
- Modify: `src/communicate.ts`
- Test: `src/communicate.test.ts`

**Interfaces:**
- Consumes: `TeamsStreamer` (`emit`, `update`, `clearText?`, `close`) and `CommunicateDeps`.
- Produces: no new public exports. Internally, `runCommunicate` gains `current`, `segments`, and `flushSegment()`. `outboundActivityId` is updated by each successful `close()`.

- [ ] **Step 1: Replace the fake streamer in the test file**

Replace the existing `fakeStream()` (currently lines 20–29) with a fake that models the SDK cycle: `emit` appends to the open message, `close` commits the open message and resets it, and `clearText` discards the open message.

```ts
function fakeStream() {
  const stream = {
    emitted: [] as string[],
    messages: [] as string[],
    updates: [] as string[],
    open: '',
    closes: 0,
    clears: 0,
    failCloseOnce: false,
    emit(activity: MessageActivityInput | string) {
      const text = String(activity);
      stream.emitted.push(text);
      stream.open += text;
    },
    update(text: string) {
      stream.updates.push(text);
    },
    clearText() {
      stream.clears++;
      stream.open = '';
      stream.emitted.length = 0;
    },
    async close() {
      stream.closes++;
      const text = stream.open;
      stream.open = '';
      if (stream.failCloseOnce) {
        stream.failCloseOnce = false;
        throw new Error('Bearer secret-token');
      }
      if (text) stream.messages.push(text);
      return { id: `m${stream.closes}` };
    },
  };
  return stream;
}
```

- [ ] **Step 2: Update the existing tests for the new fake and segmentation**

Make these exact edits:

1. `replaces native stream text on a snapshot` — remove the custom `clearText` override and assert both the emit log and the closed message:

```ts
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
```

2. `stops typing before the final streamed message` — add a text delta before `stream:done` so there is a segment to close:

```ts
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
```

3. `closes the stream and returns the thread after a tool card %s fails` — add a text delta before the tool call, and rename `stream.closed` to `stream.closes`:

```ts
ctx: fakeCtx([
  { type: 'text_delta', delta: 'Checking.' },
  { type: 'tool_call_start', index: 0, id: 't1', name: 'search' },
  { type: 'tool_call_args_delta', index: 0, delta: 'query' },
  { type: 'stream:done', result: { status: 'success', data: { conversationId: 'thread-1' } } },
]),
```

```ts
expect(stream.closes).toBe(1);
```

4. `streams text deltas and closes the stream` — rename `stream.closed` to `stream.closes`.

5. `closes immediately on stream done and only once after generator end` — add a text delta before `stream:done`, and rename `stream.closed` to `stream.closes` in both places:

```ts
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
```

- [ ] **Step 3: Add the segmentation and ordering tests**

Add these tests inside `describe('runCommunicate', ...)`:

```ts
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
      { type: 'stream:done', result: { status: 'success' } },
    ]),
    userId: 'alice', botOwnerId: 'assistant', text: 'hi',
    options: options({ toolDisplay: 'cards' }), stream, send,
  });
  expect(stream.messages).toEqual(['Checking.']);
  expect(order[0]).toBe('close');
  expect(order[1]).toBe('send');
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
```

- [ ] **Step 4: Update the activity-id test**

Replace the existing `returns the stored Legion message id and the streamed activity id` test with a two-segment version:

```ts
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
```

- [ ] **Step 5: Run the tests to verify they fail**

```bash
npx vitest run src/communicate.test.ts
```

Expected: the new segmentation tests fail because `current`/`segments`/`flushSegment` do not exist yet; `stream.messages` stays empty and only one close occurs.

- [ ] **Step 6: Implement segmentation in `src/communicate.ts`**

Replace the body of `src/communicate.ts` with:

```ts
// src/communicate.ts
import type { ConnectorContext, StreamChunk, ToolResult } from '@legion-collective/core';
import { MessageActivityInput } from '@microsoft/teams.api';
import type { ResolvedOptions } from './options.js';
import { approvalCard, sendText, toolCard, type ApprovalRequest } from './render.js';

const MAX_TOOL_CARD_ARGS = 500;

export interface TeamsStreamer {
  emit(activity: MessageActivityInput | string): void;
  update(text: string): void;
  clearText?(): void;
  close(): Promise<{ id?: string } | undefined>;
}

export interface CommunicateDeps {
  ctx: ConnectorContext;
  userId: string;
  botOwnerId: string;
  text: string;
  conversationId?: string;
  options: ResolvedOptions;
  stream?: TeamsStreamer;
  send: (activity: MessageActivityInput) => Promise<unknown>;
  /** Stop the caller's periodic typing indicator before the final message. */
  stopTyping?: () => void;
}

const hasText = (text: string | undefined): text is string =>
  typeof text === 'string' && text.trim().length > 0;

export async function runCommunicate(deps: CommunicateDeps): Promise<{
  result: ToolResult;
  conversationId: string | undefined;
  storedMessageId?: string;
  outboundActivityId?: string;
}> {
  let outboundActivityId: string | undefined;
  let current = '';
  const segments: string[] = [];

  const { gen, conversationId } = await deps.ctx.streamTool(deps.userId, 'communicate', {
    to: deps.botOwnerId,
    message: deps.text,
    detail: deps.options.maxDetail,
    conversationId: deps.conversationId,
  });

  let final: ToolResult | undefined;
  let sawError = false;
  let errorText = '';
  let errorSent = false;
  const reply = (text: string) => sendText(deps.send, deps.options.aiLabel, text);
  const tools = new Map<number, { name: string; args: string; displayedArgs?: string; activityId?: string }>();

  const flushSegment = async (): Promise<void> => {
    // Minimal detail and the no-streamer fallback keep the full text for the final send.
    if (!deps.stream || deps.options.maxDetail === 'minimal') return;
    const text = current;
    current = '';
    if (!hasText(text)) {
      if (text) deps.stream.clearText?.();
      return;
    }
    segments.push(text);
    const sent = await deps.stream.close();
    outboundActivityId = sent?.id ?? outboundActivityId;
  };

  async function sendCard(card: MessageActivityInput): Promise<{ id?: string } | undefined> {
    try {
      return await deps.send(card) as { id?: string } | undefined;
    } catch {
      // SDK errors may include credentials or the card payload. Do not log them.
      console.error(card.id ? 'Teams card update failed' : 'Teams card send failed');
      return undefined;
    }
  }

  async function refreshToolCards(): Promise<void> {
    for (const tool of tools.values()) {
      if (tool.displayedArgs === tool.args) continue;
      const card = new MessageActivityInput().addCard('adaptive', toolCard(tool.name, tool.args));
      // Sending with a known ID updates the existing Teams activity.
      if (tool.activityId) card.id = tool.activityId;
      const sent = await sendCard(card);
      tool.activityId = sent?.id ?? tool.activityId;
      tool.displayedArgs = tool.args;
    }
  }

  for await (const chunk of gen as AsyncGenerator<StreamChunk>) {
    switch (chunk.type) {
      case 'iteration_start':
        await flushSegment();
        await refreshToolCards();
        tools.clear();
        if (deps.options.maxDetail !== 'minimal') deps.stream?.update('Thinking…');
        break;
      case 'text_delta':
        current += chunk.delta;
        if (deps.options.maxDetail !== 'minimal') deps.stream?.emit(chunk.delta);
        break;
      case 'message_snapshot':
        current = chunk.content;
        if (deps.options.maxDetail !== 'minimal' && deps.stream) {
          deps.stream.clearText?.();
          if (current) deps.stream.emit(current);
        }
        break;
      case 'tool_call_start':
        await flushSegment();
        if (deps.options.maxDetail === 'minimal') break;
        if (deps.options.toolDisplay === 'status') {
          deps.stream?.update(`Calling ${chunk.name}…`);
        } else if (deps.options.toolDisplay === 'cards') {
          await refreshToolCards();
          const sent = await sendCard(
            new MessageActivityInput().addCard('adaptive', toolCard(chunk.name, '(args pending)')),
          );
          tools.set(chunk.index, { name: chunk.name, args: '', activityId: sent?.id });
        }
        break;
      case 'tool_call_args_delta': {
        const tool = tools.get(chunk.index);
        if (tool) tool.args += chunk.delta.slice(0, MAX_TOOL_CARD_ARGS - tool.args.length);
        break;
      }
      case 'call_timeout':
        deps.stopTyping?.();
        await flushSegment();
        await reply(`Timed out after ${chunk.timeoutMs} ms.`);
        break;
      case 'stream:done':
        final = chunk.result;
        deps.stopTyping?.();
        await flushSegment();
        await refreshToolCards();
        if (deps.options.maxDetail !== 'minimal' && final.status === 'pending_approval') {
          deps.stream?.update('Awaiting approval…');
        }
        break;
      case 'stream:error':
        sawError = true;
        errorText = chunk.error || 'unknown error';
        if (!errorSent) {
          errorSent = true;
          deps.stopTyping?.();
          await flushSegment();
          await reply(`Error: ${errorText}`);
        }
        break;
      default:
        break;
    }
  }
  await refreshToolCards();

  if (sawError) {
    final ??= { status: 'error', error: errorText };
  }

  deps.stopTyping?.();
  await flushSegment();

  const data = final?.data as {
    conversationId?: unknown;
    response?: unknown;
    approvalRequests?: ApprovalRequest[];
    storedMessageId?: unknown;
  } | undefined;
  const storedMessageId =
    typeof data?.storedMessageId === 'string' ? data.storedMessageId : undefined;
  const finalResponse = typeof data?.response === 'string' ? data.response : undefined;

  if (deps.options.maxDetail === 'minimal' || !deps.stream) {
    const text = hasText(current) ? current : finalResponse;
    if (hasText(text)) await reply(text);
  } else if (hasText(finalResponse) && finalResponse !== segments[segments.length - 1]) {
    await reply(finalResponse);
  }

  if (final?.status === 'pending_approval') {
    for (const approval of data?.approvalRequests ?? []) {
      await sendCard(new MessageActivityInput().addCard('adaptive', approvalCard(approval)));
    }
  } else if (final?.status === 'error' && !errorSent) {
    await reply(`Error: ${final.error ?? 'unknown error'}`);
  } else if (final?.status === 'rejected') {
    await reply(final.message ?? 'Rejected.');
  }

  return {
    result: final ?? { status: 'success' },
    conversationId: typeof data?.conversationId === 'string'
      ? data.conversationId
      : final?.status === 'error' ? undefined : conversationId,
    ...(storedMessageId === undefined ? {} : { storedMessageId }),
    ...(outboundActivityId === undefined ? {} : { outboundActivityId }),
  };
}
```

The same `deps.stream` instance is reused after `close()`. `HttpStream` documents that `emit`/`update` after `close()` starts a new streamed message with `replyToId: this.ref.activityId`, so all segments stay in the same reply chain. No new stream object or connector-interface change is needed.

- [ ] **Step 7: Run the tests to verify they pass**

```bash
npx vitest run src/communicate.test.ts
```

Expected: all tests pass. If a test fails, fix the implementation rather than the assertions.

- [ ] **Step 8: Typecheck**

```bash
npm run typecheck
```

Expected: no TypeScript errors.

- [ ] **Step 9: Commit**

```bash
git add src/communicate.ts src/communicate.test.ts
git commit -m "feat(teams): segment agent text into separate messages"
```

---

### Task 2: Send only the final response in minimal mode

**Files:**
- Modify: `src/communicate.ts`
- Test: `src/communicate.test.ts`

**Interfaces:**
- Consumes: `current`, `segments`, and `flushSegment()` from Task 1.
- Produces: no signature changes. In minimal mode `flushSegment()` records segments without calling `close()`, and the final send uses `data.response` or the last segment.

- [ ] **Step 1: Add the failing minimal-mode test**

```ts
it.each([
  ['the final response', 'Answer'],
  ['the last segment', undefined],
] as const)('sends only the final response for minimal detail using %s', async (_label, response) => {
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
  expect(send).toHaveBeenCalledWith(expect.objectContaining({ text: 'Answer', ...aiLabel }));
  expect(stream.messages).toEqual([]);
  expect(stream.updates).toEqual([]);
});
```

- [ ] **Step 2: Run the test to verify it fails**

```bash
npx vitest run src/communicate.test.ts -t "minimal detail"
```

Expected: FAIL because `flushSegment()` returns early for minimal detail, so `current` contains `Let me check.Answer` and the test receives the narration plus the answer.

- [ ] **Step 3: Segment minimal-mode text without closing the stream**

Replace `flushSegment()` with:

```ts
  const flushSegment = async (): Promise<void> => {
    // The no-streamer fallback keeps the full text for the final send.
    if (!deps.stream) return;
    const text = current;
    current = '';
    if (!hasText(text)) {
      if (text) deps.stream.clearText?.();
      return;
    }
    segments.push(text);
    // Minimal detail still segments so the final response can be selected,
    // but it never streams or closes a message.
    if (deps.options.maxDetail === 'minimal') return;
    const sent = await deps.stream.close();
    outboundActivityId = sent?.id ?? outboundActivityId;
  };
```

Replace the end-of-turn send block with:

```ts
  if (deps.options.maxDetail === 'minimal') {
    const text = hasText(finalResponse) ? finalResponse : segments[segments.length - 1];
    if (hasText(text)) await reply(text);
  } else if (!deps.stream) {
    const text = hasText(current) ? current : finalResponse;
    if (hasText(text)) await reply(text);
  } else if (hasText(finalResponse) && finalResponse !== segments[segments.length - 1]) {
    await reply(finalResponse);
  }
```

- [ ] **Step 4: Run the tests to verify they pass**

```bash
npx vitest run src/communicate.test.ts
```

Expected: all tests pass, including the existing `buffers and sends once for minimal detail` and `hides tool calls at minimal detail` tests.

- [ ] **Step 5: Commit**

```bash
git add src/communicate.ts src/communicate.test.ts
git commit -m "feat(teams): send only the final response in minimal detail"
```

---

### Task 3: Fall back when closing a segment fails

**Files:**
- Modify: `src/communicate.ts`
- Test: `src/communicate.test.ts`

**Interfaces:**
- Consumes: `flushSegment()` and the `reply()` helper.
- Produces: `flushSegment()` catches `close()` failures, logs a fixed message, and sends the segment as labeled text so generated text is not lost.

- [ ] **Step 1: Add the failing close-failure test**

```ts
it('falls back to labeled text when closing a segment fails', async () => {
  const stream = fakeStream();
  stream.failCloseOnce = true;
  const send = vi.fn(async () => undefined);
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
    expect(send).toHaveBeenCalledWith(expect.objectContaining({ text: 'First', ...aiLabel }));
    expect(stream.messages).toEqual(['Second']);
    expect(outboundActivityId).toBe('m2');
    expect(log).toHaveBeenCalledWith('Teams stream close failed');
    expect(JSON.stringify(log.mock.calls)).not.toContain('secret-token');
  } finally {
    log.mockRestore();
  }
});
```

- [ ] **Step 2: Run the test to verify it fails**

```bash
npx vitest run src/communicate.test.ts -t "closing a segment fails"
```

Expected: FAIL because `flushSegment()` lets the `close()` error escape, so the turn rejects and no fallback text is sent.

- [ ] **Step 3: Catch close failures in `flushSegment()`**

Replace the close block:

```ts
    segments.push(text);
    const sent = await deps.stream.close();
    outboundActivityId = sent?.id ?? outboundActivityId;
```

with:

```ts
    segments.push(text);
    try {
      const sent = await deps.stream.close();
      outboundActivityId = sent?.id ?? outboundActivityId;
    } catch {
      // SDK errors may include credentials or the stream payload. Do not log them.
      console.error('Teams stream close failed');
      await reply(text);
    }
```

- [ ] **Step 4: Run the tests to verify they pass**

```bash
npx vitest run src/communicate.test.ts
```

Expected: all tests pass.

- [ ] **Step 5: Commit**

```bash
git add src/communicate.ts src/communicate.test.ts
git commit -m "fix(teams): preserve text when a stream segment fails to close"
```

---

### Task 4: Document streaming segmentation and verify the branch

**Files:**
- Modify: `README.md`

**Interfaces:**
- Consumes: the behavior implemented in Tasks 1–3.
- Produces: user-facing documentation and full verification evidence.

- [ ] **Step 1: Update the README streaming paragraph**

In `README.md`, replace the final sentence of the paragraph at line 74:

```md
Teams allows one open stream per chat, so inbound turns are serialized per conversation.
```

with:

```md
Teams allows one open stream per chat, so inbound turns are serialized per conversation. Each agent text block streams as its own message: narration before a tool call is committed before the tool card or status, and the final answer is a separate message. All segments reply to the original inbound activity. With `maxDetail: "minimal"`, only the final response is sent.
```

- [ ] **Step 2: Run the full test suite**

```bash
npm test
```

Expected: every test file passes, including `src/communicate.test.ts` and the inbound/connector suites.

- [ ] **Step 3: Typecheck**

```bash
npm run typecheck
```

Expected: no TypeScript errors.

- [ ] **Step 4: Build**

```bash
npm run build
```

Expected: `dist/` is produced with no errors.

- [ ] **Step 5: Live Teams verification**

Run the connector from this worktree against the live Teams example and verify these two flows. The agent must emit narration before a tool call and then a final answer.

1. Ask: `Write "first line" with file_write, then tell me "second line".`
   - Expected: a text message with the narration, then the tool card, then a separate text message with the final answer.
   - Expected: all three activities are replies in the same chat/thread.
2. Ask: `Say "here is the card" and then send me a card with teams__send_card, then say "card sent".`
   - Expected: narration message, Adaptive Card, then final message, in that order.
   - Expected: the narration message is no longer updated after the card appears.

If the live example is unavailable, record that in the pull request description instead of claiming live verification.

- [ ] **Step 6: Commit**

```bash
git add README.md
git commit -m "docs(teams): describe segmented streaming"
```

---

## Self-Review

- **Spec coverage:** Task 1 covers per-block messages, tool-card/status ordering, snapshots, whitespace, approvals, timeout/error flushing, and `outboundActivityId`. Task 2 covers minimal detail. Task 3 covers close failure. Task 4 covers README and full/live verification.
- **Placeholders:** none; every code step contains the exact test or implementation code.
- **Type consistency:** `current`, `segments`, `flushSegment()`, `hasText()`, `stream.messages`, `stream.closes`, `stream.clears`, and `stream.failCloseOnce` are defined in Task 1 and used consistently later.
