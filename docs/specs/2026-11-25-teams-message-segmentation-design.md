# Legion Teams Connector — Agent Message Segmentation

**Date:** 2026-11-25
**Status:** Draft for review
**Package:** `@legion-collective/connector-teams`
**Builds on:** `docs/specs/2026-11-21-teams-connector-design.md`

## 1. Context

The Teams connector currently streams the entire `communicate` call through one
native Teams stream. Every `text_delta` from every LLM iteration is appended to
the same streamed activity, and the stream is closed only when the turn ends.

That means an agent turn like:

1. write narration,
2. call a tool,
3. write the final answer,

is rendered as one Teams message. If a tool posts an Adaptive Card, the card
appears while the original streamed message above it is still being updated. The
user sees the message pause, a card appear, then the message above the card grow
again — even though the text after the card was generated later.

Legion already stores the turn as separate assistant messages: the tool-call
turn (with its narration) and the final answer are distinct `MessageData`
entries. Telegram v2 and the web UI already treat each LLM iteration as a
separate presentation segment. The Teams connector is the outlier.

### Evidence

From the live example workspace `/tmp/opencode/teams-socket-live`:

- `conv-1795569491762-3ac79.json` stores "Let me find your conversation first."
  as a tool-call assistant message, followed by two `teams__send_card` calls and
  a separate final answer. Teams rendered the narration and final answer as one
  streamed message with cards interleaved.
- `conv-1795588406386-5d741.json` stores "PREAMBLE-ISSUE22-OK" before a
  `teams__send_card` call, then later final text.
- `conv-1795628257193-c57cc.json` stores the tool-call turn and the final answer
  as separate assistant messages.

The live log only captured one `App.send` line because native streaming bypasses
`App.send`; the conversation store is the reliable record of intended
boundaries.

### Goals

- Each agent text block becomes its own Teams message, in order.
- Tool cards and status updates are interleaved at the correct boundary.
- All messages remain in the same Teams chat/reply chain.
- `maxDetail: "minimal"` sends only the final response, matching Telegram v2.
- Existing approvals, commands, card tool buttons, outbound delivery, and state
  schema remain unchanged.

### Non-goals

- Legion core protocol changes. Core already emits `iteration_start` and
  `tool_call_start` boundaries.
- Changes to other connectors.
- Streaming narration from the approval-resume path. Resumed replies continue to
  arrive as plain messages.
- AI-labeling streamed messages. The existing streamed activity still lacks
  `addAiGenerated()`; this is a follow-up.
- Tracking Adaptive Card activity ids for reply targeting. `outboundActivityId`
  continues to mean the last closed text segment.
- Team channels.

## 2. Decisions

| Decision | Choice | Rationale |
| --- | --- | --- |
| Segment boundary | `iteration_start` and `tool_call_start` | These are the boundaries Legion already uses to store separate assistant messages |
| Text before a tool card | Finalize (close) the text segment before sending the card | Guarantees the narration message appears above the card; avoids the stream continuing above a later card |
| Stream reuse | Close then `emit`/`update` on the same streamer instance | The Teams SDK starts a new streamed message after `close()` and replies to the same inbound activity |
| Empty segments | Skip; do not close or send | Avoids blank Teams messages and SDK "no text" warnings |
| Whitespace-only segments | `clearText()` instead of `close()` | Prevents whitespace from carrying into the next message |
| `message_snapshot` | Replace the current segment's text | Preserves middleware rewrite/retract semantics within an iteration |
| `maxDetail: "minimal"` | One message containing only the final response | Matches Telegram v2 and the meaning of minimal detail |
| No streamer available | One labeled fallback message containing all text | Production always supplies `context.stream`; preserve the current fallback for tests/mocks |
| `outboundActivityId` | Id of the last successfully closed text segment | Preserves reply targeting for the final answer |
| Close failure | Log, send that segment through the labeled plain-text path, continue | Avoid losing already-generated text |
| Throttled segment (`429`) | Retry honoring `Retry-After` for up to `streamRetryWindowMs` (default 60s), then fall back | The SDK's retry is ~7.5s and ignores `Retry-After`; Teams throttles per conversation |
| `close()` resolves `undefined` | Treat as failure and fall back | The SDK resolves `undefined` when it never received a message id; the old code treated that as success and dropped the text |
| Hung `close()` | Race against `streamCloseTimeoutMs` (default 10s), `clearText()`, then fall back | Avoid the SDK's 30s wait and a late duplicate |
| Segment pacing | At least `segmentPacingMs` (default 1s) between segment closes and card/text sends | Keeps segmentation inside Teams' per-conversation rate windows |
| Tool status (`status` mode) | Close text, then `stream.update('Calling <tool>…')` | The status is a typing indicator for the next message, not part of the previous message |
| Pending approval | Finalize text, then update `Awaiting approval…`, then send approval cards | The resumed reply already arrives as a separate message |

## 3. Behavior

### 3.1 Streaming modes (`standard` / `full`)

Maintain two pieces of state:

- `current`: text in the open segment.
- `segments`: completed text blocks, in order.

`flushSegment()`:

1. Take `current` and reset it to `''`.
2. If the text is whitespace-only:
   - call `stream.clearText()` when a stream is active, so the whitespace does
     not carry into the next segment;
   - do not push, close, or send.
3. If the text has visible content:
   - push it to `segments`;
   - when a stream is active, `await stream.close()` and record the returned
     activity id as `outboundActivityId`;
   - if `close()` throws, log the failure and send the text through the labeled
     plain-text path so it is not lost.

Chunk handling:

| Chunk | Action |
| --- | --- |
| `iteration_start` | `flushSegment()`; `refreshToolCards()`; clear the tool map; `stream.update('Thinking…')` |
| `text_delta` | append to `current`; `stream.emit(delta)` |
| `message_snapshot` | replace `current`; `stream.clearText()`; `stream.emit(content)` only when `content` is non-empty |
| `tool_call_start` | `flushSegment()` **before** any card/status work; then `status` → `update('Calling <tool>…')`, `cards` → refresh old cards and send the new card, `off` → nothing |
| `tool_call_args_delta` | unchanged: accumulate for the tool card |
| `call_timeout` | stop typing; `flushSegment()`; send the timeout notice |
| `stream:done` | stop typing; `flushSegment()`; `refreshToolCards()`; if `pending_approval`, `update('Awaiting approval…')` |
| `stream:error` | `flushSegment()`; send the error once |

At the end of the turn:

1. `refreshToolCards()`.
2. `stopTyping()`.
3. `flushSegment()` for any remaining text.
4. If `final.data.response` is a string with visible text and differs from the
   last segment, send it as a labeled plain message. This covers providers that
   did not stream the final answer.
5. Handle `pending_approval`, `error`, and `rejected` exactly as today.

### 3.2 Minimal mode

No native streaming. `flushSegment()` still tracks completed blocks, but sends
nothing. At the end:

- use `final.data.response` when it is a string;
- otherwise use the last segment;
- send one labeled plain-text message when the result has visible text.

Narration before tool calls is dropped. This matches Telegram v2's minimal mode.

### 3.3 No streamer

When `deps.stream` is undefined (tests/mocks only; production always supplies
`context.stream`), accumulate all text and send one labeled fallback message at
the end, as today.

### 3.4 Ordering examples

Text, tool card, final answer:

```
[assistant] Let me check that.
[card]      🛠️ search {"q":"..."}
[assistant] Here is what I found.
```

Text, tool status, final answer (`toolDisplay: "status"`):

```
[assistant] Let me check that.
[typing]    Calling search…
[assistant] Here is what I found.
```

Text, `teams__send_card`, final answer:

```
[assistant] Here is the card you asked for.
[card]      <agent card>
[assistant] Sent — you should see it above.
```

## 4. Architecture

All changes are in `src/communicate.ts`; no core or connector-interface changes.

```
runCommunicate
├── current, segments, outboundActivityId
├── flushSegment()                 close the open text block
├── closeStream()                  existing helper; now called per segment
├── sendCard() / refreshToolCards() unchanged
└── chunk loop
    ├── iteration_start            flush -> refresh cards -> Thinking…
    ├── text_delta                 append + emit
    ├── message_snapshot           replace + clear + emit
    ├── tool_call_start            flush -> card/status
    ├── call_timeout               flush -> notice
    ├── stream:done                stop typing -> flush -> refresh cards -> approval status
    └── stream:error               flush -> error notice
```

### Same reply chain

The Teams SDK's `HttpStream` uses `replyToId: this.ref.activityId` for each send
and documents that emitting or updating after `close()` starts a new streamed
message using the same stream instance. Reusing the same streamer therefore
keeps every segment as a reply to the original inbound activity. Tool cards
continue through `ctx.send`, which already places them in the same chat/reply
chain as the existing implementation.

### Activity tracking

`outboundActivityId` is overwritten on every successful close, so it ends up as
the last text segment (normally the final answer). If a turn ends without a
final text segment, it remains the last narration segment. Card activity ids are
not recorded, matching current behavior.

### Failure behavior

Updated 2026-12-02 after issue #8 (Teams `429` during segmented streaming).

- Every segment close is raced against `streamCloseTimeoutMs` (default 10s).
  On timeout, `clearText()` discards the SDK's buffered text (so a late
  finalize cannot duplicate it) and the segment falls back.
- A close that resolves `undefined` is a failure. The SDK resolves `undefined`
  when it never received a message id; treat it as a failed segment rather
  than a success.
- Retryable errors (`429`, `412`, `502`, `503`, `504`, and transport errors)
  are retried with backoff, honoring `Retry-After` and `x-ms-retry-after-ms`,
  until `streamRetryWindowMs` (default 60s) is exhausted. Other 4xx errors
  and plain programming errors are not retried.
- After any failed close, native streaming is disabled for the rest of the
  turn: later `text_delta`/`message_snapshot` chunks are not emitted and
  later segments go out as plain sends. This stops a stale SDK close (still
  running after our timeout) from consuming the next segment's text.
- A failed segment logs `[teams] stream close failed` with the bot app id,
  Teams conversation id, Legion conversation id, inbound activity id, and a
  sanitized error (no `Bearer` token or bot client secret). At the end of the
  turn, one `[teams] delivery failures=<n> legionMessageId=<id>` line
  follows, using `-` when the reply's `storedMessageId` is unknown.
- The fallback is one ordinary `send` of the segment with the AI label; it is
  also retried, and its activity id becomes `outboundActivityId` when it
  succeeds. A failed fallback logs and the turn continues.
- Our own sends (segment closes, cards, text) are paced by
  `segmentPacingMs` (default 1s; `0` disables) to keep the burst inside
  Teams' per-conversation limits.
- Card sends and updates use the same pacing and retry; a failure logs and
  `sendCard()` returns undefined.
- Stream errors: flush the current text first, then report the error.
- Empty or whitespace-only segments never create messages.

## 5. Testing

### Unit tests (`src/communicate.test.ts`)

Extend the fake streamer to model the real SDK cycle:

- `emit()` appends to the open message's text.
- `close()` records the open message as a sent message and returns a unique id.
- `clearText()` clears the open message's text.

Cases:

1. Two iterations with text produce two messages in order.
2. `text_delta` → `tool_call_start` → `iteration_start` → `text_delta` closes
   the first message before the card send (assert close/send order).
3. An iteration with no text produces no extra message and no close.
4. A whitespace-only segment is cleared, not sent.
5. `message_snapshot` replaces the current segment and does not duplicate text.
6. `maxDetail: "minimal"` sends only the final response, not narration.
7. `pending_approval` finalizes text, updates `Awaiting approval…`, and sends
   approval cards.
8. `toolDisplay: "status"` closes text before `Calling <tool>…`.
9. `outboundActivityId` is the id of the last text message.
10. A close failure falls back to a labeled plain-text message and the turn
    continues.
11. A close that resolves `undefined` falls back, clears the buffered text,
    and returns the fallback activity id.
12. A `429` close is retried with `Retry-After`; a non-retryable `403` falls
    back immediately.
13. A hung close times out, falls back, and clears the buffered text; a
    throttled fallback send is retried instead of aborting the turn.
14. Failure logs carry the bot, Teams conversation, Legion conversation,
    inbound activity, and (at end of turn) the Legion message id, without
    leaking credentials.
15. Consecutive segment closes are spaced by `segmentPacingMs`.

### Integration/live test

Use the live Teams example:

1. Ask the agent to write a line, call `file_write`, then write a second line.
2. Verify Teams shows two text messages with the tool card between them.
3. Ask the agent to post an Adaptive Card via `teams__send_card` between two
   text blocks.
4. Verify the narration, card, and final answer appear in that order, in the
   same chat/reply chain.

## 6. Compatibility

- State schema unchanged.
- `outboundActivityId` semantics unchanged in the common case (last text
  message).
- Existing commands, approvals, card tool buttons, outbound delivery, and
  pairing behavior unchanged.
- `maxDetail: "minimal"` is a deliberate behavior change: it now sends only the
  final response instead of all narration.
- A turn may produce more Teams messages than before. This is the intended
  behavior; Teams rate limits and message size limits are unchanged.

## 7. Risks

- **SDK cycle behavior:** the fix depends on `close()` followed by `emit()`
  starting a new message. The SDK documents this; the live test verifies it.
- **Retraction:** text before a tool call is committed before the tool card is
  sent. If middleware later retracts the turn, that already-streamed narration
  remains. This is the cost of guaranteed ordering; the text was already visible
  to the user.
- **Approval status cycle:** `update('Awaiting approval…')` after the final text
  close opens a typing-only stream cycle. The next inbound turn uses a new
  activity context and streamer, as it does today.
- **Pacing latency:** `segmentPacingMs` (default 1s) adds a small delay
  between segments; a turn with many tool calls is slower but stays inside
  Teams' per-conversation rate windows. Set it to `0` to disable pacing.
- **Timeout duplicate risk:** if a close times out and the SDK later completes
  it, `clearText()` normally prevents a duplicate final message. A close
  already in its final `sendWithRetry` when the timeout fires could still
  duplicate that segment; the fallback is preferred to losing the text.
  Disabling native streaming for the rest of the turn prevents a stale close
  from picking up later segments.
- **Turn budget:** a throttled segment can spend `streamRetryWindowMs` on the
  close plus another `streamRetryWindowMs` on the fallback, and the inbound
  handler awaits the whole turn. Teams may retry the inbound activity if the
  webhook response takes too long; a total turn budget is a possible
  follow-up.

## 8. Follow-ups

- Add the AI-generated label to streamed activities.
- Track Adaptive Card activity ids for reply targeting and reactions.
- Stream/segment narration produced by the approval-resume path.
- Consider a `stream.segment` abstraction in core if more connectors need the
  same boundary handling.
