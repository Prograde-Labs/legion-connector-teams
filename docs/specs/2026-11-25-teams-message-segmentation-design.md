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

- `stream.close()` failure: log a fixed message (no payload/credentials), send
  the segment via `reply()` with the AI label, and continue.
- Card send/update failure: unchanged; `sendCard()` logs and returns undefined.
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

## 8. Follow-ups

- Add the AI-generated label to streamed activities.
- Track Adaptive Card activity ids for reply targeting and reactions.
- Stream/segment narration produced by the approval-resume path.
- Consider a `stream.segment` abstraction in core if more connectors need the
  same boundary handling.
