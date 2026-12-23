# Legion Teams Connector — Outbound Mentions

**Date:** 2026-12-23
**Status:** Draft for review
**Package:** `@legion-collective/connector-teams`
**Builds on:** `docs/specs/2026-11-21-teams-connector-design.md`,
`docs/specs/2026-11-22-teams-group-chats-design.md`,
`docs/specs/2026-12-01-card-update-design.md`,
`docs/specs/2026-12-02-teams-channels-design.md`

## 1. Context

The connector sends Teams messages in several ways:

- inbound turns stream agent output through `runCommunicate` (`src/communicate.ts`),
  with plain-send fallbacks and a final response path;
- proactive `communicate` deliveries and `replyTo` deliveries go through
  `deliverMessage` (`src/outbound.ts`);
- resumed approval turns go through `sendResumed` (`src/approvals.ts`);
- agent-supplied Adaptive Cards go through `teams__send_card` and
  `teams__update_card` (`src/tools.ts`).

Teams renders a real @mention only when the platform receives both the visible
`<at>Display Name</at>` markup and matching structured mention metadata:

- message activities carry `entities` with `{ type: 'mention', text, mentioned }`;
- Adaptive Cards carry the same mention entries under `msteams.entities` and refer
  to them from `TextBlock.text` or `FactSet` facts.

Teams supports user mentions by Microsoft Entra object ID, which is already the
`externalId` stored on a participant's `teams` identity. The connector can
therefore resolve mentions locally against the collective directory without a
Legion core change.

Mentions are supported by Teams in group chats and channels, not in 1:1 personal
chats.

### Goals

- Let a Legion participant write `@participantId` or `@Display Name` in outbound
  group-chat/channel content and have Teams render a real mention with the
  participant's Teams identity.
- Apply mention resolving consistently to:
  - streamed and plain-fallback agent replies in inbound turns;
  - proactive `communicate` / `replyTo` deliveries;
  - resumed approval-turn replies;
  - `teams__send_card` and `teams__update_card` Adaptive Cards.
- Support both exact participant IDs and display names in text and cards.
- Escape `\@` so authors can keep a literal `@`.
- Leave unresolved, ambiguous, retired, or non-Teams tokens as literal text;
  never invent a Teams identity or fail an otherwise valid send.
- Preserve existing message segmentation, retry/fallback, channel reply hint,
  button, and card-size behavior.
- Keep personal chats unchanged.

### Non-goals

- Inbound mention normalization or mapping Teams mention IDs to Legion
  participants.
- Team/channel/tag mentions (`@channel`, `@team`, `@everyone`, tags).
- Validating that a mentioned user is a member of the target group chat or
  channel; the connector has no roster view and Teams handles the rendered
  mention.
- Enforcing Legion contact-list visibility on mention targets.
- Mention expansion in system-generated messages, approval cards, command
  replies, account-review cards, or other connector-owned cards.
- Configuring alternate mention syntax or disabling mention resolution through
  a new connector option.
- Recording mention metadata in connector state or in the Legion conversation.

## 2. Decisions

| Decision | Choice | Rationale |
| --- | --- | --- |
| Scope | Connector-only | Teams identity IDs are already in the collective; no core contract change needed |
| Eligible chats | `groupChat` and `channel` only | Teams does not support user mentions in 1:1 personal chats |
| Syntax | `@participantId`, `@Display Name`, and `\@` escape | Matches the web composer convention and natural display-name usage |
| Resolution order | Exact participant ID first, then unique display name | IDs are unambiguous; display names are a convenience |
| Target eligibility | Non-retired participant with a non-empty `teams` identity `externalId` | Entra object ID is supported as a Teams mention ID |
| Display-name ambiguity | Leave token literal when more than one participant matches | Avoid pinging the wrong user |
| Missing/unresolved token | Leave original text unchanged | Sends should not fail because a token is not a known participant |
| Wire identity | Use `teams` identity `externalId` as mention `mentioned.id` | Already stored from Entra `aadObjectId` |
| Visibility of display label | Participant `name`, falling back to participant ID | Legion knows the participant name; `mentioned.id` drives Teams resolution |
| Text integration | Prepare every agent-authored text send in eligible chats | Covers streaming, fallbacks, proactive delivery, and resumed replies |
| Streaming | Replay the prepared final segment text with entities before close | Teams SDK streamer preserves the last emitted message activity's entities |
| Chunking | Treat mention tokens as atomic, then expand per chunk | Prevents splitting `@id` / `@Display Name` tokens across messages |
| Card support | Transform `TextBlock.text` and `FactSet` fact `title`/`value`; merge `msteams.entities` | The card elements Teams documents as mention-capable |
| Card size limit | Apply `maxCardBytes` after mention expansion | The serialized outgoing card includes the added entities |
| System content | Do not mention-resolve system text or connector-owned cards | Errors, hints, commands, approvals, and account-review text are not agent content |
| State/options/core | No changes | Backward-compatible connector feature |

## 3. Mention Syntax and Resolution

### 3.1 Tokens

A mention token starts with `@` that is not escaped as `\@`. It is recognized at
the start of the text or after a non-email boundary character, and must end at a
non-word boundary, so email addresses such as `person@example.com` are not
interpreted as mentions. Punctuation around a token (for example `(@alice)` or
`@alice.`) is allowed when it does not make the token look like an email
address or domain.

The resolver tries, in order:

1. **Exact participant ID**: the text after `@` matches an active participant's
   `id`. Participant IDs use the Legion pattern
   `[A-Za-z0-9][A-Za-z0-9_-]*`.
2. **Display name**: the text after `@` matches an active participant's `name`
   case-insensitively. Multi-word display names are matched as a whole, trying
   the longest eligible names first. A trailing boundary is required.

If neither matches, or the display name matches more than one eligible
participant, the token is left exactly as written. If an ID and a display name
could both match different participants, the exact ID wins.

### 3.2 Eligible participants

A participant is eligible for mention resolution only when:

- its status is active (`(status ?? 'active') === 'active'`, i.e. not `retired`);
- it has a `teams` identity with a non-empty `externalId`;
- its display label (`name?.trim() || id`) is non-empty.

Participants with only `teams-bot`, `teams-group`, or `teams-channel` identities
are not eligible. Fallback participants without a `teams` identity are not
eligible. Retired participants are not eligible. The acting bot is not special-
cased; if it also has a `teams` identity it may be mentioned like any other
eligible participant.

### 3.3 Rendered output

For each resolved token, the connector renders:

- body text: `<at>{escapedLabel}</at>`, where `escapedLabel` HTML-escapes `&`,
  `<`, and `>` in the participant's display label;
- mention entity:

```json
{
  "type": "mention",
  "text": "<at>Alice &amp; Bob</at>",
  "mentioned": {
    "id": "aad-object-id",
    "name": "Alice & Bob",
    "role": "user"
  }
}
```

The entity `text` always matches the exact `<at>` markup inserted into the
body. Duplicate mentions of the same participant in one message/chunk reuse one
entity per distinct rendered mention label/ID pair.

`\@` is unescaped to `@` without becoming a mention; other backslashes are
preserved. Mentions inside code spans or fenced code blocks are not specially
excluded; authors can use `\@` there as well.

### 3.4 Personal chats and disabled scopes

When the target conversation is not `groupChat` or `channel` (including
`personal`, or a missing/unknown conversation type), mention resolution is
disabled: text is returned unchanged and no mention entities are added. This
keeps personal-chat behavior unchanged and avoids emitting unsupported mentions.

System-generated text is never passed through mention resolution:

- error, timeout, rejected, and status messages;
- typed starters and tool/status updates;
- chat command replies;
- the channel reply hint suffix (`channelReplyHint`);
- connector-owned approval cards and account-review cards.

## 4. Wire Formats

### 4.1 Message activities

A prepared text send becomes a `MessageActivityInput` whose text contains the
`<at>` markup and whose `entities` include the mention entities (alongside any
existing entities such as the AI-generated label). Existing AI labeling,
summaries, attachments, pacing, retry, and fallback behavior are unchanged.

### 4.2 Adaptive Cards

A card sent through `teams__send_card` or `teams__update_card` is prepared by
walking it and transforming:

- objects with `type: 'TextBlock'` and a string `text`;
- objects with `type: 'FactSet'` and string `fact.title` / `fact.value` entries.

Other card fields (titles, actions, inputs, images, data) are not mention-scanned.
Collected mention entities are appended to `card.msteams.entities`; existing
`msteams` properties and existing entity entries are preserved. The input card
object is not mutated; a prepared clone is serialized and sent.

Card mention expansion happens before `maxCardBytes` validation, so the size
error reflects the outgoing card including mention entities. Button validation
and the six-action limit are unchanged.

## 5. Architecture and Changes

### `src/mentions.ts` (new)

Own mention parsing, resolution, escaping, and rendering. It exports:

- `PreparedText` (`{ text: string; mentions: MentionEntity[] }`) and
  `MentionEntity` (`type`, `text`, `mentioned`);
- `prepareText(text, collective, conversationType)` returning unchanged text
  and `[]` when ineligible or when no tokens resolve;
- `prepareChunks(text, maxChars, collective, conversationType)` returning
  per-chunk `PreparedText` values, keeping mention tokens atomic while chunking;
- `prepareCard(card, collective, conversationType)` returning a prepared clone
  with transformed card fields and merged `msteams.entities`;
- `addMentionEntities(activity, mentions)` to attach entities to a
  `MessageActivityInput`;
- `escapeMentionLabel` and the mention-entity builder shared by text and cards.

No I/O, state, or Teams API calls live in this module.

### `src/communicate.ts`

- Add optional `mentions?: { collective: CollectiveLike; conversationType?: ConversationType }`
  to `CommunicateDeps`. Existing tests and callers without the field keep
  literal behavior; callers pass the conversation type and collective for each
  turn.
- Prepare agent-authored segment text and final agent text before sending:
  - streamed `flushSegment` sends the prepared text and attaches entities;
  - before closing a streamed segment with mentions, clear the stream's raw
    text and emit the prepared `MessageActivityInput` with entities so the SDK
    final activity includes them; retries/fallback use the prepared plain
    activity;
  - plain fallback, `minimal` detail, no-stream, and `finalResponse` sends use
    the prepared activity;
  - system replies (`Error:`, timeout, rejected, status) bypass preparation.
- Keep `lastDelivered` dedupe comparisons against raw text. When the channel
  reply hint is appended or updates a previously delivered activity in place,
  preserve the mention entities from the prepared agent text and do not resolve
  the hint itself.
- Add streaming tests around `clearText`/entity replay and failed-close fallback.

### `src/outbound.ts`

- When `deliverMessage` resolves a conversation record, use
  `record.conversationType` to decide eligibility.
- Chunk `message.content` with mention tokens treated as atomic, then expand each
  chunk and attach only that chunk's entities. With no mention tokens, chunk
  boundaries and output remain as today.
- Add mention entities alongside the AI label on the outgoing activity.

### `src/inbound.ts`

- Pass the conversation type (`personal`, `groupChat`, `channel`) and
  collective/resolver context into `runCommunicate` for each inbound turn.
- Do not apply mention resolution to command replies (`reply`/`sendText`).

### `src/approvals.ts` and `src/connector.ts`

- `sendResumed` accepts optional mention context; it prepares each resumed
  response with `prepareText` and attaches entities to the outgoing activity
  instead of changing `sendText` globally. The approval action builds the
  context from the approval activity's conversation type and the collective.
- Resumed group/channel responses prepare mentions; personal resumed responses
  stay literal.
- `sendText` keeps its current literal behavior for commands and system replies.
- Connector-owned approval cards and account-review cards remain unchanged.

### `src/tool-targets.ts` and `src/tools.ts`

- Extend conversation-target/message-target resolution to expose the target
  conversation's `conversationType` (from the exact identity branch or stored
  conversation record; unknown/missing defaults to ineligible).
- In `teams__send_card` and `teams__update_card`, after button preparation and
  before `maxCardBytes`, run `prepareCard` for eligible targets.
- Keep error wording, response shapes, state writes, and button semantics
  unchanged.

### `README.md`

- Document mention syntax, `\@` escaping, eligible chats, required `teams`
  identity/active status, display-name ambiguity, text and card support, and
  personal-chat limitation.
- Show text and card examples.

### `docs/specs/2026-12-23-teams-outbound-mentions-design.md`

- This document.

No Legion core, option, or state changes are required.

## 6. Testing

Unit tests with fakes matching the existing suites:

- `src/mentions.test.ts` (new):
  - resolves `@participantId` to `<at>Name</at>` and an entity using the Teams
    external ID;
  - resolves unique display names case-insensitively, including multi-word
    names;
  - prefers exact IDs when an ID and display name collide;
  - leaves unknown, ambiguous, retired, and non-Teams participants literal;
  - preserves email addresses and enforces boundaries;
  - unescapes `\@` and preserves other backslashes;
  - escapes HTML metacharacters in labels and matches entity text;
  - deduplicates repeated mentions;
  - disables resolution for personal/missing conversation types and enables it
    for group chats and channels;
  - transforms Adaptive Card `TextBlock`/`FactSet` fields, preserves existing
    `msteams` fields/entities, and does not mutate the input card.
- `src/communicate.test.ts`:
  - plain replies and final responses add mention entities and keep the AI label;
  - streamed segments replay prepared text/entities before close, including
    after a failed close/fallback;
  - errors/timeouts/status replies bypass mention resolution;
  - channel hint text is not resolved, while mention entities survive the hint
    and in-place final update path;
  - personal chats stay literal.
- `src/outbound.test.ts`:
  - proactive group/channel delivery resolves mentions per chunk with atomic
    tokens;
  - existing chunk boundaries are unchanged without tokens;
  - personal delivery leaves tokens/entities unchanged.
- `src/tools.test.ts`:
  - `teams__send_card` and `teams__update_card` add `msteams.entities` and
    transform supported fields in group/channel targets;
  - personal targets and system cards are untouched;
  - existing `msteams` properties/entities merge correctly;
  - `maxCardBytes` is enforced after expansion;
  - raw conversation targets resolve their stored type.
- `src/inbound.test.ts` / `src/connector.test.ts`:
  - group/channel turns and resumed approvals pass eligible resolver context;
  - personal chats do not;
  - command replies are not mention-resolved.

Verification commands: `npm test`, `npm run typecheck`, `npm run build`.

Opt-in live verification: in a group chat and a standard channel, send text
using `@participantId` and unique `@Display Name`, confirm both render/notify as
Teams mentions; test `\@` remains literal; send a card containing both elements
and confirm card mentions render; confirm a personal chat leaves the token
literal.

## 7. Compatibility

- No state schema, migration, connector option, or Legion core change.
- Deployments with existing group/channel content containing tokens that match
  active participants will now resolve those tokens into mentions instead of
  sending them literally; authors can use `\@` to keep a literal `@`.
- Existing text without resolvable tokens, card limits/button behavior, system
  messages, and personal-chat behavior remain unchanged.
- An older connector binary reading the same state is unaffected.

## 8. Risks and Limitations

- **Personal chats.** Teams does not support user mentions in 1:1 chats, so
  tokens stay literal there.
- **Membership/visibility.** The connector resolves from the collective
  directory, not the Teams group/channel roster or Legion contact visibility; a
  mentioned user who is not in the chat may not receive a notification.
- **Display names.** Teams renders the label supplied by the connector (the
  Legion participant name), which may differ cosmetically from the user's Teams
  profile name. Duplicate display names require the `@participantId` form and
  may render the same label for different identities.
- **Code/text false positives.** Mention tokens inside code spans are resolved
  unless escaped; `\@` is the explicit opt-out.
- **Card scope.** Only `TextBlock` and `FactSet` fields support card mentions;
  other card fields and card actions are not scanned. Existing `msteams.entities`
  are preserved and merged.
- **Card size.** Mention entities increase card bytes; the expanded card can
  exceed `maxCardBytes` and be rejected as before.
- **System content.** Connector-owned messages/cards intentionally do not expand
  mentions, so user-controlled text in account-review cards or command replies
  cannot ping participants.

## 9. Follow-ups

- Enforce Teams roster membership or Legion contact visibility for mention
  targets if restricted collectives need it.
- Preserve or map inbound Teams human mentions into Legion participant tokens so
  agents can reply with a mention naturally.
- Team/channel/tag mentions if Teams support expands.
- Configurable mention syntax or opt-out if deployments need different text
  conventions.
