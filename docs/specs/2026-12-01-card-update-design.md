# Legion Teams Connector — Updating Adaptive Cards

**Date:** 2026-12-01
**Status:** Draft for review
**Package:** `@legion-collective/connector-teams`
**Builds on:** `docs/specs/2026-11-21-teams-connector-design.md`,
`docs/specs/2026-11-24-card-tool-buttons-design.md`

## 1. Context

The Teams connector can send Adaptive Cards through `teams__send_card`, and it
already replaces card messages in place for its own flows:

- card-button results are written back into the card that raised the action
  (`src/connector.ts`, `onToolAction`);
- streaming tool cards are updated by re-sending an activity with a known id
  (`src/communicate.ts`, `refreshToolCards`);
- approval decisions replace the approval card through the invoke response.

Teams supports the same operation directly through Bot Framework
(`PUT /conversations/{conversationId}/activities/{activityId}`). The Teams SDK
routes an outbound activity with an `id` to `updateActivity`
(`@microsoft/teams.apps`, `activity-sender.js`), so
`app.send(conversationId, activity)` where `activity.id` is set updates the
existing message instead of creating a new one.

Agents need that ability for cards they send themselves. A typical turn sends a
progress card, does work, then replaces the card with the final result. Today the
only options are to send a second card or leave the stale one in place.

### Goals

- Add `teams__update_card`, contributed when the `tools` option includes
  `cards`.
- Replace an existing Adaptive Card message in place through the caller's own
  Teams bot.
- Accept the `activityId` returned by `teams__send_card` as `messageId`, with an
  optional `conversationId` for raw activity ids the connector has not recorded.
- Support the same optional `buttons` array as `send_card`, with full-card
  replace semantics.
- Reuse `send_card`'s validation and limits: card object, button shape, action
  count, and `maxCardBytes`.
- Accept optional `fallbackText` and `aiLabel`, matching `send_card`.
- Return the conversation and activity ids.
- Return an error when the update fails; do not fall back to sending a new
  message.
- Make no connector state changes.

### Non-goals

- Adaptive Card `refresh` / `adaptiveCard/refresh` invokes.
- Partial or patch-style updates. The caller supplies the complete card.
- Updating approval cards or command-picker cards, whose activity ids are not
  exposed to agents.
- Text-only updates, attachments, and team channels.
- Preserving the previous summary, AI label, or actions automatically.
- Recording updated messages in connector state.

## 2. Decisions

| Decision | Choice | Rationale |
| --- | --- | --- |
| Surface | Separate `teams__update_card` tool | Keeps `send_card` semantics unambiguous; send and update can carry different Legion authorization policies |
| Target | `messageId` (Legion message id or Teams activity id) plus optional `conversationId` | Matches `teams__post_reaction`; the `activityId` from `send_card` works directly |
| Resolution | Reuse `resolveMessageTarget` | Already enforces bot ownership and Legion-id mapping |
| Direction check | Recorded targets must be outbound | A bot cannot update the user's own message; fail early with a clear error |
| Buttons | Same `buttons` shape; full-card replace | Omitting a button is how an agent disables it after a click |
| Summary and label | Optional `fallbackText` and `aiLabel`, same as `send_card` | Teams replaces the whole activity, so the caller resends what it wants kept |
| Failure | Return an error, no follow-up send | A fallback send could duplicate or post stale content |
| State | No writes | `send_card` already records the activity id; raw ids use `conversationId` |
| Gating | Under `tools: ['cards']` | No new configuration surface; Legion grants still control per-tool authorization |
| Limits | Same action cap and `maxCardBytes` as `send_card` | One card contract for both tools |

## 3. Behavior

### Tool contract

`teams__update_card` — *Replace the Adaptive Card on an existing Teams message
through the caller's Teams bot. The supplied card is the complete card; optional
buttons run granted tools as the clicking user.*

| Parameter | Required | Type | Notes |
| --- | --- | --- | --- |
| `messageId` | yes | string | Legion message id or Teams activity id, e.g. the `activityId` from `teams__send_card` |
| `conversationId` | no | string | Needed when `messageId` is a raw activity id the connector has not recorded |
| `card` | yes | object | Complete Adaptive Card JSON (schema 1.4+) |
| `buttons` | no | array | Up to 6 entries, same `{title, tool, args?, resultCard?}` shape as `send_card` |
| `fallbackText` | no | string | Plain-text summary shown when the card cannot render |
| `aiLabel` | no | boolean | Defaults to the connector's `aiLabel` option |

### Flow

1. Validate that `card` is a non-array object.
2. Resolve the caller's live Teams bot with `resolveCallerBot`.
3. Resolve the target with `resolveMessageTarget`, requiring outbound records:
   - A Legion message id must map to a recorded **outbound** message owned by
     the caller's bot.
   - A Teams activity id that matches a record must belong to the caller's bot
     and be outbound.
   - An activity id with no matching record is accepted as a raw id when
     `conversationId` belongs to the caller's bot.
4. Validate `buttons` with the existing `validateButtons`.
5. Append the built `Action.Execute` actions to any actions already present in
   the supplied card. When buttons are supplied, enforce the 6-action cap on the
   combined list. When buttons are absent, the card is used as supplied, which
   preserves `send_card`'s current behavior for cards with raw actions.
6. Serialize the outgoing card and enforce `maxCardBytes`.
7. Build a `MessageActivityInput`, add the card, set
   `activity.withId(activityId)`, apply the summary from `fallbackText`, and
   call `addAiGenerated()` when the effective `aiLabel` is true.
8. Send with `app.send(conversationId, activity)`. The SDK dispatches this to
   `updateActivity` because the payload has an `id`.
9. Return `{ conversationId, activityId }`.

### Semantics

- **Full replacement.** The new activity replaces the previous message's text,
  attachments, summary, and actions. Anything the caller does not resend is
  removed. This is what makes it possible to disable a button.
- **Bot-sent messages only.** Teams only lets a bot update messages it sent. A
  recorded inbound Legion message id is rejected before the Teams call.
- **No automatic fallback.** If the update fails because the message was deleted
  or the id is wrong, the tool returns an error. It does not send a new card.
- **No state writes.** The tool neither records nor refreshes the message.

### Errors

Errors are prefixed `teams__update_card:` and reuse the existing wording where
possible:

- `teams__update_card: card must be an object`
- `teams__update_card: <button validation error>`
- `teams__update_card: card has N actions (at most 6 actions)`
- `teams__update_card: card is N bytes (max M)`
- `teams__update_card: <SDK failure>`
- Target errors from `resolveMessageTarget`, including
  `message '<id>' belongs to another bot`,
  `conversation '<id>' does not belong to the caller's bot`, and
  `message '<id>' not found`
- A recorded inbound target fails with a message such as
  `message '<id>' was not sent by the caller's bot`.

## 4. Architecture

### Changes

- `src/tools.ts`
  - Extract the card preparation currently inlined in `sendCardTool` into a
    shared `prepareCard(card, buttons, maxBytes)` helper so send and update
    enforce identical validation.
  - Add `updateCardTool(deps)` implementing the contract above.
  - Register it in `buildTeamsTools` when `deps.options.tools.has('cards')`.
- `src/tool-targets.ts`
  - Add an optional direction filter to `resolveMessageTarget`: when it is set,
    a matching record of the other direction returns an error instead of
    falling through to the raw-id path. `post_reaction` keeps its current
    behavior by omitting the filter.
- `README.md`
  - Add the tool to the tool table, document targeting and the full-replace
    caveat, and show a progress-card example.
- `docs/specs/2026-12-01-card-update-design.md`
  - This document.

`src/bot-pool.ts`, `src/options.ts`, and `src/render.ts` need no changes. The
`TeamsAppLike.send` signature and the SDK update path are already in place.

### Update path

```ts
const activity = new MessageActivityInput(
  '',
  fallbackText ? { summary: fallbackText } : undefined,
);
activity.addCard('adaptive', outgoingCard as IAdaptiveCard);
activity.withId(activityId);
if (aiLabel) activity.addAiGenerated();
await app.send(conversationId, activity);
```

The SDK's `ActivitySender.dispatch` merges the conversation reference, sees the
payload `id`, and calls `api.conversations.updateActivity`. This is the same
path `communicate.ts` uses for streaming tool cards, so the tool adds no new SDK
surface.

## 5. Testing

Unit tests in `src/tools.test.ts`, alongside the existing `teams__send_card`
suite, using the same fake app and state helpers:

- updates a card by a recorded activity id without `conversationId`
- updates a card by a raw activity id with `conversationId`
- sets the target activity id on the outgoing activity and sends to the right
  conversation
- applies `fallbackText` as the summary and the AI label
- rejects an unknown message id
- rejects a recorded message that belongs to another bot
- rejects a recorded inbound Legion message id
- rejects a non-object card
- rejects invalid buttons, more than six buttons, and a combined action count
  over six
- rejects a card larger than `maxCardBytes`
- reports SDK update failures as tool errors and makes no second send
- tool selection: `teams__update_card` is present when `cards` is enabled and
  absent otherwise

Live verification (opt-in, matching the existing integration test style): send a
card with a button, update it with a new card and no button, confirm the message
is replaced in place and the button is gone; then update a deleted message id and
confirm the tool returns an error.

Verification commands: `npm test`, `npm run typecheck`, `npm run build`.

## 6. Compatibility

- `teams__send_card` behavior, approval cards, and existing tools are
  unchanged.
- No state schema change; no migration.
- No new connector option. Deployments with `tools: ['cards']` gain the new tool
  in the registry, but visibility remains fail-closed: an agent sees it only if
  its `tools` map grants it.
- An older connector binary reading the same state is unaffected.

## 7. Risks

- **Full replace can strip content.** Text, attachments, summary, and actions
  not present in the new card are removed. Agents must resend what they want
  kept. Documented in the README.
- **Only bot-sent messages can be updated.** Recorded inbound ids are rejected;
  raw ids rely on the Teams service to reject messages the bot did not send.
- **Throttling.** Teams rate-limits message updates (practically around one per
  second per conversation). The tool does not retry, so callers should update
  coarsely rather than stream.
- **Pruning.** `maxMessageRecords` eventually drops old records; a Legion
  message id that has been pruned needs a `conversationId` to resolve.
- **Deleted messages.** The update fails and the caller must decide whether to
  send a new card.
- **Team channels.** Personal and group chats are supported; channels remain out
  of scope, matching the rest of the connector.
- **Raw actions.** When `buttons` is absent, the card's existing actions are
  not capped at six, matching `send_card`. A caller can still send a card that
  Teams renders partially.

## 8. Follow-ups

- Adaptive Card `refresh` support for self-updating cards.
- Record approval-card and command-picker-card activity ids so those can be
  updated.
- A text-update tool or partial card patches, if agents need finer-grained
  updates.
