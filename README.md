# Legion Microsoft Teams connector

The Teams connector exposes [Legion](https://github.com/Prograde-Labs/legion) participants as individual Teams bots for personal 1:1 chats, group chats, and standard team channels. It supports text, conversation continuity, pairing, approval cards, and channel threads. Private and shared channels are not supported. Messages, installs, and approval actions must report the tenant configured in the bot's credentials.

## Prerequisites and installation

- Node.js >=22.12.0. The Teams SDK packages are pinned to 2.2.1; the HTTP server uses Express 5.
- A Microsoft 365 tenant with Teams and custom-app upload/sideloading enabled. Personal Teams accounts cannot sideload custom apps. A Business Basic trial expires after about a month; durable use requires a paid seat.
- For HTTP, a public HTTPS endpoint routed to the connector; alternatively, experimental Socket Mode needs no public endpoint.
- For provisioning, the Teams Developer CLI (`teams`), the external `zip` command (not installed on every host), and a running Legion instance with SecretStore enabled.
- A sibling checkout of the [Legion](https://github.com/Prograde-Labs/legion) repository. `@legion-collective/core` and `@legion-collective/types` are resolved from `../legion/packages/*` and are not yet published to npm.

```sh
# Clone Legion next to this repository and build its core packages first.
git clone https://github.com/Prograde-Labs/legion.git ../legion
(cd ../legion && npm ci && npm run build)

npm install
npm run build
```

## Configuration

Add this connector entry to Legion's `.legion/config.json`, adjusting paths and tenant values for your deployment:

```json
{
  "name": "teams",
  "module": "/app/legion-connector-teams/dist/index.js",
  "enabled": true,
  "options": {
    "transport": "http",
    "port": 3978,
    "publicBaseUrl": "https://teams.prograde-labs.com",
    "tenantId": "<tenant-id>",
    "stateDir": "/workspace/.legion/connectors/teams",
    "unknownUserPolicy": "pairing",
    "maxDetail": "standard",
    "toolDisplay": "status",
    "aiLabel": true
  }
}
```

Options and defaults:

| Option | Default | Purpose |
| --- | --- | --- |
| `transport` | `http` | `http` or experimental `socket`. |
| `port` | `3978` | HTTP listener port. |
| `publicBaseUrl` | unset | Public URL for provisioning/configuration; does not configure the listener. |
| `tenantId` | unset | Tenant used when creating outbound conversations. |
| `stateDir` | `$LEGION_WORKSPACE/.legion/connectors/teams` | Connector state directory; current working directory replaces `$LEGION_WORKSPACE` when unset. |
| `rescanIntervalMs` | `60000` | Directory rescan interval. |
| `socketGeos` | `["amer", "emea", "apac"]` | Socket Mode regions. |
| `unknownUserPolicy` | `pairing` | `pairing`, `auto-provision`, `reject`, or `fallback`. |
| `fallbackUserId` | unset | Required for `fallback`. |
| `groupChats` | `true` | Enable group-chat participation. |
| `groupSenderPrefix` | `"[{name}]: {message}"` | Sender prefix for group messages; `null` disables it and the template must contain `{message}`. |
| `channels` | `true` | Enable standard team-channel participation. |
| `channelReplyHint` | `"Reply with @{bot} to continue this thread."` | Suffix appended to the final text of channel turns; `{bot}` expands to the bot name, and `null` disables it. |
| `provisionerId` | `operator` | Caller for `create_user` and legacy `modify_user` during provisioning. |
| `provisionedUserDefaults` | unset | Starting settings for users created by auto-provisioning, code-only `/pair`, or account requests; also prefills the account review form. |
| `accountRequests` | unset | `{ "reviewDestinationParticipantId": "<participant-id>" }`; enables personal-chat account requests under `unknownUserPolicy: "pairing"`. |
| `pairingParticipantId` | unset | Caller for `pair`; defaults to the sender, or the provisioner during auto-provisioning. |
| `pairingTtlSeconds` | `600` | Pairing code lifetime. |
| `maxDetail` | `standard` | `minimal`, `standard`, or `full`. |
| `toolDisplay` | `status` | `off`, `status`, or `cards`. |
| `aiLabel` | `true` | Label outgoing messages as AI-generated. |
| `feedback` | `false` | Reserved for future use. |
| `typingIntervalMs` | `4000` | Typing interval; `0` disables it. |
| `segmentPacingMs` | `1000` | Minimum gap between stream segment closes and card/text sends; `0` disables pacing. |
| `streamCloseTimeoutMs` | `10000` | How long one stream close may run before the segment falls back to a plain message. |
| `streamRetryWindowMs` | `60000` | How long retryable sends and closes are retried, honoring `Retry-After`, before falling back. |
| `maxMessageChars` | `20000` | Outbound message chunk size. |
| `learnOutboundThread` | `true` | Record an outbound-initiated Legion conversation as the chat's current thread, so the Teams reply continues it. |
| `tools` | all three (`cards`, `reactions`, `list`) | Which Teams tools the connector contributes: an array subset of `cards`, `reactions`, `list`, or `false` to contribute none. |
| `maxMessageRecords` | `2000` | Maximum inbound/outbound Teams message records kept for message-id resolution; oldest records are pruned. |
| `maxCardBytes` | `28000` | Maximum UTF-8 size of serialized cards for `teams__send_card`, `teams__update_card`, and account review delivery; also limits submitted approval data. |
| `compaction` | unset | `{ agentId, instruction? }` for `/compact`; `agentId` is the summarizer agent and `instruction` overrides the default summarization instruction. |

HTTP listens on port 3978 by default, with each bot at `/teams/<participantId>/api/messages` and an unauthenticated `GET /health`. Socket Mode (`"transport": "socket"`) is experimental, intended for new bots, and opens one socket per configured geo per bot; it has no HTTP listener. Teams streaming is supported in 1:1 chats, group chats, and standard team channels. Channel turns are serialized per thread. Teams allows one open stream per chat, so inbound turns are serialized per conversation. Each agent text block streams as its own message: narration before a tool call is committed before the tool card or status, and the final answer is a separate message. All segments reply to the original inbound activity. Segment sends are paced, retried on `429`, `412`, `502`, `503`, `504`, and transport errors (honoring `Retry-After`), and fall back to one plain labeled message if a segment still fails, so text is not lost; after a failed close the rest of the turn uses plain sends. Failures are logged with the bot, Teams conversation, Legion conversation, inbound activity, and Legion message id. With `maxDetail: "minimal"`, only the final response is sent.

## Identity and credentials

Each Teams-facing agent has a `teams-bot` identity whose `externalId` is its app ID. Its Legion SecretStore entry is scoped to that participant, keyed `teams-bot/<appId>`, and contains JSON `{ "appId": "...", "clientSecret": "...", "tenantId": "..." }`. Set `LEGION_SECRETS_KEY` for Legion; the connector cannot start without its SecretStore. Never commit credentials or the provisioning environment file.

Users have a `teams` identity whose `externalId` is their Entra `aadObjectId` (the connector falls back to the Teams sender ID if absent). Unknown users default to receiving a pairing code. They give the code to a registered user, who runs `/pair <code>` to create a participant from the pending identity, or `/pair <code> <participant-id>` to pair it to an existing participant, in a personal chat or a group chat with the same bot. The connector calls Legion's core `pair` tool, subject to the caller's AuthEngine policy. Both creation paths use `create_user` as `provisionerId` (default `operator`) and require `pair` for the pairing caller. Configure `pairingParticipantId` to choose that caller.

Use `provisionedUserDefaults` to set `groups`, `contacts`, `contactGroups`, `workspaceRoot`, or `tools` for newly created participants, including those created by an approved account request (it prefills the review form). Use `"contacts": []` to set an explicit empty contact list; omitting `contacts` leaves the Legion default in effect.

```json
{
  "provisionedUserDefaults": {
    "groups": ["teams-users"],
    "contacts": [],
    "contactGroups": ["assistants"],
    "workspaceRoot": "teams",
    "tools": { "compact_conversation": "requires_approval" }
  }
}
```

Account requests are a sibling option in the same `options` object. Enabling them under `pairing` requires the exact review destination participant:

```json
{
  "unknownUserPolicy": "pairing",
  "accountRequests": { "reviewDestinationParticipantId": "teams-onboarding" }
}
```

The template's `tools` map assigns Legion tool policies by name; the top-level `tools` option selects Teams connector features (`cards`, `reactions`, and `list`). The template overrides individual policies within the connector's six default `auto` grants: `communicate`, `approval_response`, `list_conversations`, `get_conversation`, `query_usage`, and `compact_conversation`.

Linking an explicit `/pair` target leaves its settings in place. With a template configured, a provisioning retry that finds an existing user goes directly to pairing. If the template is omitted, provisioning retries refresh the connector's default grants on an existing user via `modify_user`.

Already paired participants keep their settings. To enable `/switch`, `/context`, and `/compact` for an existing participant, grant the four conversation tools:

```json
{
  "tools": {
    "list_conversations": "auto",
    "get_conversation": "auto",
    "query_usage": "auto",
    "compact_conversation": "auto"
  }
}
```

Commands fail closed when a grant is missing: the core tool error appears in the reply.

### Account requests

Set `accountRequests` to let an unregistered person request a Legion account from a personal Teams chat and have a paired user approve it from a card. The option is active only under `unknownUserPolicy: "pairing"`; group chats and channels keep their existing onboarding, and the same configuration under another policy is validated but ignored. Without `accountRequests`, an unpaired sender keeps receiving the existing code prompt.

```json
{
  "unknownUserPolicy": "pairing",
  "accountRequests": { "reviewDestinationParticipantId": "teams-onboarding" }
}
```

`reviewDestinationParticipantId` is the only account-request option. It must name an active participant with a `teams` (personal), `teams-group` (group chat), or `teams-channel` (standard channel) identity. If the participant has more than one, channel is preferred, then group, then personal. The connector posts the review card through the bot that received the request, to that exact destination; it never substitutes a fallback chat.

The request card prefills a display name from Teams and takes an optional note. The requester's name and note are shown in the review destination, along with the prefilled provisioning fields, so a group or channel destination makes them visible to every member who can read it. The card keeps the `/pair <code>` and `/pair <code> <participant-id>` fallback; both forms still redeem an existing code and are unchanged by this feature.

A personal destination opens a 1:1 chat with the reviewer, so the requesting bot must be installed for that user. A group destination needs the bot in the group and `groupChats` enabled. A standard channel destination needs `channels` enabled, the bot installed in the team, and a recorded standard-channel thread: register the channel through the normal onboarding, then @mention the bot in a threaded reply. A top-level @mention alone does not record a thread. A paired channel identity alone is not enough; delivery fails with “Mention the bot in the configured standard Teams channel, then retry delivery” until that thread has been recorded. Private and shared channels are rejected. Channel review cards are top-level posts and are updated in their thread.

Submission is persisted before the review card is sent. If an open request has no trusted review-card receipt, the requester's status card offers **Retry delivery** in the original bot's DM. This covers delivery failures and invalid receipts dropped on reload, including requests already in `reserved`, `creating`, or `created`. The retry posts a new card for the same request and records its receipt. Only the recorded review card accepts decisions; blocked or closed requests cannot be resent. An unpaired requester can send another message in the original DM to get the current status card. Repeated submissions reuse the existing open request; only one open request is kept per tenant and Teams identity across bots.

The review card shows the requested name and note and prefills name, groups, contacts, contactGroups, workspaceRoot, and the tool-policy map. Array fields accept JSON arrays and the tool field accepts a JSON object; a blank array or workspace root field is omitted, while a blank tool field means an empty policy map (`{}`), and `[]` explicitly clears a list. The tool field starts as the connector's full six-grant map (`communicate`, `approval_response`, `list_conversations`, `get_conversation`, `query_usage`, `compact_conversation`) merged with `provisionedUserDefaults.tools`, and the reviewer's edit replaces that map; Legion still adds its subscription defaults. Settings are validated again when the decision runs, and a validation or policy failure leaves the request open for another attempt. Decline takes an optional reason and ignores provisioning fields.

The click runs `teams__review_account_request` as the clicking Teams user. The tool is registered whenever account requests are active, independent of the connector's `tools` option, but each participant must grant it. The clicker must be a paired, non-retired user participant with a `teams` identity; group, channel, unpaired, and retired identities are rejected. There is no connector reviewer allowlist: AuthEngine and the participant's tool policies decide who may act. Decline needs only `teams__review_account_request`. Approve also calls `create_user` and `pair` as that same reviewer, so it needs both grants as well. These are participant policies, not connector options:

```json
{
  "tools": {
    "teams__review_account_request": "auto",
    "create_user": "auto",
    "pair": "auto"
  }
}
```

Each policy must be `auto` (optionally with a `scope`) because the connector's call path cannot complete a `requires_approval` decision from Teams; a missing or approval-gated grant refuses the click and leaves the request open. Scopes must admit the generated `teams-request-<request-id>` participant and the requester's Teams identity. Normal AuthEngine scoping applies to the review tool's `requestId` and `action` arguments as well.

Approval reserves the participant ID `teams-request-<request-id>` before creating it and records creation before pairing. The recorded review card offers **Retry pairing** for `reserved`, `creating`, and `created`; it uses the saved name and settings and shows no editable inputs. If creation succeeds and pairing fails, the card reads “Account created; Teams pairing pending.” In `creating`, a retry fails safely if the reserved participant exists but is unlinked or does not match the saved creation (name, active user type, or identities). To recover, read `accountRequests.<request-id>` in `<stateDir>/state.json`; its `creation.id` is `teams-request-<request-id>`. Verify that participant's name and settings against `creation`, then use Legion's `pair` tool as an authorized operator to link that exact participant to the requester's Teams identity recorded on the request. A reviewer click on Retry pairing then reconciles the request to approved without calling `create_user` or `pair` again. Do not substitute another participant ID.

If another path already paired the Teams identity to a different participant, the request closes as already paired and any partial creation is left for the operator. To reconcile that case, read the same request record and find the participant that currently owns the requester's Teams identity. Leave the competing link untouched. If the reserved participant is an orphan, first confirm it is not the competing owner and has no other identities, then retire or remove it with normal Legion participant management; do not unpair or repoint the competing participant. If the reserved ID is already in use, approval is refused for operator attention; depending on when the collision is observed, the request may be marked `blocked`. A collision is not retried automatically.

Decline ignores provisioning fields, and final cards show the saved status, requested name and note, and any reason without editable inputs. Replayed clicks on a closed card report the saved outcome instead of repeating the decision. Pending requests expire after seven days and final outcomes are kept for seven days. Open partial approvals do not expire. An `already-paired` record with saved creation details stays available while the reserved participant exists; retiring it alone does not start pruning. Once the participant is removed, the normal seven-day limit from resolution applies.

A failed notification to the original DM is logged and does not undo the decision; an unpaired requester's next message in that DM shows the recorded status, and a stale status card's Retry delivery does the same. Once approval pairs the identity, later messages run as the new participant. If a card update fails, the connector logs it separately and posts a read-only follow-up. Reviewers can retry on the recorded review card if it is still available. If no trusted receipt remains, the requester can use Retry delivery from their original DM status card. Card-update failures are logged as `[teams] account review: card update failed` or `[teams] account request delivery: card update failed` (the `... failure: card update failed` variants are similar), and those lines do not include the request ID. Decision and delivery errors do include it as `[teams] Account request <id>: ...`; look for those request-scoped lines when reconciling a request.

Card review differs from the legacy pairing paths. `/pair <code>` and `/pair <code> <participant-id>` keep their caller rules: in personal and group chats they call `pair` as `pairingParticipantId` when configured, otherwise as the registered human who typed the command; in a channel they always call it as that human, and creation uses `provisionerId`. Card approval always runs `create_user` and `pair` as the reviewer who clicked, with no `provisionerId` or `pairingParticipantId` override. Auto-provisioning is unchanged.

Group chats are modelled as one Legion `user` participant with a `teams-group` identity whose `externalId` is the Teams conversation ID. The group uses the same `unknownUserPolicy` as personal chats. With `auto-provision`, the participant ID is `teams-group-<name>-<hash>`; unnamed groups use `Teams group <hash>`. Group messages are prefixed with the sender's name by default. `/new`, `/switch`, `/compact`, `/context`, and `/whoami` act on the group, while `/pair` runs as the registered human who typed it. Replies are routed back through the Legion conversation target map, so a fallback participant paired to several groups still answers in the originating group.

Standard team channels are modelled as one Legion `user` participant with a `teams-channel` identity whose `externalId` is `channelData.channel.id`. Each channel thread is a separate Legion conversation keyed by the channel ID and the thread root message ID. The connector does not request RSC, so Teams delivers only channel messages that @mention the bot; a channel reply ends with `channelReplyHint` so users know to @mention the bot again. Card buttons and other invokes reach the bot without an @mention. Private and shared channels are rejected; only standard channels are supported. With `auto-provision`, the participant ID is `teams-channel-<channel-name>-<hash>` and the display name is `#<channel> (<team>)`.

Fallback maps unknown users to one shared Legion participant (`fallbackUserId`) but keeps a separate conversation and Legion thread per Teams sender, and a separate conversation per group, so fallback conversations may now be groups as well as personal chats. Proactive delivery is best effort: the Legion conversation target map takes precedence, then an exact participant route; otherwise the bot sends to the most recently active personal fallback chat (group records are excluded from that scan). It cannot reliably target a particular fallback sender, so avoid using shared fallback for private proactive messages. Proactive failures are no longer silent: failed sends are logged; both `failed` and `not-reachable` are returned to the initiating `communicate` call with a sanitized reason, and thread learning for outbound-initiated conversations is on by default (`learnOutboundThread: true`). An unresolved group cannot run `/pair` from inside itself; its pairing code must be redeemed from another chat with the same bot.

## Outbound initiation

A participant that owns a `teams-bot` identity can start a conversation with an
existing Teams participant using `communicate({ to, message })`. The target must
already exist in the collective with a `teams` (personal), `teams-group` (group
chat), or `teams-channel` (standard channel) identity. A new proactive channel
message starts a top-level post in the channel; if the Legion conversation is
mapped to a channel thread, the message is delivered into that thread. The
connector reports `delivered`, `not-reachable`, or `failed`; `accepted` is part of
the core contract but Teams never emits it. A failed send makes the synchronous
`communicate` call return an error with a sanitized reason.

On a successful send the connector records the Legion conversation as the chat's
current thread by default (`learnOutboundThread: true`), so the Teams user's next
reply continues that conversation. Set `learnOutboundThread: false` to keep the
previous thread; the conversation target map is still updated. Cold outreach to
personal and group chats, rosters, retries, and delivery receipts are not
supported yet.

Cold outreach to a channel requires the channel participant to already exist with a `teams-channel` identity. It is created by the first @mention (pairing or auto-provision) or by manual pairing. Proactive messages before the first mention are best-effort and depend on the bot being installed in the team.

## Outbound mentions

In `groupChat` and `channel` conversations, the connector expands `@participantId`
and unique `@Display Name` tokens in agent-authored text and Adaptive Card
`TextBlock`/`FactSet` fields into Teams mentions. A participant is eligible when
it is active (`status` omitted or `"active"`) and has a non-empty `teams` identity
`externalId` (the Entra object ID). The mention uses the participant's Legion
`name`, falling back to the participant ID, and resolves locally; the connector
does not verify group membership or contact visibility.

- Exact participant IDs win over display names.
- Display names match case-insensitively, with longer multi-word names tried
  first; duplicate display names stay literal.
- Unknown, retired, and non-Teams tokens stay literal. Email addresses are not
  treated as mentions.
- Escape a literal `@` as `\@`; other backslashes are unchanged.
- Personal 1:1 chats, system messages, command replies, approval cards,
  account-review cards, and channel reply hints are never mention-expanded.
- Streaming replays the final segment with mention entities; proactive messages
  keep mention tokens atomic when chunking. Adaptive Cards append mention
  entities to `msteams.entities` and apply `maxCardBytes` after expansion.

Text:

```text
Hi @bob and @Bob Smith — see the notes from \@oncall.
```

The connector sends body markup `<at>Bob</at>` / `<at>Bob Smith</at>` with
matching `mention` entities and leaves the escaped `@oncall` literal.

Adaptive Card body elements:

```json
{
  "type": "AdaptiveCard",
  "version": "1.4",
  "body": [
    { "type": "TextBlock", "text": "Hi @bob" },
    {
      "type": "FactSet",
      "facts": [{ "title": "Owner", "value": "@alice" }]
    }
  ]
}
```

The connector appends mention entities to the card's `msteams.entities`.

## Tools

The connector contributes four Teams tools (controlled by the `tools` option):

| Tool | Parameters | Purpose |
| --- | --- | --- |
| `teams__send_card` | `card` (required Adaptive Card object, schema 1.4+), exactly one of `participantId` or `conversationId`, optional `fallbackText`, optional `aiLabel`, optional `buttons` | Send an Adaptive Card. A `teams-channel` `participantId` starts a top-level channel post; a recorded channel thread `conversationId` posts into that thread. Cards larger than `maxCardBytes` are rejected. Buttons run granted tools as the clicking user. Returns the conversation and activity IDs. |
| `teams__update_card` | `messageId` (required Legion message id or Teams activity id), optional `conversationId`, `card` (required complete Adaptive Card object, schema 1.4+), optional `fallbackText`, optional `aiLabel`, optional `buttons` | Replace the card on an existing message the caller's bot sent. The supplied card is the complete card: text, summary, and actions not present are removed. With `buttons`, the card's existing actions plus the new buttons must total at most 6. Cards larger than `maxCardBytes` are rejected. Returns the conversation and activity IDs. |
| `teams__post_reaction` | `messageId` (required), `reaction` (required, e.g. `like`, `heart`, `1f440_eyes`, `launch`), optional `conversationId`, optional `remove` | Add or, with `remove: true`, remove an emoji reaction on a message. |
| `teams__list_conversations` | optional `conversationType` (`personal`, `groupChat`, or `channel`), optional `limit` (1–200, default 50) | List the Teams conversations known to the caller's bot, most recently updated first. Channel records include `channelId`, `channelName`, `channelType`, `teamId`, `teamName`, and `rootMessageId` when present. |

**Visibility is fail-closed.** The tools are registered in Legion's global registry but are hidden from an LLM unless the participant's `tools` map grants them. There are no automatic grants. To grant all four:

```json
{
  "tools": {
    "teams__send_card": {},
    "teams__update_card": {},
    "teams__post_reaction": {},
    "teams__list_conversations": {}
  }
}
```

**Authorization guidance.** Set `teams__send_card` to `requires_approval` for agents that post to humans. `teams__post_reaction` may be `auto` or `requires_approval`, depending on the deployment. `teams__list_conversations` is read-only. `teams__update_card` mutates a message the bot already posted, so treat it like
`teams__send_card` when deciding between `auto` and `requires_approval`.

**Acting bot.** Each tool acts through the caller's own live `teams-bot`, so the caller must own a `teams-bot` identity. A caller cannot use another participant's bot.

### Tool buttons

`teams__send_card` accepts an optional `buttons` array (max 6 entries), and the
card's existing actions plus the new buttons must total at most 6:

```json
{
  "participantId": "teams-chris-...",
  "card": { "type": "AdaptiveCard", "version": "1.4", "body": [] },
  "buttons": [
    {
      "title": "Add 👍",
      "tool": "teams__post_reaction",
      "args": { "messageId": "m-1", "reaction": "like" }
    }
  ]
}
```

Each button becomes an `Action.Execute` with `data.action = "tool"`. Clicking it:

1. Resolves the Teams user to a Legion participant. Unknown or retired users get
   `Not registered.`; no auto-provisioning happens on click.
2. Runs `tool` as that participant through `ConnectorContext.callTool`. The clicker's
   `tools` grants, argument scopes, and tool visibility are enforced. There are no
   automatic grants.
3. Acknowledges with a “Running <tool>…” card, then updates the card in place with the
   result. If Teams omits the card message id, the result is sent as a follow-up message.

`args` is fixed at send time. The card payload is untrusted and validated before use.

**Result formatting.** A button may include a `resultCard` Adaptive Card template:

```json
{
  "title": "List chats",
  "tool": "teams__list_conversations",
  "resultCard": {
    "type": "AdaptiveCard",
    "version": "1.4",
    "body": [
      { "type": "TextBlock", "text": "Status: ${status}" },
      { "type": "TextBlock", "text": "Count: ${count(data.conversations)}" }
    ]
  }
}
```

The template is expanded with `adaptivecards-templating` against
`{status, data, error, message, tool, args, clicker}`, where `clicker` is
`{id, name?}`. `${...}` and `$data` work. If the template is missing or invalid, the
connector uses a generic renderer (facts, arrays, or monospace JSON) and falls back to a
compact card when the result exceeds `maxCardBytes`.

**Approval-gated tools.** V1 does not create approval requests from a button click. If the
clicker's policy is `requires_approval`, the card says the tool requires approval. The
approval flow for button tools is a follow-up.

**Approval cards.** Clicking Approve or Reject replaces the card with the decided view
immediately; the connector calls `approval_response` in the background. That call resumes
the agent turn, so the resumed reply and any successor approval cards arrive as follow-up
messages. If the decision fails (for example, the clicker lacks authority), the card is
corrected in place with the error. This mirrors the acknowledge-then-update behavior of
tool buttons.

**Targeting.**

- `teams__send_card` takes either a `participantId` (a user or group participant, resolved the same way as outbound `communicate`) or a raw `conversationId` that belongs to the caller's bot.
- `teams__post_reaction` accepts a Legion message ID or a Teams activity ID as `messageId`. A raw activity ID that the connector has not recorded also needs `conversationId`.
- `teams__update_card` accepts a Legion message ID or a Teams activity ID as `messageId`, plus an optional `conversationId` for a raw activity ID the connector has not recorded. Only messages the caller's bot sent can be updated; recorded inbound messages are rejected.
- Reactions by Legion message ID only work on messages the connector recorded: the last streamed text segment of a turn and `deliverMessage` sends. Earlier narration segments, approval cards, and `reply()` fallbacks are not recorded.

**State migration.** The state schema is now v3, which adds message records and account requests. State migrates forward automatically on load (v1/v2 to v3), and a v3 file without an `accountRequests` map loads with no requests. An older connector binary that reads v3 state backs it up and starts empty, so a downgrade resets state.

### Updating cards

`teams__update_card` replaces an existing card message in place:

```json
{
  "messageId": "act-123",
  "card": { "type": "AdaptiveCard", "version": "1.4", "body": [] }
}
```

It is part of the `cards` tool group and is enabled with `tools: ["cards"]`
alongside `teams__send_card`; a deployment that enables only `reactions` or
`list` does not get it.

Use the `activityId` returned by `teams__send_card` as `messageId`. The card you
pass is the complete new card: body text, attachments, summary, and actions not
resent are removed, which is how you disable a button after a click. Pass
`fallbackText` and `aiLabel` again if you want them preserved. If `messageId` is
a raw activity id the connector has not recorded, also pass `conversationId`.

With `buttons`, the card's existing actions plus the new buttons must total at
most 6. The serialized card is subject to `maxCardBytes`, as with
`teams__send_card`.

Teams rate-limits message updates (practically around one per second per
conversation), so update coarsely rather than streaming. If the update fails
(deleted message, wrong id), the tool returns an error and does not send a new
card.

## Chat commands

- `/new` — start a new Legion conversation for the current chat (the group, in a group chat); the previous conversation remains available to `/switch`.
- `/switch` — list the chat participant's active Legion conversations as an Adaptive Card; choose one to switch this chat to it. In a personal chat, a shared fallback participant may list threads from other fallback chats; choosing one still rebinds only this Teams chat.
- `/switch <conversation-id>` — switch directly to a listed active conversation.
- `/compact [instruction]` — compact the current conversation through the configured summarizer agent; the optional instruction overrides the default.
- `/context` — show the current conversation title, status, message counts, and token/cost totals.
- `/pair <code> [participant-id]` — pair a pending identity; omit the participant ID to create a participant from the pending identity. In a group chat it runs as the registered human who typed it.
- `/whoami` — show the current participant, chat, sender, and bot app.
- `/help` — list commands.
- In a channel, `/new`, `/switch`, `/compact`, and `/context` act on the current channel thread; `/pair` runs as the registered human who typed it.

## Provisioning

Run from the connector checkout, with `--workspace` pointing to the Legion workspace containing the participant files. Replace these example values with your own:

```sh
# HTTP transport (public endpoint)
node scripts/provision-teams-bot.mjs --participant assistant --base-url https://teams.prograde-labs.com --workspace /srv/legion
node scripts/provision-all.mjs --base-url https://teams.prograde-labs.com --workspace /srv/legion --participants assistant,operator

# Socket Mode (no public endpoint)
node scripts/provision-teams-bot.mjs --participant assistant --socket --workspace /srv/legion
```

The script reuses an existing `teams-bot` app ID and its stored credentials without calling `teams app create`. For a new bot it registers the app and stores credentials via Legion's `set_secret` tool. The credentials file (`--env`, default `<workspace>/.env.teams`) is restricted to mode `0600`. The script builds the app package with `zip` and calls Legion's `pair` tool as `operator`, so a running connector discovers new identities on its next rescan. Set `--legion-url` (default `http://127.0.0.1:3000`) and `--legion-password` (default `LEGION_BOOTSTRAP_PASSWORD`) as needed.

Use `--force` to register a new bot and replace the identity in the participant file. The running collective still has the old identity until it is reconciled or Legion is restarted; restart promptly before making further changes to that participant. The old Teams registration is not deleted. Both scripts accept `--force`, `--dry-run`, and `--socket`; without `--participants` the batch script selects non-retired agents. **Dry runs still write manifests and icons and set a placeholder identity for bots they would create**, so use a disposable workspace. With `--socket`, `teams app create` runs with `--messaging-mode socket`; `--base-url` is optional.

Install each generated app manually in Teams using the printed install link or package. If SecretStore setup fails after app creation, credentials remain in the environment file; follow the script's recovery message before rerunning to avoid duplicate registrations.

The manifest is version `1.2.0` and includes `personal`, `groupChat`, and `team` scopes for both the bot and its command list. It declares no RSC permissions. Existing installs must be re-uploaded or upgraded to gain the `team` scope and become installable in a team; rerun the provisioning script for each bot and upload or update the generated package.

## Testing

```sh
npm test
```

A live Socket Mode integration test is available as opt-in with `LEGION_TEAMS_INTEGRATION=1` and `TEAMS_CLIENT_ID`, `TEAMS_CLIENT_SECRET`, and `TEAMS_TENANT_ID`. Do not put those credentials in source control.

See [deployment](docs/deploy.md) for container, proxy, and operational notes.

## Security

Bot client secrets live in Legion's SecretStore under `teams-bot/<appId>`. The provisioning environment file (`<workspace>/.env.teams`) is local, mode `0600`, and must never be committed. Report vulnerabilities privately as described in [SECURITY.md](SECURITY.md).

## License

Apache License 2.0. See [LICENSE](LICENSE).
