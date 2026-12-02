# Legion Teams Connector — Team Channels as Participants

**Date:** 2026-12-02
**Status:** Approved for planning
**Package:** `@legion-collective/connector-teams`
**Builds on:** `docs/specs/2026-11-21-teams-connector-design.md`,
`docs/specs/2026-11-22-teams-group-chats-design.md`

## 1. Context

The Teams connector supports personal 1:1 chats and group chats. Group chats are
modelled as one Legion `user` participant per Teams group, with the group
`conversation.id` as the identity's `externalId`. Team channels were left as a
follow-up because they need @mention routing, channel installation, and threaded
replies.

This spec adds **standard team channels** (`conversationType === 'channel'`) using
the same participant model. A channel is one Legion `user` participant. Each
channel thread is a separate Legion conversation, so context stays per-thread
while the channel keeps a single participant identity.

The connector stays on the no-RSC, mention-only path: Teams delivers a channel
message to the bot only when the bot is @mentioned. Follow-ups in a thread must
mention the bot again. A configurable reply hint makes that requirement visible.
RSC and joined-thread continuity are future work.

### Goals

- A Teams channel can @mention a Legion bot and receive a reply in the same
  thread.
- The channel is a Legion `user` participant with its own memory and conversation
  state; each thread is a separate Legion conversation.
- Unknown channels use the same provisioning policy as unknown personal users and
  groups.
- The agent sees who spoke through the existing `groupSenderPrefix` attribution.
- Streaming, typing, tool cards, approvals, commands, and card buttons work in
  channel threads.
- Proactive messages can start a new top-level channel post or continue an
  existing thread when the Legion conversation is mapped to one.
- Existing personal-chat and group-chat behavior and state remain compatible.

### Non-goals

- RSC permissions (`ChannelMessage.Read.Group`) and non-@mention message
  delivery. The bot only receives messages that @mention it.
- Joined-thread continuity without a fresh @mention.
- Private and shared channels. Standard channels only.
- Channel discovery or Graph-based team/channel enumeration.
- Per-human Legion participants inside a channel.
- Member rosters, targeted messages, meeting chats, and file attachments.
- Multiple Legion bots answering in the same channel without ambiguity.

## 2. Decisions

| Decision | Choice | Rationale |
| --- | --- | --- |
| Representation | One `user` participant per standard channel | Matches the group-chat model and Legion's sender/recipient `communicate` model; no core runtime change |
| Identity | `{connector:'teams-channel', externalId:'<channelId>'}` | `channelData.channel.id` is stable and shared by all threads in the channel; keeps channels separate from `teams` and `teams-group` |
| Threads | One Legion conversation per channel thread, keyed by `activity.conversation.id` | Threads are separate discussions; using the opaque conversation ID keeps keys consistent with the group path |
| Provisioning | Same `unknownUserPolicy` as personal chats and groups | One trust model; `auto-provision` works in the local deployment |
| Participant ID | `teams-channel-<slug(channelName)>-<hash6(channelId)>` | Stable, human-readable, collision-resistant |
| Attribution | Reuse `groupSenderPrefix` | One attribution setting; channels behave like group chats |
| Mention policy | Respond only when the bot is @mentioned; ignore other messages | No RSC means Teams only delivers @mentions; the filter also makes later RSC adoption safe |
| Streaming | Native streaming; final-send fallback | The Teams SDK already places channel responses and streams in the inbound reply chain |
| Concurrency | Serialize turns per channel thread | Teams allows one open stream per conversation |
| Approvals | Any registered channel member with authority | AuthEngine already checks the clicking participant's `approvalAuthority` against the requester |
| Commands | Thread-scoped, except `/pair` as the typing human | `/new`, `/switch`, `/compact`, and `/context` describe the thread; `/pair` must use the human's authority |
| State | Keep schema v3; add optional channel fields | No structural migration; old state files keep working |
| Outbound | Top-level for new proactive messages; mapped thread for replies | Matches Teams threading guidance and keeps approvals/resumed turns in context |
| Reply hint | Configurable `channelReplyHint` template | Without RSC, users need to know that follow-ups require an @mention |

## 3. Architecture

```
Teams standard channel
   │  activity.conversation.conversationType = 'channel'
   │  activity.channelData.channel.id, channel.type, channel.name
   │  activity.channelData.team.id/name
   │  activity.channelData.replyChain.id (thread root)
   ▼
TeamsConnector
   ├── Inbound
   │     ├── tenant check
   │     ├── require a bot @mention
   │     ├── strip only the bot's @mention
   │     ├── reject private/shared channels
   │     ├── resolve channel by channel.id (teams-channel identity)
   │     ├── unknown policy → pairing / auto-provision / reject / fallback
   │     ├── sender attribution prefix
   │     └── communicate from the channel participant to the mentioned bot
   ├── Approvals   clicking human resolved via their teams identity
   ├── Outbound    target map → thread, else top-level channel post
   └── State       conversations, pendingPairs, legionConversations, targets, messages
   ▼
Legion core: ConnectorContext.streamTool / callTool / registry (unchanged)
```

Personal chats and group chats keep their existing paths. The connector decides
the path from `activity.conversation.conversationType`. No core code changes.

## 4. Identity

### 4.1 Channel identity

A channel participant carries:

```json
{ "connector": "teams-channel", "externalId": "<channelId>" }
```

`channelId` is `activity.channelData.channel.id`, for example
`19:...@thread.tacv2`. It is the channel scope shared by all threads, and it is
the ID used by `App.send` to start a new top-level channel post.

Personal participants keep `{ "connector": "teams", "externalId": "<aadObjectId>" }`.
Group participants keep `{ "connector": "teams-group", "externalId": "<conversation.id>" }`.

### 4.2 Resolution

For a `channel` activity:

1. Read `channelId` from `activity.channelData.channel.id`.
2. `collective.findByIdentity('teams-channel', channelId)`.
3. A retired participant is treated as unknown.
4. Otherwise apply `unknownUserPolicy` (section 6).

The sender (`activity.from.aadObjectId`) is **not** used to resolve the channel.
It is used for attribution, `/pair` authority, approvals, and card-button clicks.

### 4.3 Naming

- Participant ID: `teams-channel-<slug(channelName ?? 'channel')>-<hash6(channelId)>`.
- Display name: `#<channelName> (<teamName>)` when both names exist;
  `#<channelName>` when only the channel name exists;
  `Teams channel <hash6(channelId)>` otherwise.
- `slug` and `hash6` reuse the existing identity helpers.

### 4.4 Attribution

Channel messages use `groupSenderPrefix`:

- default: `[{name}]: {message}`
- `null` disables attribution
- `{message}` is required; `{name}` is optional
- `resolveOptions` already throws if the template contains no `{message}`

Commands are handled before the prefix is applied.

## 5. Inbound flow

Per-App handlers are unchanged. The message handler branches on conversation
type. A channel activity is handled when `channels` is enabled.

### 5.1 Order

1. Accept `personal`, `groupChat`, and `channel` conversations according to the
   enabled options. Reject anything else with the supported-types message
   (section 14).
2. Enforce the bot tenant (unchanged).
3. Read the sender's Teams ID (unchanged).
4. For a channel, require a bot mention:
   - `activity.entities` contains a `mention` whose `mentioned.id` equals
     `activity.recipient.id`.
   - If there is no such mention, ignore the message silently. This keeps the
     connector correct if RSC is enabled later.
5. Reject private and shared channels with
   `Only standard channels are supported.` when
   `activity.channelData.channel.type` is `'private'` or `'shared'`.
   A missing `type` is treated as standard.
6. Read `channelId` (`channelData.channel.id`) and the thread conversation ID
   (`activity.conversation.id`). Reply with a clear error and return when either
   is missing.
7. Strip only the bot's @mention:
   `stripMentionsText(activity, { accountId: activity.recipient.id })`.
   Human-to-human @mentions are preserved.
8. Resolve or provision the channel participant.
9. Handle commands (section 7).
10. Apply the attribution prefix.
11. Run `communicate` as the channel participant, with the reply hint as the
    final-text suffix (section 8).

A bare @mention (empty text after stripping) gets an empty message, matching the
group path.

### 5.2 Conversation record

For channel threads, upsert:

```
<appId>:<participantId>:<threadConversationId>
  conversationId: threadConversationId,
  conversationType: 'channel',
  externalId: channelId,
  channelId,
  channelName,
  channelType,
  teamId,
  teamName,
  rootMessageId,
  tenantId,
  serviceUrl,
  updatedAt
```

- `threadConversationId` is `activity.conversation.id`, used as an opaque key.
  It includes `;messageid=<root>` for channel threads.
- `rootMessageId` is `activity.channelData.replyChain.id` when present. It is
  metadata for outbound and diagnostics; the key does not depend on it.
- `channelType` is `activity.channelData.channel.type` when present.
- `tenantId` and `serviceUrl` are copied from the activity.

Top-level proactive channel records use:

```
<appId>:<participantId>:<channelId>
  conversationId: channelId,
  conversationType: 'channel',
  externalId: channelId,
  channelId,
  channelName,
  channelType,
  teamId,
  teamName,
  updatedAt
```

The top-level key does not collide with thread keys, because thread keys contain
`;messageid=`.

`ctx.registry.setActive(participantId, 'teams')` is called on every inbound
message, as before.

### 5.3 Channel installs

`install.add` and `conversationUpdate` for team/channel events are ignored for
state. The first inbound @mention creates the conversation record. Proactive
messages before that first mention use the channel identity directly and are
best-effort.

## 6. Provisioning

`channels` (default `true`) enables the channel path. The same
`unknownUserPolicy` applies:

| Policy | Channel behavior |
| --- | --- |
| `pairing` (default) | Reply with a 6-character code bound to `(appId, 'teams-channel', channelId)`; a registered human runs `/pair <code> <participant-id>` |
| `auto-provision` | `create_user` then `pair` with connector `teams-channel` |
| `reject` | Reply with the channel ID and a registration hint |
| `fallback` | Use `fallbackUserId`; conversation state is isolated per thread |

### 6.1 Auto-provision

1. `id = teams-channel-<slug(channelName ?? 'channel')>-<hash6(channelId)>`
2. `name = #<channelName> (<teamName>)`, `#<channelName>`, or
   `Teams channel <hash6(channelId)`
3. `ctx.callTool(provisionerId, 'create_user', { id, name, tools })` where
   `tools` grants `communicate: 'auto'`, `approval_response: 'auto'`,
   `list_conversations: 'auto'`, `get_conversation: 'auto'`,
   `query_usage: 'auto'`, and `compact_conversation: 'auto'` (same as groups).
4. `ctx.callTool(pairingParticipantId ?? provisionerId, 'pair', { participantId: id, connector: 'teams-channel', externalId: channelId })`

A `pending_approval` result is reported to the channel; an error leaves the
channel unresolved. The `create_user`/`pair` flow is unchanged from personal and
group provisioning; only the connector and external ID differ.

### 6.2 Pairing codes

`pendingPairs` uses the existing shape:

```json
{ "<code>": { "appId": "…", "connector": "teams-channel", "externalId": "<channelId>", "expiresAt": "…" } }
```

Codes remain 6 characters, single-use, TTL-bound, and reused for the same
`(appId, connector, externalId)`.

The unknown-channel reply:

> This channel isn't registered with Legion yet. Ask someone with the `pair` tool
> to run `/pair <code> <participant-id>. Channel ID: `<channelId>`.

The reject reply:

> This channel isn't registered with Legion yet. Channel ID: `<channelId>`.
> Ask an administrator to register it.

### 6.3 Retired participants

A retired channel participant is treated as unknown and follows the policy.

## 7. Commands

Commands are thread-scoped. They are handled only when the bot is @mentioned, so
no extra command mention policy is needed.

| Command | Channel behavior |
| --- | --- |
| `/new` | Clears the thread's Legion conversation (`<appId>:<participantId>:<threadConversationId>`) |
| `/switch` | Lists the channel participant's active conversations; choosing one binds the thread to it |
| `/switch <conversation-id>` | Binds the thread directly |
| `/compact [instruction]` | Compacts the thread's conversation |
| `/context` | Shows the thread's conversation title, status, message counts, and usage |
| `/pair <code> <participant-id>` | Runs as the typing human when that human is a registered participant; uses the pending `connector`/`externalId` |
| `/whoami` | Shows the channel participant, team, channel, thread, sender, and bot app |
| `/help` | Lists commands, including the channel behavior |

`/whoami` channel output:

```
Participant: <channelParticipantId>
Team: <teamName ?? teamId ?? (unknown)>
Channel: <channelName ?? channelId>
Thread: <threadConversationId>
Sender: <senderName ?? aadObjectId>
Bot app: <appId>
Conversation: <legionConversationId ?? (none)>
```

An unregistered human in a channel gets
`Only registered users can redeem pairing codes.` A channel participant is not
required to have `pair`; the human's authority is what AuthEngine checks.

In fallback mode, the shared fallback participant may have conversations from
other fallback channels and threads. `/switch` can list them, but choosing one
binds only the current thread. The thread key still isolates delivery.

The `/help` footer gains:
`In a channel, /new, /switch, /compact, and /context act on this thread; /pair runs as you.`

## 8. Streaming, typing, and the reply hint

### 8.1 Native streaming

The Teams SDK places channel responses and streams in the inbound reply chain
when `channelData.replyChain.id` and `channelData.channel.id` are present.
`context.stream` and `context.send` already handle this; the connector keeps its
current chunk mapping:

- `stream.update('Thinking…')` for informative updates
- `stream.emit(delta)` for text
- `stream.close()` for the final message

If `context.stream` is absent, or the stream throws, the connector sends the
final text with a normal message activity. The fallback `context.send` also
lands in the channel thread.

For a top-level channel post, the SDK uses `channelData.replyChain.id` (the
post's own message ID) and replies in a new thread under that post. For a message
already inside a thread, the reply stays in the same thread.

### 8.2 One stream per thread

Teams allows one open stream per conversation. Inbound turns are serialized per
channel thread key `<appId>:<threadConversationId>` with the existing promise
chain, so two simultaneous @mentions in one thread do not open competing
streams. Different threads in the same channel may run concurrently.

### 8.3 Typing

The periodic typing indicator and "stop typing before the final reply" behavior
are unchanged. Typing activities do not need a thread placement.

### 8.4 Reply hint

New option:

```json
"channelReplyHint": "Reply with @{bot} to continue this thread."
```

- Type: `string | null`.
- Default: `"Reply with @{bot} to continue this thread."`.
- `null` disables the hint.
- Otherwise the value must be a non-empty string after trimming.
- `{bot}` expands to the bot's display name (`BotEntry.name`). Other text is
  used verbatim. If the template has no `{bot}`, it is still valid.
- The hint is appended to the **final text** of a normal channel turn only:
  - minimal detail: the selected final response;
  - streaming: the last delivered text segment, or the separate final response
    when one is sent after streaming;
  - no streamer: the fallback text send.
- It is not appended to command replies, approval cards, card-only responses,
  proactive messages, or error messages.
- If the turn delivered no text, no hint is sent.

This is a UX disclosure, not a delivery workaround. Without RSC, Teams will not
deliver a thread reply that does not @mention the bot.

## 9. Approvals

Approval cards are posted in the channel thread by the existing `communicate`
path. When the Legion conversation is mapped to a thread, delivery uses that
thread; otherwise it starts a top-level post.

When a member clicks Approve/Reject:

1. Resolve the clicking human with `collective.findByIdentity('teams', aadObjectId)`.
   An unregistered clicker gets `Not registered.`
2. Call `approval_response` as that human. AuthEngine checks their
   `approvalAuthority` against the requester. No core changes are needed.
3. Return a decided Adaptive Card with no buttons: outcome, tool, args, requester,
   optional rejection reason, and the decider's display name.
4. Deliver any resumed replies and successor approval cards back to the thread
   through `context.send`.
5. On failure, keep the buttons and return an error message.

Card actions are invokes, so they reach the bot without an @mention. The card
update uses the channel thread's conversation ID and the card activity ID; on
failure it falls back to a follow-up send in the thread.

The card input `reason` continues to be merged into `Action.Execute` data and
passed as `message` to `approval_response`.

## 10. Outbound

`deliver(message)`:

1. Resolve the bot from the sender's `teams-bot` identity (unchanged).
2. If `legionConversationTargets[message.conversationId]` exists and belongs to
   the sender's bot and the recipient, use that conversation record:
   - a channel thread record sends to its thread conversation ID;
   - a channel top-level record sends to the channel ID;
   - group and personal records keep their existing behavior.
3. Else, if the recipient has a `teams-channel` identity, send a new top-level
   post to `externalId` (the channel ID). Store a top-level record under
   `<appId>:<participantId>:<channelId>` with `conversationType: 'channel'`,
   `externalId`, `channelId`, and `updatedAt`. A `teams-channel` identity takes
   precedence over `teams-group` and `teams` identities when a participant has
   more than one.
4. Else use the existing group-chat and personal paths.
5. Chunk the content, add the AI label, and send with `App.send`. 403 handling
   is unchanged.
6. Update the Legion conversation target map. `learnOutboundThread` keeps its
   existing behavior; for a top-level channel post it binds the top-level key,
   while a later inbound thread reply binds the thread key.

Cold outreach to a channel requires the channel participant to already exist in
the collective with a `teams-channel` identity. It is created by the first
@mention (pairing or auto-provision) or by manual pairing. Proactive messages
before the first mention are best-effort and depend on the bot being installed
in the team.

## 11. Tools

The connector continues to contribute the same four Teams tools. Channel support
changes targeting and metadata:

### 11.1 `teams__list_conversations`

`conversationType` accepts `personal`, `groupChat`, and `channel`. Channel
records include:

- `conversationId` (thread conversation ID, or channel ID for a top-level record)
- `conversationType: 'channel'`
- `externalId` (channel ID)
- `channelId`, `channelName`, `channelType`, `teamId`, `teamName`,
  `rootMessageId` when present
- `updatedAt`

The agent can use a thread's `conversationId` to target it.

### 11.2 `teams__send_card`

- `participantId` pointing at a `teams-channel` participant starts a new
  top-level post in that channel and stores a top-level channel record.
- `conversationId` pointing at a recorded channel thread posts into that thread.
- `conversationId` pointing at a recorded top-level channel record posts to the
  channel top level.
- The existing card validation, button handling, size limit, AI label, and
  message recording are unchanged.

### 11.3 `teams__update_card`

Works on recorded channel messages. A thread message resolves through the
message record's thread conversation ID; the update is sent in place. Only
messages the caller's bot sent can be updated, as before.

### 11.4 `teams__post_reaction`

Works on recorded channel messages, including thread messages, using the thread
conversation ID and activity ID.

### 11.5 Targeting rules

- A raw channel `conversationId` must belong to the caller's bot. The connector
  verifies this through its conversation records; a channel or thread that has
  never been recorded needs a `participantId` first, or an inbound mention to
  create the record.
- When resolving a `participantId`, a `teams-channel` identity is checked
  before `teams-group` and `teams`, so a channel participant always targets the
  channel rather than a fallback chat.
- Card actions and `/switch` cards use the same thread key as inbound messages,
  so the clicker continues in the same Legion conversation.
- Clickers are resolved through their `teams` identity. Unknown clickers get
  `Not registered.`; no auto-provisioning happens on click.

## 12. Persistent state

State schema remains v3. `ConversationType` gains `'channel'`, and
`ConversationRecord` gains optional channel metadata:

```json
{
  "version": 3,
  "conversations": {
    "<appId>:<participantId>": {
      "conversationId": "…",
      "conversationType": "personal",
      "externalId": "…",
      "tenantId": "…",
      "serviceUrl": "…",
      "displayName": "…",
      "updatedAt": "…"
    },
    "<appId>:<participantId>:<threadConversationId>": {
      "conversationId": "<threadConversationId>",
      "conversationType": "channel",
      "externalId": "<channelId>",
      "channelId": "<channelId>",
      "channelName": "…",
      "channelType": "standard",
      "teamId": "…",
      "teamName": "…",
      "rootMessageId": "…",
      "tenantId": "…",
      "serviceUrl": "…",
      "updatedAt": "…"
    }
  },
  "pendingPairs": { "…": { "appId": "…", "connector": "teams-channel", "externalId": "…", "expiresAt": "…" } },
  "legionConversations": { "…": "…" },
  "legionConversationTargets": { "…": "…" },
  "messages": { "…": "…" },
  "legionMessages": { "…": "…" }
}
```

### 12.1 Compatibility

- `isV3` does not validate `conversationType`, so existing v3 state loads
  unchanged.
- v1 and v2 state migrate to v3 exactly as before.
- The new channel fields are optional; personal and group records are unchanged.
- Corrupt files are still backed up to `state.json.bak-<timestamp>` and replaced
  with empty v3 state. Writes remain atomic and mode 0600; no secrets are stored.
- An older connector binary can read v3 state containing channel records, but it
  is not channel-aware. A downgrade may list channel records without handling
  them correctly.

## 13. Configuration

| Option | Type | Default | Meaning |
| --- | --- | --- | --- |
| `channels` | `boolean` | `true` | Enable the standard-channel path |
| `channelReplyHint` | `string \| null` | `'Reply with @{bot} to continue this thread.'` | Final-text hint for channel turns; `null` disables |

All existing options are unchanged. `groupSenderPrefix` applies to channels as
well as groups. `resolveOptions` validates:

- `channels` is a boolean when present;
- `channelReplyHint` is `null` or a non-empty string after trimming.

There is no RSC option in this version.

## 14. Supported-types messages

The connector chooses the rejection text from the enabled conversation types:

| Enabled | Message |
| --- | --- |
| personal, group, channel | `Only personal chats, group chats, and channels are supported.` |
| personal, group | `Only personal chats and group chats are supported.` |
| personal, channel | `Only personal chats and channels are supported.` |
| personal only | `Only personal chats are supported.` |

The same helper is used by message handling, approval actions, tool actions, and
switch actions so the behavior is consistent.

## 15. Provisioning manifest

The generated manifest changes for every bot:

- `manifestVersion`: `1.19` (unchanged schema version)
- app `version`: `1.2.0` (bumped so Teams can apply the update)
- `bots[0].scopes`: `["personal", "groupChat", "team"]`
- `commandLists[0].scopes`: `["personal", "groupChat", "team"]`
- no RSC permissions are declared; `permissions` stays
  `["identity", "messageTeamMembers"]`

The provisioning scripts keep their current flow. The generated package is
installed manually in Teams. Existing installs must be re-uploaded or upgraded
to gain the `team` scope and become installable in a team.

The README and `docs/deploy.md` must document:

- the `team` scope and manifest upgrade;
- the standard-channel-only limitation;
- the no-RSC, @mention-only delivery model;
- the reply hint and the `channelReplyHint` option;
- team installation and first-mention provisioning.

## 16. Testing

Unit tests (no live Teams required):

- Channel resolution for `pairing`, `auto-provision`, `reject`, and `fallback`.
- Retired channel participant treated as unknown.
- Channel naming and ID generation for named, unnamed, and team-qualified
  channels.
- Mention detection: a bot mention is required; messages without one are
  ignored; only the bot's mention is stripped and human mentions survive.
- Private/shared channel rejection and missing channel/thread IDs.
- Attribution template: default, custom, disabled, and missing `{message}`.
- Thread key and record fields, including `channelId`, `teamId`, `teamName`,
  `channelName`, `channelType`, and `rootMessageId`.
- Commands: `/new`, `/switch`, `/compact`, `/context`, `/whoami`, `/pair`,
  and `/help` on the channel thread key.
- Approvals in a channel: clicker resolution, decided card with reason and
  decider, resumed delivery, and failure keeps buttons.
- Outbound: top-level channel post, mapped thread delivery, target-map
  precedence, fallback channel isolation, and `canDeliver` for `teams-channel`.
- Tools: `teams__list_conversations` channel filter and metadata,
  `teams__send_card` participant (top-level) and conversation (thread),
  `teams__update_card`, and `teams__post_reaction`.
- Reply hint: default, custom `{bot}` expansion, disabled, and final-text-only
  placement.
- State v1 → v3 and v2 → v3 migration; v3 with channel records loads unchanged.
- Manifest generation includes the `team` scope and version `1.2.0`.
- Existing personal-chat and group-chat tests remain green.

Verification: full test suite, typecheck, build, and a live retest in a real
standard Teams channel.

## 17. Risks and open items

| Risk | Mitigation |
| --- | --- |
| No RSC means only @mentions are delivered | Configurable reply hint tells users to @mention the bot; RSC is future work |
| Thread follow-ups without an @mention are invisible | Document the limitation; reply hint; card actions still work as invokes |
| Private and shared channels are unsupported | Detect `channel.type` and return a clear message; standard channels only |
| Multiple Legion bots in one channel | One bot per channel; a channel identity does not include the app ID, matching the group-chat limitation |
| Existing installs lack the `team` scope | Bump manifest version and document re-upload/upgrade |
| Channel thread conversation IDs are opaque | Use `activity.conversation.id` as an opaque key; store channel ID and root message ID separately |
| App-level send may use the wrong service URL for a channel | Store `serviceUrl`; verify live; fall back to the inbound conversation on failure |
| Channel rate limits | Reuse the existing pacing, retry, and stream-fallback behavior |
| RSC adopted later | The connector already ignores non-mention messages; joined-thread continuity would be a follow-up |
| First proactive message before any mention | Requires a registered channel participant and team installation; best-effort |

## 18. Future work

- RSC (`ChannelMessage.Read.Group`) with mention-or-joined-thread continuity.
- Private and shared channel support, subject to Teams posting limitations.
- Graph/TeamClient-based channel discovery and provisioning.
- Team-level participant model and per-channel member rosters.
- Channel and team rename events updating stored metadata.
- Reading recent thread context through Graph when RSC is enabled.
- File attachments and citations.
