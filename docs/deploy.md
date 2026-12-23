# Deploying the Teams connector

## Build and mount

Build the connector with Node.js >=22.12.0 using `npm install` and `npm run build`. Mount the built `dist/` read-only into the Legion container. For the spec's module path below, mount it at `/app/legion-connector-teams/dist` (and make the connector's `package.json` and runtime `node_modules` available at `/app/legion-connector-teams`). Alternatively, if mounting `dist/` directly at `/app/legion-connector-teams`, use `/app/legion-connector-teams/index.js` as the module path and make its runtime dependencies resolvable there. The mount and module path must agree.

Add the following entry to the external connectors in `.legion/config.json`:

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

Persist the workspace and connector state directory across restarts. Configure `LEGION_SECRETS_KEY` in Legion's environment and keep it secure and stable; the connector requires Legion's SecretStore. Each bot's owning participant needs a `teams-bot` identity with its app ID and a SecretStore value under `teams-bot/<appId>` containing JSON `{ "appId": "...", "clientSecret": "...", "tenantId": "..." }`. Do not put secrets in config, participant files, or git.

## Transport

HTTP is the default. Route public HTTPS traffic for `teams.prograde-labs.com` through your reverse proxy or tunnel to `legion-collective:3978` (or the Legion host's exposed port 3978). Preserve the path: each bot's registered messaging endpoint is `https://teams.prograde-labs.com/teams/<participantId>/api/messages`. `GET /health` returns HTTP 200 without authentication. Ensure your container/network exposes the port to the proxy.

Alternatively set `"transport": "socket"`. Experimental Socket Mode needs no inbound port, public endpoint, or tunnel, and opens one outbound socket per configured geo for each bot. It is intended for new bots. Provision with `--socket` (`teams app create --messaging-mode socket`); `--base-url` is optional in that mode.

## Tenant and provisioning

Use a Microsoft 365 tenant with Teams and custom-app upload/sideloading enabled; personal Teams accounts cannot sideload custom apps. A Microsoft 365 Business Basic trial expires after about a month, so durable operation requires a paid seat. Install the Teams Developer CLI and the external `zip` command on the provisioning host; `zip` may be absent on minimal hosts.

The connector accepts personal chats, group chats, and standard team channels, and checks that incoming messages, install events, and approval actions match the tenant in the bot's credentials. Private and shared channels are rejected. Setting `groupChats: false` disables group chats and `channels: false` disables channels. With shared fallback enabled, inbound personal threads are isolated per Teams sender, inbound group threads per conversation, and inbound channel threads per channel thread; proactive routing uses the Legion conversation target map, then an exact participant route, then the last active fallback chat.

Use `scripts/provision-teams-bot.mjs` for each participant or `scripts/provision-all.mjs` for a selection. Existing bot registrations are reused; new identities are added through Legion's `pair` API and discovered on the next rescan (60 seconds by default). `--force` registers a replacement and updates the participant file; restart Legion or reconcile its in-memory collective before relying on the replacement, because the old identity remains active until then. See the [README](../README.md#provisioning) for arguments, credentials, and the dry-run warning. Manually install every bot in Teams; registration alone does not install it for users.

The generated Teams app manifest uses manifest schema `1.25` with `supportsChannelFeatures: "tier1"`, app version `1.2.0`, and advertises the `/new`, `/switch`, `/compact`, `/context`, `/whoami`, `/pair`, and `/help` commands. It includes `personal`, `groupChat`, and `team` scopes and no RSC permissions. Updating an existing install requires uploading the new package (or updating the app) in Teams; the command list and `team` scope are not picked up from a bot restart alone.

## Account requests

`accountRequests` lets an unpaired user request an account from a personal chat and a reviewer approve or decline it from an Adaptive Card. It applies only under `unknownUserPolicy: "pairing"`; without the option the connector keeps the code-only prompt. Configure exactly one destination participant:

```json
{
  "unknownUserPolicy": "pairing",
  "accountRequests": { "reviewDestinationParticipantId": "teams-onboarding" }
}
```

The destination can be a paired Teams user (1:1 chat), a group chat, or a standard channel. The connector sends through the bot that received the request, so that bot must be installed for a personal destination, present in the group, or installed in the channel's team. Channels also need `channels: true`, a registered channel participant, and a recorded standard-channel thread from a threaded @mention/reply; a top-level @mention alone does not create that record. A manually paired channel identity alone is rejected. Private and shared channels are rejected, and group or channel review cards are visible to their members.

Reviewer grants live in the reviewer participant's `tools` map, not in connector options:

```json
{
  "tools": {
    "teams__review_account_request": "auto",
    "create_user": "auto",
    "pair": "auto"
  }
}
```

Decline needs only the review tool; approve also needs `create_user` and `pair`, all run as the clicking reviewer. Each policy must be `auto` (optionally scoped); `requires_approval` or a missing grant refuses the click without executing the action. The review tool is registered whenever account requests are active, even if `tools` disables the connector's card tools.

Operational notes:

- Requests live in the connector state (v3). Preserve and back it up with the rest of the state directory. An older v3 file without account requests loads with none.
- Approval reserves `teams-request-<request-id>` before `create_user` and records creation before `pair`. The recorded review card offers **Retry pairing** for `reserved`, `creating`, and `created` using saved settings. If a restart leaves a request in `creating` and the retry requires operator attention, read `accountRequests.<request-id>` in `<stateDir>/state.json`; its `creation.id` is `teams-request-<request-id>`. Verify that participant's name and settings match `creation` and that it is an active user. Then, as an authorized operator, use Legion's `pair` tool to link that exact participant to the requester's `teams` identity from the request. Have the reviewer click Retry pairing; the request should reconcile to `approved` without another `create_user` or `pair` call. Do not substitute another ID.
- If the requester's Teams identity is already linked to a different participant, leave that competing link untouched; the next approval or Retry pairing closes the request as `already-paired`. If the reserved `teams-request-<request-id>` participant is then an orphan, verify it is not the competing owner and has no other identities, then retire or remove it through normal Legion participant management. Do not unpair or repoint the competing identity link.
- A reserved-ID collision refuses approval for operator attention and may mark the request `blocked`; the connector will not retry it. Resolve the conflicting participant and the request state before expecting further decisions.
- Pending requests expire after 7 days and final outcomes are retained for 7 days. Open partial approvals do not expire. An `already-paired` record with saved creation details is retained while the reserved participant exists, even if retired; removal allows normal pruning 7 days after resolution.
- **Retry delivery** in the requester's original DM resends the current review card for a `pending`, `reserved`, `creating`, or `created` request with no trusted receipt. This includes receipts dropped as invalid on reload. The replacement uses the same request and records a new receipt; other copies cannot accept decisions. An unpaired requester can send another message in the original DM to get the current status card. Blocked and closed requests cannot be resent.
- Card-update failures post a read-only follow-up. If the recorded review card is still available, use it for any further review attempt. Update failures are logged as `[teams] account review: card update failed` or `[teams] account request delivery: card update failed` (the `... failure: card update failed` variants are similar) and do not include a request ID. Request-scoped decision and delivery errors use `[teams] Account request <id>: ...` instead.
- Live verification: from an unpaired test user DM, submit a request and review it once to a paired user, once to a group chat with the bot present, and once to a standard channel with the bot installed. Confirm prefilled values, persisted participant settings and Teams link, a decline, an unpaired or unprivileged click, an unavailable destination with retry, and removing then restoring the reviewer's `pair` grant before Retry pairing. Confirm the requester's DM receives the outcome and the shared card loses its inputs after the decision.

### Local account-request smoke test

`scripts/smoke-account-requests.mjs` drives a synthetic unpaired user through the prompt card, submission, review, approval or decline, and verifies the persisted request, review receipt, created participant, Teams link, and configured defaults. It posts to the connector's local HTTP inbound endpoint, so run Legion with `"transport": "http"` and `DANGEROUSLY_ALLOW_UNAUTHENTICATED_REQUESTS=true` for the test, and give the reviewer the grants above. Restore `"transport": "socket"` afterwards if the instance normally uses Socket Mode.

```bash
LEGION_TEAMS_SMOKE_WORKSPACE=/path/to/legion-workspace \
LEGION_TEAMS_SMOKE_CONVERSATION_ID='<personal-conversation-id>' \
LEGION_TEAMS_SMOKE_REVIEWER_AAD='<reviewer-aad-object-id>' \
node scripts/smoke-account-requests.mjs
```

`LEGION_TEAMS_SMOKE_BASE` defaults to `http://127.0.0.1:3978`; `LEGION_TEAMS_SMOKE_PARTICIPANT` defaults to `assistant`. Set `SMOKE_DECISION=decline` to exercise the decline path. If `LEGION_TEAMS_SMOKE_LOG` points at the Legion log and the runtime logs SDK sends as `[teams-send]`, the script also verifies the prompt and review card sends; otherwise it submits without a prompt-card activity ID. The script creates a synthetic requester and a `teams-request-<id>` participant; remove them after the run if the workspace is shared.

### Local card-thread reply smoke test

`scripts/smoke-card-reply.mjs` exercises `teams__send_card` with `replyToMessageId` against the built connector tools, a fake Teams app, and a temporary state directory. It needs no live Teams delivery, channel, or bot credentials. Build first with `npm run build`, then run:

```bash
node scripts/smoke-card-reply.mjs
```

It verifies top-level channel cards get a `<channelId>;messageid=<activityId>` reply thread, replies to thread messages stay in the thread, replies can be updated with `teams__update_card`, Legion message-id targeting works, state persists without creating or binding a Legion conversation, mutual-exclusion and card-size limits hold, and unknown, inbound, other-bot, personal, group-chat, non-standard-channel, and channels-disabled targets are rejected without sending.

## Operations and troubleshooting

- Watch for `[legion] external connector 'teams' started` in Legion logs. This only confirms connector startup, not that each bot is usable.
- Monitor per-bot startup and shutdown and `[teams]` initialization, start, stop, directory, and rebuild errors. The current bot pool logs per-bot failures, not successful per-bot start/stop events. HTTP reconciliation restarts the listener only when the bot directory changes.
- Check for 403 delivery or conversation-creation errors, including an app not installed for the user. Install that bot manually and retry; outbound failures are logged as `Teams message delivery failed` or `Teams conversation creation failed` and returned to the initiating `communicate` call as a `failed` reason; a missing bot or conversation instead returns `not-reachable`.
- Check for missing or malformed `teams-bot` secrets and app ID mismatches; such bots are skipped. Confirm the participant identity and SecretStore key match.
- Socket Mode has no HTTP health endpoint. For HTTP, check `/health` separately from end-to-end Teams delivery.
