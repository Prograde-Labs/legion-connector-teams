# Teams Account Requests and Provisioning Defaults Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Configure the initial settings of Teams-provisioned Legion accounts and let people request and review accounts through Teams Adaptive Cards.

**Architecture:** Existing onboarding entry points share a typed provisioning template. An opt-in account-request service persists requests and owns their lifecycle; Teams card handlers verify chat context, and the reviewer acts through the connector's registered tool and Legion's existing AuthEngine.

**Tech Stack:** TypeScript ESM, Node.js >=22.12.0, Microsoft Teams SDK 2.2.1, Adaptive Cards, Legion core tools, Vitest.

**Spec:** [Teams account requests and provisioning defaults](../specs/2026-12-07-teams-account-requests-design.md)

## Global Constraints

- Base work on the existing `feat/teams-account-requests` worktree, which starts from connector `main` (`b089e41`) and includes design commit `cb217a1`.
- `accountRequests` is optional and affects the `pairing` policy only.
- Group and channel onboarding stays on existing paths. Review destinations may be personal chats, group chats, or standard channels; respect `groupChats` and `channels`.
- Identity, participant ID, user type, and operator status are outside the template.
- Preserve both existing `/pair` forms, existing callers on those paths, and state versions 1–3.
- Both review decisions use `teams__review_account_request` as the authenticated clicking user. Approval runs `create_user` and `pair` as the same user. The connector call path requires a directly authorized policy (`auto`, optionally scoped).
- Maintain one open request per tenant and Teams identity across bots in the connector. Expire untouched pending requests after seven days; retain final outcomes for seven days; do not expire partial creations.
- No changes to Legion core, Teams SDK versions, or the deployment configuration. The worktree's `../legion` link supplies the built local `@legion-collective/*` packages.

## File map

| Path | Responsibility |
| --- | --- |
| `src/provision-defaults.ts`, `src/options.ts` | Validate creation settings and resolve connector configuration. |
| `src/provision.ts`, `src/inbound.ts` | Apply the template on legacy creation paths; offer the request card in eligible DMs. |
| `src/state.ts`, `src/account-request-state.ts` | Type and persist request records, enforce retention and compatible loads. |
| `src/account-requests.ts` | Serialize submission and review; persist transitions; provision via `ConnectorContext.callTool`. |
| `src/account-request-cards.ts` | Build the DM and review forms, parse inputs, and render status cards. |
| `src/account-request-delivery.ts`, `src/tool-targets.ts` | Resolve the exact review destination, send cards and final status, and match actions to the delivered card. |
| `src/bot-pool.ts`, `src/connector.ts` | Register card verbs, verify activities, acknowledge invokes, and expose the review tool. |
| `README.md`, `docs/deploy.md` | Document options, grants, delivery setup, and recovery. |

---

### Task 1: Make the existing creation paths configurable

**Files:** Create `src/provision-defaults.ts`; modify `src/options.ts`, `src/provision.ts`, `src/inbound.ts`; tests in `src/options.test.ts`, `src/inbound.test.ts`, `src/commands.test.ts`; document this independently usable option in `README.md`.

**Interfaces:** Produce `ProvisionedUserDefaults`, `resolveProvisionedUserDefaults(input: unknown): ProvisionedUserDefaults | undefined`, and `provisionedUserSettings(defaults?: ProvisionedUserDefaults): ProvisionedUserDefaults & { tools: Record<string, ToolPolicy> }`. `options.provisionedUserDefaults` stays `undefined` when omitted.

- [ ] **Write red tests.** Add these to the option tests; extend the existing personal, group, and channel auto-provision fixtures and the code-only `/pair` fixture to expect the same `create_user` payload with a configured template. Reuse their fixtures for an existing valid target and assert that with defaults configured the retry calls `pair` without `modify_user`. Include an explicit-target `/pair` assertion that neither user-management tool runs.

```ts
it('preserves explicit contact restrictions and scoped tool policies', () => {
  const provisionedUserDefaults = {
    contacts: [],
    tools: { communicate: { policy: 'auto' as const, scope: { to: { enum: ['helpdesk'] } } } },
  };
  expect(resolveOptions({ provisionedUserDefaults }).provisionedUserDefaults)
    .toEqual(provisionedUserDefaults);
});

it('rejects an unsupported provisioning field', () => {
  expect(() => resolveOptions({
    provisionedUserDefaults: { operator: true } as never,
  })).toThrow(/provisionedUserDefaults\.operator/);
});
```

- [ ] **Run red:** `npx vitest run src/options.test.ts src/inbound.test.ts src/commands.test.ts`. Expect new tests to fail on missing defaults or unexpected `modify_user`; existing baseline cases should still pass.
- [ ] **Implement.** Reject non-object templates and unknown template fields. Check list fields are arrays of non-empty strings without turning `[]` into `undefined`; check `workspaceRoot` is nonblank. Validate the `tools` map and each policy's basic shape (the strings `auto` and `requires_approval`, or an object with one of those `policy` values and an optional scope object). Leave registry-dependent and fine-grained scope validation to `create_user`. Construct maps with own keys only.

```ts
export interface ProvisionedUserDefaults {
  groups?: string[];
  contacts?: string[];
  contactGroups?: string[];
  workspaceRoot?: string;
  tools?: Record<string, ToolPolicy>;
}

const teamsUserTools: Record<string, ToolPolicy> = {
  communicate: 'auto',
  approval_response: 'auto',
  list_conversations: 'auto',
  get_conversation: 'auto',
  query_usage: 'auto',
  compact_conversation: 'auto',
};

export function provisionedUserSettings(defaults?: ProvisionedUserDefaults) {
  return { ...defaults, tools: { ...teamsUserTools, ...defaults?.tools } };
}
```

In `ensurePendingParticipant` and each auto-provision branch, keep the existing collision check, then use the following call selection. For the auto-provision functions, place the existing pairing and welcome code in the common continuation after provisioning; skipping refresh must still execute pairing. When no template is configured, preserve existing refresh precedence, `{ ...existing.tools, ...teamsUserTools }`.

```ts
// Within provisioning, after rejecting invalid existing targets:
const defaults = options.provisionedUserDefaults;
if (!existing) {
  provisioned = await ctx.callTool(options.provisionerId, 'create_user', {
    id, name, ...provisionedUserSettings(defaults),
  });
} else if (defaults === undefined) {
  provisioned = await ctx.callTool(options.provisionerId, 'modify_user', {
    id, tools: { ...existing.tools, ...provisionedUserSettings().tools },
  });
}
// When provisioned is undefined, go directly to the existing pairing step.
```

- [ ] **Run green:** repeat the focused test command and run `npm run typecheck`. In `README.md`, distinguish the template's `tools` map from the top-level Teams tool feature selector.
- [ ] **Commit:** `git add src/provision-defaults.ts src/options.ts src/provision.ts src/inbound.ts src/options.test.ts src/inbound.test.ts src/commands.test.ts README.md && git commit -m "feat(teams): configure newly provisioned users"`.

### Task 2: Persist account requests and recover provisioning

**Files:** Create `src/account-request-state.ts`, `src/account-requests.ts`, and `src/account-requests.test.ts`; modify `src/state.ts` and `src/state.test.ts`.

**Interfaces:** Produce `AccountRequest`, `AccountRequester`, `AccountReviewDecision`, `AccountRequests` (constructor dependencies below), `submit(requester: AccountRequester, input: { name: string; note?: string }): Promise<AccountRequest>`, `lookup(requester: AccountRequester): AccountRequest | undefined`, and `decide(requestId: string, reviewerId: string, decision: AccountReviewDecision): Promise<{ request: AccountRequest; changed: boolean }>`. These APIs do not send Teams messages. Later tasks bind card origins and delivery to this service.

- [ ] **Write red tests.** Write an old v3 fixture without `accountRequests`; load it, assert the existing maps survived and `accountRequests` is empty. Use a `Map`-backed collective that actually records users on successful `create_user` and attaches the Teams identity on successful `pair`, plus a store mock that captures `structuredClone(state)` per save. Simulate a restart by initializing the service with the last captured snapshot:

```ts
it('resumes only pairing after a partial creation', async () => {
  const request = await service.submit(requester, { name: 'Taylor' });
  fakePair.mockResolvedValueOnce({ status: 'error', error: 'scope' });
  await expect(service.decide(request.id, 'reviewer', {
    action: 'approve', name: 'Taylor', settings: { contacts: [] },
  })).rejects.toThrow(/pair/i);
  const restarted = buildServiceFromLastSave();
  await expect(restarted.decide(request.id, 'reviewer', {
    action: 'approve', name: 'Ignored on retry', settings: {},
  })).resolves.toMatchObject({ request: { status: 'approved' }, changed: true });
  expect(fakeCreate).toHaveBeenCalledTimes(1);
  expect(fakePair).toHaveBeenCalledTimes(2);
});
```

Add fixtures for duplicate submissions across apps, same sender in a different tenant, two simultaneous decisions, decline without core calls, failure saving the reservation before create, throw after create writes to the collective, expired pending/final requests, partial creation older than seven days, and an identity paired by another path. Check the create/pair caller and target in spies.

- [ ] **Run red:** `npx vitest run src/state.test.ts src/account-requests.test.ts`. Expect the new module/field or transition behavior to be missing.
- [ ] **Implement the record and migration.** Keep version 3 with a backward-compatible optional field in the on-disk v3 check. Normalize absent maps in old v3; initialize the map in both migrations and `emptyState`. Validate each loaded request's required fields and status before use; drop malformed new entries without dropping unrelated state. Use ISO timestamps and `Date.now` injected as `now` for age tests.

```ts
export interface AccountRequester {
  appId: string;
  tenantId: string;
  externalId: string;
  conversationId: string;
}

export type AccountReviewDecision =
  | { action: 'approve'; name: string; settings: ProvisionedUserDefaults }
  | { action: 'decline'; reason?: string };

export interface AccountRequest {
  id: string;
  requester: AccountRequester;
  name: string;
  note?: string;
  createdAt: string;
  resolvedAt?: string;
  status: 'pending' | 'creating' | 'created' | 'approved' | 'declined' | 'already-paired';
  creation?: { id: string; name: string; settings: ProvisionedUserDefaults };
  declineReason?: string;
}

const retentionMs = 7 * 24 * 60 * 60 * 1000;
```

Keep `AccountRequester`, `AccountRequest`, and retention helpers in `account-request-state.ts`; put the decision type and service in `account-requests.ts`. Construct the service with `{ state: TeamsState, store: Pick<StateStore, 'save'>, collective: CollectiveLike, ctx: ConnectorContext, now?: () => number }`. Use an instance-scoped `SerialQueue` and a JSON tuple key of `[tenantId, externalId]` for submission and decision; re-read the record and membership under the lock. Use the same lock for delivery in Task 4. `SerialQueue.run` takes `Promise<void>` callbacks: capture the typed return in the locked callback and return it after `run` completes. Implement `lookup` with the same tenant/identity key and expiry rules; DM card handlers must also check the original route before showing private request details. Prune expired entries on writes and ignore them on lookup. Use `randomUUID()` for request IDs.

- [ ] **Implement decision transitions.** Persist a replacement record for each transition, restore the prior map entry on a failed save, and do not call the next external operation if the save failed. For a new approval, check the Teams identity is unowned, reserve an unused `teams-request-${request.id}` ID, store the exact validated creation settings, and persist `creating` before the call:

```ts
const { result } = await ctx.callTool(reviewerId, 'create_user', {
  id: creation.id, name: creation.name, ...creation.settings,
}, { conversationId: '' });
```

On a definite denial or validation failure with no created participant, restore `pending` so a reviewer can correct the inputs. After a thrown or otherwise uncertain result, keep the reservation and reconcile the collective on the next decision. If a `creating` target exists, accept only an active user with the reserved name and compatible identities (no identities, or the exact captured Teams identity); a mismatch stops with an operator-facing error. Persist `created` before pairing and recheck current identity ownership. Decline can terminate an unstarted pending request only. For pairing:

```ts
await ctx.callTool(reviewerId, 'pair', {
  participantId: creation.id,
  connector: 'teams',
  externalId: request.requester.externalId,
}, { conversationId: '' });
```

Persist `approved` after success, or reconcile `approved` if the owner is already the reserved participant after a retry. Leave `created` on a rejected pairing. If the identity belongs elsewhere, persist `already-paired`, log the request ID and any reserved participant ID for operator follow-up, and never alter the other link. Return `changed: true` only from the decision that persists a final outcome; a replay returns the stored outcome with `changed: false`. Derive the full settings map in the card layer; the lifecycle must not re-merge connector defaults over reviewer edits.

- [ ] **Run green:** `npx vitest run src/state.test.ts src/account-requests.test.ts && npm run typecheck`.
- [ ] **Commit:** `git add src/account-request-state.ts src/account-requests.ts src/account-requests.test.ts src/state.ts src/state.test.ts && git commit -m "feat(teams): persist account requests and resume pairing"`.

### Task 3: Build and validate the Adaptive Card forms

**Files:** Create `src/account-request-cards.ts` and `src/account-request-cards.test.ts`; modify `src/options.ts` and `src/options.test.ts`.

**Interfaces:** Produce `options.accountRequests?: { reviewDestinationParticipantId: string }`, `accountRequestCard(suggestedName: string, code: string): IAdaptiveCard`, `accountReviewCard(request: AccountRequest, settings: ProvisionedUserDefaults, message?: string): IAdaptiveCard`, `accountRequestStatusCard(message: string, retryDelivery?: boolean): IAdaptiveCard`, `readAccountRequestInput(data: unknown): { name: string; note?: string }`, and `readAccountReviewDecision(data: unknown): AccountReviewDecision` (validation failures throw).

- [ ] **Write red tests.** Assert action verbs and input IDs, JSON field values, request ID in review action data, and lack of identity/route in action data. Add malformed JSON, `[]`, blank, oversized, unknown policy, and decline-with-invalid-approval-fields tests. Add option tests for omitted/trimmed destination and blank or non-object configuration.

```ts
it('keeps an empty contact list and uses the edited tool map verbatim', () => {
  expect(readAccountReviewDecision({
    action: 'approve', name: ' Taylor ', contacts: '[]', tools: '{}',
  })).toEqual({ action: 'approve', name: 'Taylor', settings: { contacts: [], tools: {} } });
});

it('does not parse approval inputs when declining', () => {
  expect(readAccountReviewDecision({
    action: 'decline', reason: ' Duplicate ', tools: '{invalid',
  })).toEqual({ action: 'decline', reason: 'Duplicate' });
});
```

- [ ] **Run red:** `npx vitest run src/account-request-cards.test.ts src/options.test.ts`. Expect the forms, parsing, or option resolution to be missing.
- [ ] **Implement.** Use the existing 1.4+ card shape and `Action.Execute`. Trim string inputs server-side as well as limiting UI fields. Use limits of 120 characters for name, 500 for note or reason, and 1024 for workspace root. Bound JSON strings by the connector's card payload limit at the handler, parse them as strings into arrays/objects, then pass an allowlisted object through `resolveProvisionedUserDefaults`. Blank optional arrays/root are omitted. The `tools` field is prefilled with the merged map from Task 1; blank or `{}` means no connector-level grants. Reject malformed input without echoing raw JSON. The request card includes the existing `/pair` fallback, explains shared visibility of name and note, and carries no authoritative requester or target identifiers. Render requester-provided text in a way that does not turn user-supplied Markdown into trusted links or card actions.

```ts
const reviewActions = [
  { type: 'Action.Execute', title: 'Approve', verb: 'account-review',
    data: { requestId: request.id, action: 'approve' } },
  { type: 'Action.Execute', title: 'Decline', verb: 'account-review',
    data: { requestId: request.id, action: 'decline' } },
] satisfies NonNullable<IAdaptiveCard['actions']>;
```

Use `account-request` for submit and `account-request-retry` for retry delivery. Status cards are read-only except for the retry button on a delivery failure. Validate `accountRequests` as an object containing a nonblank `reviewDestinationParticipantId` and reject unknown keys. Resolve incompatible policy by leaving the feature inactive unless `unknownUserPolicy === 'pairing'`.

- [ ] **Run green:** `npx vitest run src/account-request-cards.test.ts src/options.test.ts && npm run typecheck`.
- [ ] **Commit:** `git add src/account-request-cards.ts src/account-request-cards.test.ts src/options.ts src/options.test.ts && git commit -m "feat(teams): build account request and review forms"`.

### Task 4: Deliver review cards to exact destinations

**Files:** Create `src/account-request-delivery.ts` and `src/account-request-delivery.test.ts`; modify `src/account-request-state.ts`, `src/account-requests.ts`, `src/tool-targets.ts`, and `src/tool-targets.test.ts`.

**Interfaces:** Add optional `AccountRequest.reviewDelivery`, `AccountRequests.deliverReview(requestId: string, send: (request: AccountRequest) => Promise<AccountReviewDelivery>): Promise<AccountRequest>`, `sendAccountReview(deps: TeamsToolDeps, request: AccountRequest): Promise<AccountReviewDelivery>`, and `matchesAccountReview(delivery: AccountReviewDelivery, bot: BotEntry, activity: TeamsActivity): boolean`. Use `TeamsAppLike` and existing target lookup rather than routing the card through a participant turn.

- [ ] **Write red tests.** Use the target fixtures for personal, group, and standard channel participants. Expect a group-disabled route, channel-disabled route, and fallback participant to fail without sending. For the personal destination with no stored route, assert `conversations.create` uses the bot's tenant. Assert exact channel posting destination and result validation. Verify a changed `replyToId`, wrong thread or chat, wrong app, wrong tenant, and a private/shared channel never match. Extend lifecycle tests with two simultaneous `deliverReview` calls and a failed send followed by retry: require one send after success and unchanged request ID after failure.

```ts
await expect(service.deliverReview(request.id, sendReview))
  .rejects.toThrow('not installed');
await expect(service.deliverReview(request.id, sendReview))
  .resolves.toMatchObject({ id: request.id, reviewDelivery: delivery });
await service.deliverReview(request.id, sendReview);
expect(sendReview).toHaveBeenCalledTimes(2);
```

- [ ] **Run red:** `npx vitest run src/account-request-delivery.test.ts src/account-requests.test.ts src/tool-targets.test.ts`.
- [ ] **Implement.** Add an optional strict route parameter to `resolveConversationTarget`, e.g. `exact?: { tenantId: string }`. In exact mode require an active target with a real Teams identity, respect group/channel toggles, validate any existing route's conversation type/identity and tenant (when recorded), disallow fallback lookup, and use `exact.tenantId` for cold personal sends. Leave legacy behavior for existing callers. For channels, reuse the `teams-channel` participant path and `threadConversationId`; record both the root posting target and the thread/update route derived from the returned activity ID.

```ts
export interface AccountReviewDelivery {
  appId: string;
  tenantId: string;
  conversationType: ConversationType;
  conversationId: string;
  activityId: string;
  channelId?: string;
  threadId?: string;
}
```

Resolve the bot by `request.requester.appId`, check its tenant on the request path, resolve the configured destination in exact mode, build and size-check the card via `Buffer.byteLength(JSON.stringify(card), 'utf8')`, and send `new MessageActivityInput().addCard('adaptive', card)`. Treat a send without a returned activity ID as unconfirmed so the card is not actionable. `deliverReview` uses the same tenant/identity lock as decisions and only sends a pending request without a recorded delivery. Persist the receipt; if saving it fails, acknowledge a delivery failure without making that unrecorded card actionable. Retry can post a replacement. `matchesAccountReview` checks app and tenant, exact DM/group conversation and `replyToId`, or the standard channel ID, thread, and root card activity ID for a channel. Use the SDK top-level channel ID and reply-chain fixtures, not string splitting in the handler.

```ts
const target = await resolveConversationTarget(deps, request.requester.appId, app, {
  participantId: destinationId,
  exact: { tenantId: request.requester.tenantId },
});
if (!target.ok) throw new Error(target.error);
const sent = await app.send(target.value.conversationId,
  new MessageActivityInput().addCard('adaptive', card));
if (!sent.id) throw new Error('Teams did not return a review card activity ID');
```

- [ ] **Run green:** `npx vitest run src/account-request-delivery.test.ts src/account-requests.test.ts src/tool-targets.test.ts && npm run typecheck`.
- [ ] **Commit:** `git add src/account-request-delivery.ts src/account-request-delivery.test.ts src/account-request-state.ts src/account-requests.ts src/account-requests.test.ts src/tool-targets.ts src/tool-targets.test.ts && git commit -m "feat(teams): deliver account reviews to configured destinations"`.

### Task 5: Connect Teams invokes to AuthEngine and show results

**Files:** Modify `src/bot-pool.ts`, `src/connector.ts`, and `src/inbound.ts`; create `src/account-request-actions.ts`; tests in `src/connector.test.ts`, `src/bot-pool.test.ts`, and `src/inbound.test.ts`.

**Interfaces:** Add optional `InboundDeps.accountRequestPrompt` with signature `(requester: AccountRequester, suggestedName: string, code: string) => IAdaptiveCard`. `buildAccountRequestActions` owns the request service for the connector lifetime and exposes `prompt`, `onSubmit`, `onRetryDelivery`, `onReview`, and `reviewTool`. Each invoke handler takes `(bot: BotEntry, context: TeamsContextLike): Promise<CardInvokeResponse>`. Inject `{ ctx, state, store, pool, options, collective }` from connector startup.

- [ ] **Write red tests.** In inbound fixtures compare pairing with and without the option; check resolved DMs, group and channel onboarding, and `auto-provision` do not invoke the request prompt. In connector fixtures capture the registered tool and dispatch the real tool from the `callTool` double only for a permitted caller; simulate an AuthEngine denial by returning an error without invoking the tool. Test denial of both actions, no connector reviewer allowlist, an authorized reviewer in each destination, denial of `create_user` or `pair`, click from an unpaired or retired actor, direct generic tool execution without the internal invocation, expired/wrong-route card, and early acknowledgment with a deferred core call.

```ts
// In the approve/decline denial parameterized connector test:
expect(callTool).toHaveBeenCalledWith(
  'reviewer', 'teams__review_account_request',
  expect.objectContaining({ requestId, action }), { conversationId: '' },
);
expect(callTool.mock.calls.map((call) => call[1])).not.toContain('create_user');
expect(callTool.mock.calls.map((call) => call[1])).not.toContain('pair');
expect(state.accountRequests[requestId].status).toBe('pending');
```

Add a follow-up DM failure fixture that leaves the final decision persisted and a subsequent DM can show it. Add a shared group/channel failure fixture asserting requester-specific core errors and form inputs are not posted in a public follow-up.

- [ ] **Run red:** `npx vitest run src/inbound.test.ts src/connector.test.ts src/bot-pool.test.ts`.
- [ ] **Wire submission.** Register `card.action.account-request`, `card.action.account-request-retry`, and `card.action.account-review` using BotPool's existing registration pattern. When the feature is inactive, handlers return a short disabled result and no tool is registered. For the eligible pairing DM, persist the existing code then render the form via `accountRequestPrompt`; preserve the code-only text as the send fallback. Consult request status before showing a new form; for a recently resolved requester who now resolves as registered, show recoverable status on a stale card action or explicit retry, then leave ordinary chat behavior intact. For submit/retry validate the bot tenant, personal conversation, sender identity, and original DM on any existing request. Source `AccountRequester` only from the verified activity. For a duplicate across bots, return only generic pending status; delivery stays attached to the original bot and the original DM. Acknowledge the invoke promptly before calling the Teams API; report success only after the send and receipt save.
- [ ] **Wire review and authorization.** The review handler verifies tenant, supported conversation type, request state and `matchesAccountReview` before dispatch, and resolves the human with `findTeamsActor` plus `participant.type === 'user'`. Parse the action and reconstruct tool args. Register the review tool independently of the generic `options.tools` selector. Declare string `requestId` and `action` in its tool schema so policies can scope them. Keep the tool callable only for verified card invokes: `callTool` and `ToolRegistry.execute` forward the same argument object by reference (`repos/legion/packages/runtime/src/LegionProcess.ts`, `repos/legion/packages/core/src/tools/ToolRegistry.ts`); the handler stamps that exact object in a private `WeakMap` with the verified actor and normalized decision. The tool retrieves and consumes that entry before invoking the service. This is a card-origin check, not a substitute for AuthEngine.

```ts
const args = { requestId: request.id, action: decision.action };
verifiedInvocations.set(args, { reviewerId: participant.id, decision });
try {
  return await ctx.callTool(participant.id, 'teams__review_account_request', args, {
    conversationId: '',
  });
} finally {
  verifiedInvocations.delete(args);
}
```

In `reviewTool.execute`, deny unless `args` is that object and `context.participant.id` matches its verified actor, then call `service.decide`. Do not run review logic as a bot or after an AuthEngine denial. The service itself checks request state under its lock; recheck the receipt in the handler after reloading the request, and keep a recorded receipt immutable.

- [ ] **Wire results.** Use the existing invoke acknowledgment and delayed card update pattern (see `onToolAction` and `ACK_SETTLE_MS`). For a rejected click prefer a private invoke response when detectable before dispatch. A post-dispatch AuthEngine/validation failure must keep the review card actionable and avoid publishing internal policy errors or submitted values to a shared room. Render updates from current durable state so an older failed attempt cannot restore a form after a later successful decision; serialize updates for each review activity if necessary. Only `changed: true` from the saved decision triggers a requester DM. Update the recorded card to a final read-only status; if updating fails, log separately and send a safe follow-up with no editable inputs. Notify the original DM using its recorded app and conversation, never via the configured review destination. A failed notification leaves the result available in the original DM. For `created` state, render a retry-pairing button with `{ requestId, action: 'approve' }`; after verifying its origin, construct the approval decision from the saved `creation` fields instead of parsing editable inputs.
- [ ] **Run green:** `npx vitest run src/inbound.test.ts src/connector.test.ts src/bot-pool.test.ts src/account-requests.test.ts && npm run typecheck`.
- [ ] **Commit:** `git add src/bot-pool.ts src/connector.ts src/inbound.ts src/account-request-actions.ts src/account-requests.ts src/inbound.test.ts src/bot-pool.test.ts src/connector.test.ts src/account-requests.test.ts && git commit -m "feat(teams): request and review Legion accounts from cards"`.

### Task 6: Document deployment and verify the complete flow

**Files:** Modify `README.md` and `docs/deploy.md`.

- [ ] **Document exact configuration and grants.** Add this option example next to the template example:

```json
{
  "unknownUserPolicy": "pairing",
  "accountRequests": { "reviewDestinationParticipantId": "teams-onboarding" }
}
```

Add a sample reviewer tool policy, explaining that this is a participant policy map, not part of connector options:

```json
{
  "tools": {
    "teams__review_account_request": "auto",
    "create_user": "auto",
    "pair": "auto"
  }
}
```

Explain that Decline needs only the review tool, policies may be scoped, a shared destination makes the request visible to members, and the origin bot must be installed or present to post there. Document how the requester retries delivery, how a reviewer retries pairing after creation, and how an operator reconciles a competing manual link or a saved partial creation. Document that both `/pair` forms remain available and explain the differing caller rules between legacy paths and card review.

- [ ] **Run full local verification:** `npm run typecheck && npm test && npm run build && git diff --check`. Confirm the expanded test count and identify existing live/integration skips. Check `git status --short` and stage only intended files.
- [ ] **Verify in an authorized Teams tenant if available.** From an unpaired test user DM, submit a request and test one destination at a time: paired DM, group chat with the bot present, and standard channel with the bot installed in its team. In each destination use a paired reviewer with the sample grants to review the prefilled form and inspect the persisted Legion settings and Teams link. Exercise a decline, an unauthorized click, an unavailable destination and retry, and a partially completed approval by removing and restoring the paired reviewer's `pair` grant. Verify the original DM gets the correct outcome and the shared card loses its inputs after decision. Record any checks unavailable without live tenant access rather than treating the SDK mocks as live delivery proof.
- [ ] **Commit:** `git add README.md docs/deploy.md && git commit -m "docs(teams): explain account requests and review setup"`.
