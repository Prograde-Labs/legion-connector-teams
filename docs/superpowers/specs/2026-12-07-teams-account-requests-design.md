# Teams account requests and provisioning defaults

## Scope

Let operators configure the starting settings for new Legion users created by
the Teams connector. Optionally, let an unregistered person request an account
from a Teams DM and let a reviewer edit the settings, approve, or decline from
an Adaptive Card. No pairing code needs to change hands in this flow.

Current `main` supports `/pair <code>` (create and link),
`/pair <code> <participant-id>` (link an existing participant), and proactive
delivery to people, groups, and standard Teams channels. Keep these paths and
reuse existing Teams destination routing. Group and channel onboarding stays
on the existing paths; only personal DMs offer the new request form.

## Connector configuration

```json
{
  "unknownUserPolicy": "pairing",
  "provisionedUserDefaults": {
    "groups": ["teams-users"],
    "contacts": ["helpdesk"],
    "contactGroups": ["assistants"],
    "workspaceRoot": "teams",
    "tools": {
      "communicate": "auto",
      "compact_conversation": "requires_approval"
    }
  },
  "accountRequests": {
    "reviewDestinationParticipantId": "teams-onboarding"
  }
}
```

- `provisionedUserDefaults` is optional. Accept `groups`, `contacts`,
  `contactGroups`, `workspaceRoot`, and `tools` as supported by `create_user`.
  Preserve the difference between an omitted contact list and an explicit empty
  list. Validate configuration shape when loading options and retain Legion's
  validation of tool names, contact IDs, and workspace roots when creating a user.
  Identity, participant ID, user type, and operator status are outside the template.
- Apply defaults on first creation by `auto-provision`, code-only `/pair`, and
  account requests. Merge configured tool policies by name over the connector's
  existing six grants; Legion adds its own subscription defaults. Linking an
  existing participant does not apply the template. In a configured provisioning
  flow, reusing an existing participant after an interrupted pairing must not
  overwrite its stored settings. Omission of the template preserves the existing
  provisioning behavior.
- `accountRequests` is optional and affects the `pairing` policy only. An
  unregistered sender in a personal chat sees a request card, with the existing
  code flow available as a fallback for linking an existing account. Without
  `accountRequests`, the connector continues sending the current code prompt.
  Existing valid pairing codes remain redeemable through both `/pair` forms.
- `reviewDestinationParticipantId` is a single Legion participant with a `teams`,
  `teams-group`, or `teams-channel` identity. Use the requesting bot and the
  exact configured destination, never a fallback chat. Group and channel
  destinations respect the existing connector options. The bot needs access to
  the target chat or installation in the target team; channel delivery starts
  a top-level post using the connector's standard-channel support.

## Request and review cards

1. The DM card takes a suggested display name (prefilled from Teams) and an
   optional note. It tells the requester that those details will be visible in
   the configured review destination. The authenticated Teams activity
   supplies the requester identity and original DM route. Card data cannot
   select either one.
2. On submission, persist the request before attempting delivery. A repeat
   submission returns the same pending status. If the review card could not
   be delivered, the requester can retry delivery of that request in the DM.
   Show delivery failure honestly without returning internal routing details.
3. The review card shows the suggested name and note. It prefills the editable
   name, group tags, contacts, contact groups, workspace root, and connector
   tool-policy map from the request and the configured defaults. Array fields
   accept JSON arrays and the tool-policy field accepts a JSON object so
   existing scoped policies can be represented without losing structure.
   Blank optional fields are omitted; `[]` explicitly clears a list. The
   displayed tool map is the full connector grant for this request; reviewer
   edits replace that map and Legion still adds its subscription defaults.
   Validate the edited settings server-side. Decline takes an optional reason
   and ignores provisioning fields. A validation or policy failure leaves the
   request available for a permitted reviewer to retry.
4. Use the existing Adaptive Card invoke patterns: acknowledge promptly and
   update the review card with the actual outcome. Final cards display the
   decision without editable provisioning inputs. Notify the requester in
   the original DM after a final decision; a failed notification does not
   undo that decision. A later interaction in the same DM can recover the
   recorded result.

## Authorization

The destination controls where the review card is posted. AuthEngine and
normal Legion tool policies control who can decide, with no connector-level
reviewer allowlist. A Teams review click must resolve to a real paired Legion
user. Validate the bot, tenant, and recorded review conversation (including the
channel post or thread) before acting on a card. Do not authorize a click as the
group, channel, fallback user, or bot owner.

Register `teams__review_account_request` when the feature is enabled. Invoke it
as the clicking user through `ConnectorContext.callTool` for both Approve and
Decline. Approval calls `create_user` and `pair` as that same user, with the
validated settings and the identity captured at submission. This flow does not
use `provisionerId` or `pairingParticipantId` as an authorization override. The
current connector call path requires a directly authorized policy (`auto`,
optionally scoped), so `requires_approval` or a missing grant does not execute
the action from Teams. The two code flows and auto-provisioning retain their
current callers and authorization.

## Persistence and recovery

- Extend connector state compatibly; old files load with no account requests.
  Key requests by opaque ID and keep at most one open request per tenant and
  Teams identity across bots. Store the originating bot and DM, delivery
  record, state and timestamps, and, once creation starts, the reserved
  participant ID. Replayed clicks against closed or expired requests cannot
  start provisioning or repeat a decision.
- Serialize decisions and delivery retries for a request. Persist the
  reserved ID before calling `create_user` and record creation before calling
  `pair`. Reserve an unused ID generated from the request rather than from
  reviewer input. If the connector restarts between creation and recording
  its result, reconcile the reserved ID with the collective; an unexpected
  participant or identity conflict requires operator attention. Never choose
  a different target silently on retry.
- Once creation succeeds, approval retries only the pairing step with the
  saved target. A concurrent Decline cannot override a successful creation or
  final decision. If pairing already succeeded for that target, reconcile it
  as success. If another path paired the Teams identity to another account,
  do not replace that link; record that the requester is already paired and
  surface any partial creation to the operator.
- Expire untouched pending requests after seven days, and retain final outcomes
  for seven days for status recovery and replay handling. A request that
  already created an account stays recoverable until pairing succeeds or an
  operator resolves the partial creation. Notification and card-update
  failures are logged independently of the account decision.

## Verification

- Exercise omitted and configured templates, scoped tool policies, explicit
  empty contact lists, and first creation through auto-provisioning, code-only
  `/pair`, and the card flow. Cover code redemption for an existing participant.
- Test exact routing to a paired user, group, and standard channel; blocked
  destinations; failed delivery and retry; and actions from the wrong tenant,
  bot, chat, thread, or an unpaired sender.
- Verify AuthEngine denial on both decisions and on either core tool, including
  scoped grants. Cover duplicate and concurrent actions, state reload,
  interrupted creation or pairing, and notification failure.
- Run connector typecheck and tests. In a Teams tenant with the bot installed,
  exercise a request and review in each destination type to verify live delivery
  and Adaptive Card updates.
