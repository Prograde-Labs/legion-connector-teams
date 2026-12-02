# Teams Channels Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Treat each Microsoft Teams standard channel as one Legion `user` participant (`teams-channel` identity), with one Legion conversation per channel thread, mention-only inbound delivery, a configurable reply hint, top-level proactive posts, thread-mapped replies, and full parity for commands, approvals, cards, tools, and provisioning.

**Architecture:** Add a `channel` branch to the existing connector alongside the personal and group-chat paths. A channel resolves by `channelData.channel.id` under a `teams-channel` identity. Each thread is keyed by the channel ID plus the thread root message ID (`channelData.replyChain.id`), stored as an opaque Teams thread conversation ID. Inbound turns require a bot @mention because the connector does not request RSC. Replies go into the originating thread through the Teams SDK's `context.send`, which already places channel responses in the reply chain. No Legion core changes are required.

**Tech Stack:** TypeScript ESM/NodeNext, Node 22, `@microsoft/teams.apps` 2.2.1, `@microsoft/teams.api` 2.2.1, `@microsoft/teams.cards` 2.2.1, Express 5, Vitest.

**Spec:** `docs/specs/2026-12-02-teams-channels-design.md`

## Global Constraints

- Node **22.x** (`node --version`). Legion's Docker image is `node:22-slim`.
- Teams SDK packages pinned to **2.2.1** (`apps`, `api`, `cards`).
- Connector name `teams`; personal identity connector `teams`; group identity connector `teams-group`; channel identity connector `teams-channel`; bot identity connector `teams-bot`.
- Standard channels only. Private and shared channels are rejected with `Only standard channels are supported.`
- No RSC. The connector only receives messages that @mention the bot. A configurable reply hint tells users that follow-ups need an @mention.
- A channel is **one** Legion participant. Each channel thread is a separate Legion conversation. Do not create per-human participants.
- Channel thread key: `<appId>:<participantId>:<threadConversationId>`, where `threadConversationId` is the channel conversation ID plus `;messageid=<root>` when the inbound activity does not already carry `;messageid=`.
- Existing personal-chat and group-chat behavior, state keys, approvals, rejection reasons, and typing behavior must remain intact.
- State schema is **v3**; channel fields are optional and need no migration.
- No secrets in git. Bot credentials live only in the Legion SecretStore under `teams-bot/<appId>`.
- Every task ends with its tests passing and a commit.
- Connector test command: `npm test` (Vitest). Single file: `npx vitest run src/<file>.test.ts`.
- Typecheck: `npm run typecheck`. Build: `npm run build`.
- Work in `threads/2026-12-02-teams-channels/legion-connector-teams` on `feat/teams-channels`; commit after each task.

## File Structure

**Modified**
- `src/options.ts` — `channels`, `channelReplyHint`, validation.
- `src/state.ts` — `'channel'` conversation type and optional channel metadata.
- `src/identity.ts` — channel resolution, channel provisioning IDs, channel branch in `resolveChatParticipant`.
- `src/commands.ts` — channel-scoped commands, `/whoami`, `/help`, `/pair` label and caller.
- `src/communicate.ts` — final-text reply hint suffix.
- `src/inbound.ts` — channel branch, mention filter, thread key, channel record, channel provisioning, reply hint.
- `src/connector.ts` — channel queue key, supported-types helper, channel approval/tool/switch actions, `canDeliver`.
- `src/outbound.ts` — `teams-channel` routing and top-level channel records.
- `src/tool-targets.ts` — channel participant targeting.
- `src/tools.ts` — `channel` list filter and channel metadata.
- `scripts/provision-teams-bot.mjs` — manifest `team` scope and version `1.2.0`.
- `README.md`, `docs/deploy.md` — channel documentation.
- Existing tests beside each module.

**Created**
- `src/reply-hint.ts` — `{bot}` expansion for the channel hint.
- `src/supported-types.ts` — enabled-conversation-type rejection text.
- `src/reply-hint.test.ts`, `src/supported-types.test.ts`, `src/provision-script.test.ts`.

---

### Task 0: Workspace setup and baseline

**Files:** none (environment only).

- [ ] **Step 1: Link the Legion sibling if the thread worktree lacks it**

```bash
cd /home/chris/workspace/threads/2026-12-02-teams-channels
ln -s /home/chris/workspace/repos/legion legion
cd legion-connector-teams
npm ci
```

- [ ] **Step 2: Verify the baseline suite and typecheck**

```bash
npm test
npm run typecheck
```

Expected: PASS. Do not start implementation if the baseline is red.

- [ ] **Step 3: Confirm the branch**

```bash
git status -sb
```

Expected: `## feat/teams-channels...github/main`.

---

### Task 1: Channel options, reply hint, and supported-types text

**Files:**
- Modify: `src/options.ts`
- Create: `src/reply-hint.ts`
- Create: `src/supported-types.ts`
- Test: `src/options.test.ts`, `src/reply-hint.test.ts`, `src/supported-types.test.ts`

**Interfaces:**
- Consumes: nothing from earlier tasks.
- Produces:
  - `TeamsConnectorOptions.channels?: boolean`
  - `TeamsConnectorOptions.channelReplyHint?: string | null`
  - `ResolvedOptions.channels: boolean`
  - `ResolvedOptions.channelReplyHint: string | null`
  - `resolveReplyHint(template: string | null, botName: string): string | undefined`
  - `unsupportedChatText(options: Pick<ResolvedOptions, 'groupChats' | 'channels'>): string`

- [ ] **Step 1: Write the failing reply-hint tests**

Create `src/reply-hint.test.ts`:

```ts
import { describe, expect, it } from 'vitest';
import { resolveReplyHint } from './reply-hint.js';

describe('resolveReplyHint', () => {
  it('expands the bot placeholder', () => {
    expect(resolveReplyHint('Reply with @{bot} to continue this thread.', 'Legion'))
      .toBe('Reply with @Legion to continue this thread.');
  });

  it('keeps a template without the placeholder', () => {
    expect(resolveReplyHint('Reply in this thread.', 'Legion')).toBe('Reply in this thread.');
  });

  it('disables the hint with null', () => {
    expect(resolveReplyHint(null, 'Legion')).toBeUndefined();
  });

  it('treats a blank template as disabled', () => {
    expect(resolveReplyHint('   ', 'Legion')).toBeUndefined();
  });
});
```

- [ ] **Step 2: Write the failing supported-types tests**

Create `src/supported-types.test.ts`:

```ts
import { describe, expect, it } from 'vitest';
import { unsupportedChatText } from './supported-types.js';

describe('unsupportedChatText', () => {
  it.each([
    [{ groupChats: true, channels: true }, 'Only personal chats, group chats, and channels are supported.'],
    [{ groupChats: true, channels: false }, 'Only personal chats and group chats are supported.'],
    [{ groupChats: false, channels: true }, 'Only personal chats and channels are supported.'],
    [{ groupChats: false, channels: false }, 'Only personal chats are supported.'],
  ] as const)('chooses the enabled-types message for %j', (options, expected) => {
    expect(unsupportedChatText(options)).toBe(expected);
  });
});
```

- [ ] **Step 3: Write the failing options tests**

Append to `src/options.test.ts`:

```ts
describe('resolveOptions channels', () => {
  it('enables channels by default with the default reply hint', () => {
    const options = resolveOptions({ stateDir: '/tmp/x' });
    expect(options.channels).toBe(true);
    expect(options.channelReplyHint).toBe('Reply with @{bot} to continue this thread.');
  });

  it('accepts a custom reply hint', () => {
    expect(resolveOptions({ stateDir: '/tmp/x', channelReplyHint: 'Ping @{bot} to continue.' }).channelReplyHint)
      .toBe('Ping @{bot} to continue.');
  });

  it('accepts null to disable the reply hint', () => {
    expect(resolveOptions({ stateDir: '/tmp/x', channelReplyHint: null }).channelReplyHint).toBeNull();
  });

  it('can disable channels', () => {
    expect(resolveOptions({ stateDir: '/tmp/x', channels: false }).channels).toBe(false);
  });

  it('rejects a blank or non-string reply hint', () => {
    expect(() => resolveOptions({ stateDir: '/tmp/x', channelReplyHint: '   ' }))
      .toThrow(/channelReplyHint/);
    expect(() => resolveOptions({ stateDir: '/tmp/x', channelReplyHint: 42 as never }))
      .toThrow(/channelReplyHint/);
  });

  it('rejects a non-boolean channels value', () => {
    expect(() => resolveOptions({ stateDir: '/tmp/x', channels: 'yes' as never }))
      .toThrow(/channels/);
  });
});
```

- [ ] **Step 4: Run the new tests to verify they fail**

Run: `npx vitest run src/reply-hint.test.ts src/supported-types.test.ts src/options.test.ts`
Expected: FAIL because the modules and options do not exist.

- [ ] **Step 5: Implement the reply hint**

Create `src/reply-hint.ts`:

```ts
export function resolveReplyHint(
  template: string | null,
  botName: string,
): string | undefined {
  if (template === null) return undefined;
  const hint = template.replaceAll('{bot}', botName).trim();
  return hint || undefined;
}
```

- [ ] **Step 6: Implement the supported-types text**

Create `src/supported-types.ts`:

```ts
import type { ResolvedOptions } from './options.js';

export function unsupportedChatText(
  options: Pick<ResolvedOptions, 'groupChats' | 'channels'>,
): string {
  if (options.groupChats && options.channels) {
    return 'Only personal chats, group chats, and channels are supported.';
  }
  if (options.groupChats) return 'Only personal chats and group chats are supported.';
  if (options.channels) return 'Only personal chats and channels are supported.';
  return 'Only personal chats are supported.';
}
```

- [ ] **Step 7: Add the options**

Modify `src/options.ts`. Add to `TeamsConnectorOptions`:

```ts
  channels?: boolean;
  channelReplyHint?: string | null;
```

Add to `ResolvedOptions`:

```ts
  channels: boolean;
  channelReplyHint: string | null;
```

In `resolveOptions`, before the `return`:

```ts
  if (options.channels !== undefined && typeof options.channels !== 'boolean') {
    throw new Error('channels must be a boolean');
  }
  const channelReplyHint = options.channelReplyHint === undefined
    ? 'Reply with @{bot} to continue this thread.'
    : options.channelReplyHint;
  if (channelReplyHint !== null && typeof channelReplyHint !== 'string') {
    throw new Error('channelReplyHint must be null or a string');
  }
  if (channelReplyHint !== null && !channelReplyHint.trim()) {
    throw new Error('channelReplyHint must be null or a non-empty string');
  }
```

Add to the returned object:

```ts
    channels: options.channels ?? true,
    channelReplyHint,
```

- [ ] **Step 8: Run the tests and typecheck**

Run: `npx vitest run src/reply-hint.test.ts src/supported-types.test.ts src/options.test.ts`
Expected: PASS.

Run: `npm run typecheck`
Expected: PASS.

- [ ] **Step 9: Commit**

```bash
git add src/options.ts src/reply-hint.ts src/supported-types.ts \
  src/options.test.ts src/reply-hint.test.ts src/supported-types.test.ts
git commit -m "feat(options): add channel options and reply hint"
```

---

### Task 2: Channel state fields

**Files:**
- Modify: `src/state.ts`
- Test: `src/state.test.ts`

**Interfaces:**
- Consumes: nothing from earlier tasks.
- Produces:
  - `ConversationType = 'personal' | 'groupChat' | 'channel'`
  - `ConversationRecord` gains optional `channelId`, `channelName`, `channelType`, `teamId`, `teamName`, `rootMessageId`

- [ ] **Step 1: Write the failing state tests**

Append to `src/state.test.ts` inside the existing `describe('StateStore', ...)` block:

```ts
  it('round-trips a channel conversation record', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'teams-state-'));
    const store = new StateStore(dir);
    const state = emptyState();
    state.conversations['app:team-general:19:channel@thread.tacv2;messageid=root'] = {
      conversationId: '19:channel@thread.tacv2;messageid=root',
      conversationType: 'channel',
      externalId: '19:channel@thread.tacv2',
      channelId: '19:channel@thread.tacv2',
      channelName: 'General',
      channelType: 'standard',
      teamId: 'team-1',
      teamName: 'Engineering',
      rootMessageId: 'root',
      tenantId: 'tenant-1',
      serviceUrl: 'https://smba.trafficmanager.net/teams/',
      updatedAt: '2026-12-02T00:00:00.000Z',
    };
    await store.save(state);
    await expect(store.load()).resolves.toEqual(state);
  });

  it('loads v3 state with channel records without migration', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'teams-state-'));
    const state = emptyState();
    state.conversations['app:team-general:19:channel@thread.tacv2'] = {
      conversationId: '19:channel@thread.tacv2',
      conversationType: 'channel',
      channelId: '19:channel@thread.tacv2',
      updatedAt: '2026-12-02T00:00:00.000Z',
    };
    await writeFile(join(dir, 'state.json'), JSON.stringify(state));
    await expect(new StateStore(dir).load()).resolves.toEqual(state);
  });
```

- [ ] **Step 2: Run the state tests to verify they fail**

Run: `npx vitest run src/state.test.ts`
Expected: FAIL because `'channel'` is not assignable to `ConversationType` and the channel fields are absent.

- [ ] **Step 3: Add the channel fields**

Modify `src/state.ts`:

```ts
export type ConversationType = 'personal' | 'groupChat' | 'channel';

export interface ConversationRecord {
  conversationId: string;
  conversationType: ConversationType;
  externalId?: string;
  name?: string;
  tenantId?: string;
  serviceUrl?: string;
  displayName?: string;
  channelId?: string;
  channelName?: string;
  channelType?: string;
  teamId?: string;
  teamName?: string;
  rootMessageId?: string;
  updatedAt: string;
}
```

Do not change `version`, `emptyState`, migration, or `isV3`.

- [ ] **Step 4: Run the state tests and typecheck**

Run: `npx vitest run src/state.test.ts`
Expected: PASS.

Run: `npm run typecheck`
Expected: PASS.

- [ ] **Step 5: Commit**

```bash
git add src/state.ts src/state.test.ts
git commit -m "feat(state): add channel conversation fields"
```

---

### Task 3: Channel identity and provisioning IDs

**Files:**
- Modify: `src/identity.ts`
- Test: `src/identity.test.ts`

**Interfaces:**
- Consumes: `rememberPendingPair`, `TeamsState`, `ResolvedOptions`.
- Produces:
  - `ResolvedChannel = { participantId: string; channelId: string }`
  - `ChannelIdentityOutcome` (resolved / pairing / reject / auto-provision / fallback)
  - `findChannelActor(collective, channelId)`
  - `resolveChannelIdentity(args): ChannelIdentityOutcome`
  - `provisionedChannelId(channelName: string | undefined, channelId: string): string`
  - `channelDisplayName(channelName: string | undefined, teamName: string | undefined, channelId: string): string`
  - `resolveChatParticipant` gains optional `isChannel?: boolean` and `channelId?: string`

- [ ] **Step 1: Write the failing channel identity tests**

Append to `src/identity.test.ts`:

```ts
import {
  channelDisplayName,
  findChannelActor,
  provisionedChannelId,
  resolveChannelIdentity,
} from './identity.js';

describe('channel identity', () => {
  const channelIdentity = (id: string, channelId: string) => ({
    id,
    name: 'General',
    type: 'user',
    tools: {},
    status: 'active',
    identities: [{ connector: 'teams-channel', externalId: channelId }],
  });

  const channelId = '19:channel@thread.tacv2';

  it('resolves a registered channel by channel id', () => {
    const outcome = resolveChannelIdentity({
      collective: collective([channelIdentity('team-general', channelId)]),
      state: emptyState(),
      appId: 'app',
      channelId,
      channelName: 'General',
      teamName: 'Engineering',
      options: options(),
    });
    expect(outcome).toEqual({
      kind: 'resolved',
      channel: { participantId: 'team-general', channelId },
    });
  });

  it('issues a channel pairing code for an unknown channel', () => {
    const state = emptyState();
    const outcome = resolveChannelIdentity({
      collective: collective([]),
      state,
      appId: 'app',
      channelId,
      options: options(),
    });
    expect(outcome.kind).toBe('pairing');
    expect(Object.values(state.pendingPairs)[0]).toMatchObject({
      appId: 'app',
      connector: 'teams-channel',
      externalId: channelId,
    });
  });

  it('returns auto-provision with the channel display name', () => {
    const outcome = resolveChannelIdentity({
      collective: collective([]),
      state: emptyState(),
      appId: 'app',
      channelId,
      channelName: 'General',
      teamName: 'Engineering',
      options: options({ unknownUserPolicy: 'auto-provision' }),
    });
    expect(outcome).toEqual({
      kind: 'auto-provision',
      externalId: channelId,
      name: '#General (Engineering)',
    });
  });

  it('rejects an unknown channel for the reject policy', () => {
    const outcome = resolveChannelIdentity({
      collective: collective([]),
      state: emptyState(),
      appId: 'app',
      channelId,
      options: options({ unknownUserPolicy: 'reject' }),
    });
    expect(outcome).toEqual({ kind: 'reject', externalId: channelId });
  });

  it('uses the fallback participant for an unknown channel', () => {
    const outcome = resolveChannelIdentity({
      collective: collective([
        { id: 'operator', name: 'Operator', type: 'user', tools: {}, status: 'active' },
      ]),
      state: emptyState(),
      appId: 'app',
      channelId,
      options: options({ unknownUserPolicy: 'fallback', fallbackUserId: 'operator' }),
    });
    expect(outcome).toEqual({
      kind: 'fallback',
      channel: { participantId: 'operator', channelId },
    });
  });

  it('treats a retired channel participant as unknown', () => {
    const outcome = resolveChannelIdentity({
      collective: collective([
        { ...channelIdentity('team-old', channelId), status: 'retired' },
      ]),
      state: emptyState(),
      appId: 'app',
      channelId,
      options: options({ unknownUserPolicy: 'reject' }),
    });
    expect(outcome.kind).toBe('reject');
  });

  it('builds stable, readable channel ids and names', () => {
    expect(provisionedChannelId('General', channelId))
      .toBe('teams-channel-general-crajtp');
    expect(provisionedChannelId(undefined, channelId))
      .toBe('teams-channel-channel-crajtp');
    expect(channelDisplayName('General', 'Engineering', channelId))
      .toBe('#General (Engineering)');
    expect(channelDisplayName('General', undefined, channelId)).toBe('#General');
    expect(channelDisplayName(undefined, undefined, channelId))
      .toBe('Teams channel crajtp');
  });

  it('finds a channel actor by channel id', () => {
    expect(findChannelActor(collective([channelIdentity('team-general', channelId)]), channelId)?.id)
      .toBe('team-general');
  });

  it('resolves a channel participant for switch actions', () => {
    expect(resolveChatParticipant({
      collective: collectiveOf([channelIdentity('team-general', channelId)]),
      appId: 'app',
      conversationId: '19:channel@thread.tacv2;messageid=root',
      channelId,
      isGroup: false,
      isChannel: true,
      options: options(),
    })).toEqual({
      participantId: 'team-general',
      key: 'app:team-general:19:channel@thread.tacv2;messageid=root',
    });
  });

  it('resolves a channel fallback for switch actions', () => {
    expect(resolveChatParticipant({
      collective: collectiveOf([
        { id: 'operator', name: 'Operator', type: 'user', status: 'active',
          identities: [{ connector: 'teams', externalId: 'aad-op' }] },
      ]),
      appId: 'app',
      conversationId: '19:channel@thread.tacv2;messageid=root',
      channelId,
      isGroup: false,
      isChannel: true,
      options: options({ unknownUserPolicy: 'fallback', fallbackUserId: 'operator' }),
    })).toEqual({
      participantId: 'operator',
      key: 'app:operator:19:channel@thread.tacv2;messageid=root',
    });
  });
});
```

- [ ] **Step 2: Run the identity tests to verify they fail**

Run: `npx vitest run src/identity.test.ts`
Expected: FAIL because the channel functions and `isChannel` argument do not exist.

- [ ] **Step 3: Implement channel identity**

Modify `src/identity.ts`. Add after the group functions:

```ts
export interface ResolvedChannel {
  participantId: string;
  channelId: string;
}

export type ChannelIdentityOutcome =
  | { kind: 'resolved'; channel: ResolvedChannel }
  | { kind: 'pairing'; externalId: string; code: string }
  | { kind: 'reject'; externalId: string }
  | { kind: 'auto-provision'; externalId: string; name?: string }
  | { kind: 'fallback'; channel: ResolvedChannel };

export function provisionedChannelId(
  channelName: string | undefined,
  channelId: string,
): string {
  const base = channelName?.trim() ? channelName : 'channel';
  return `teams-channel-${slug(base)}-${hash6(channelId)}`;
}

export function channelDisplayName(
  channelName: string | undefined,
  teamName: string | undefined,
  channelId: string,
): string {
  const channel = channelName?.trim();
  const team = teamName?.trim();
  if (channel && team) return `#${channel} (${team})`;
  if (channel) return `#${channel}`;
  return `Teams channel ${hash6(channelId)}`;
}

export function findChannelActor(collective: CollectiveLike, channelId: string) {
  const participant = collective.findByIdentity('teams-channel', channelId);
  return participant?.status === 'retired' ? undefined : participant;
}

export function resolveChannelIdentity(args: {
  collective: CollectiveLike;
  state: TeamsState;
  appId: string;
  channelId: string;
  channelName?: string;
  teamName?: string;
  options: ResolvedOptions;
  now?: number;
}): ChannelIdentityOutcome {
  const { collective, state, appId, channelId, channelName, teamName, options, now } = args;

  const found = findChannelActor(collective, channelId);
  if (found) {
    return { kind: 'resolved', channel: { participantId: found.id, channelId } };
  }

  if (options.unknownUserPolicy === 'fallback' && options.fallbackUserId) {
    const fallback = collective.get(options.fallbackUserId);
    if (fallback && (fallback.status ?? 'active') !== 'retired') {
      return { kind: 'fallback', channel: { participantId: fallback.id, channelId } };
    }
    return { kind: 'reject', externalId: channelId };
  }

  switch (options.unknownUserPolicy) {
    case 'pairing':
      return {
        kind: 'pairing',
        externalId: channelId,
        code: rememberPendingPair(
          state,
          { appId, connector: 'teams-channel', externalId: channelId },
          options.pairingTtlSeconds,
          now,
        ),
      };
    case 'auto-provision':
      return {
        kind: 'auto-provision',
        externalId: channelId,
        name: channelDisplayName(channelName, teamName, channelId),
      };
    case 'reject':
    case 'fallback':
      return { kind: 'reject', externalId: channelId };
  }
}
```

- [ ] **Step 4: Extend `resolveChatParticipant`**

Replace the signature and body in `src/identity.ts` with:

```ts
export function resolveChatParticipant(args: {
  collective: CollectiveLike;
  appId: string;
  aadObjectId?: string;
  conversationId?: string;
  isGroup: boolean;
  isChannel?: boolean;
  channelId?: string;
  options: ResolvedOptions;
}): ChatParticipant | undefined {
  const {
    collective, appId, aadObjectId, conversationId,
    isGroup, isChannel, channelId, options,
  } = args;

  if (isChannel) {
    if (!conversationId || !channelId) return undefined;
    const channel = findChannelActor(collective, channelId);
    if (channel) {
      return { participantId: channel.id, key: `${appId}:${channel.id}:${conversationId}` };
    }
    const fallback = fallbackParticipant(collective, options);
    return fallback
      ? { participantId: fallback.id, key: `${appId}:${fallback.id}:${conversationId}` }
      : undefined;
  }

  if (isGroup) {
    if (!conversationId) return undefined;
    const group = findGroupActor(collective, conversationId);
    if (group) return { participantId: group.id, key: `${appId}:${group.id}:${conversationId}` };
    const fallback = fallbackParticipant(collective, options);
    return fallback
      ? { participantId: fallback.id, key: `${appId}:${fallback.id}:${conversationId}` }
      : undefined;
  }

  const user = aadObjectId ? findTeamsActor(collective, aadObjectId) : undefined;
  if (user) return { participantId: user.id, key: `${appId}:${user.id}` };
  const fallback = fallbackParticipant(collective, options);
  return fallback && aadObjectId
    ? { participantId: fallback.id, key: `${appId}:${fallback.id}:${aadObjectId}` }
    : undefined;
}
```

- [ ] **Step 5: Run the identity tests and typecheck**

Run: `npx vitest run src/identity.test.ts`
Expected: PASS.

Run: `npm run typecheck`
Expected: PASS.

- [ ] **Step 6: Commit**

```bash
git add src/identity.ts src/identity.test.ts
git commit -m "feat(identity): resolve Teams channels by channel id"
```

---

### Task 4: Channel-scoped commands

**Files:**
- Modify: `src/commands.ts`
- Test: `src/commands.test.ts`

**Interfaces:**
- Consumes: `PendingPair.connector` / `externalId`.
- Produces:
  - `CommandDeps` adds `isChannel?`, `channelId?`, `channelName?`, `teamId?`, `teamName?`
  - `/pair` runs as the typing human in a channel and labels `teams-channel` as `Teams channel`.
  - `/whoami` shows channel, team, thread, sender, and bot app.
  - `/help` explains channel command scope.

- [ ] **Step 1: Write the failing channel command tests**

Append to `src/commands.test.ts`:

```ts
describe('channel commands', () => {
  const channelKey = 'app:team-general:19:channel@thread.tacv2;messageid=root';
  const channelOverrides = {
    participantId: 'team-general',
    conversationKey: channelKey,
    conversationId: '19:channel@thread.tacv2;messageid=root',
    channelId: '19:channel@thread.tacv2',
    channelName: 'General',
    teamId: 'team-1',
    teamName: 'Engineering',
    isChannel: true,
  };

  it('clears the channel thread conversation and its target map entry on /new', async () => {
    const { deps: d, sent } = deps('/new', channelOverrides);
    d.state.legionConversations[channelKey] = 'legion-1';
    d.state.legionConversationTargets['legion-1'] = channelKey;
    await expect(handleCommand(d)).resolves.toBe(true);
    expect(d.state.legionConversations[channelKey]).toBeUndefined();
    expect(d.state.legionConversationTargets['legion-1']).toBeUndefined();
    expect(sent[0]).toMatch(/new conversation/i);
  });

  it('shows channel identity details on /whoami', async () => {
    const { deps: d, sent } = deps('/whoami', {
      ...channelOverrides,
      senderName: 'Alice',
    });
    await expect(handleCommand(d)).resolves.toBe(true);
    expect(sent[0]).toContain('Participant: team-general');
    expect(sent[0]).toContain('Team: Engineering');
    expect(sent[0]).toContain('Channel: General');
    expect(sent[0]).toContain('Thread: 19:channel@thread.tacv2;messageid=root');
    expect(sent[0]).toContain('Sender: Alice');
    expect(sent[0]).toContain('Bot app: app');
  });

  it('runs /pair as the typing human in a channel', async () => {
    const { deps: d, callTool, sent } = deps('/pair', {
      ...channelOverrides,
      senderParticipantId: 'alice',
    });
    const code = rememberPendingPair(
      d.state,
      { appId: 'app', connector: 'teams-channel', externalId: '19:channel@thread.tacv2' },
      600,
    );
    await handleCommand({ ...d, text: `/pair ${code} team-general` });
    expect(callTool).toHaveBeenCalledWith('alice', 'pair', {
      participantId: 'team-general',
      connector: 'teams-channel',
      externalId: '19:channel@thread.tacv2',
    });
    expect(sent[0]).toMatch(/Paired team-general with Teams channel identity/);
    expect(d.state.pendingPairs[code]).toBeUndefined();
  });

  it('rejects /pair from an unregistered human in a channel', async () => {
    const { deps: d, callTool, sent } = deps('/pair', channelOverrides);
    const code = rememberPendingPair(
      d.state,
      { appId: 'app', connector: 'teams-channel', externalId: '19:channel@thread.tacv2' },
      600,
    );
    await handleCommand({ ...d, text: `/pair ${code} team-general` });
    expect(callTool).not.toHaveBeenCalled();
    expect(sent[0]).toBe('Only registered users can redeem pairing codes.');
    expect(d.state.pendingPairs[code]).toBeDefined();
  });

  it('explains channel command scope in /help', async () => {
    const { deps: d, sent } = deps('/help', channelOverrides);
    await handleCommand(d);
    expect(sent[0]).toContain(
      'In a channel, /new, /switch, /compact, and /context act on this thread; /pair runs as you.',
    );
  });
});
```

- [ ] **Step 2: Run the command tests to verify they fail**

Run: `npx vitest run src/commands.test.ts`
Expected: FAIL because `isChannel`, channel metadata, and the channel label are not handled.

- [ ] **Step 3: Add the channel fields**

In `src/commands.ts`, extend `CommandDeps`:

```ts
  isChannel?: boolean;
  channelId?: string;
  channelName?: string;
  teamId?: string;
  teamName?: string;
```

- [ ] **Step 4: Update `/pair`**

Replace the fallback guard and caller selection:

```ts
      if (deps.isFallback && !((deps.isGroup || deps.isChannel) && deps.senderParticipantId)) {
        await deps.send('Only registered users can redeem pairing codes.');
        return true;
      }
      const callerId = deps.senderParticipantId ??
        (deps.isGroup || deps.isChannel ? undefined : deps.participantId);
```

Replace the success label:

```ts
          const label = pending.connector === 'teams'
            ? 'Teams'
            : pending.connector === 'teams-group'
              ? 'Teams group'
              : pending.connector === 'teams-channel'
                ? 'Teams channel'
                : pending.connector;
```

- [ ] **Step 5: Update `/whoami`**

Replace the `/whoami` case body with:

```ts
    case '/whoami': {
      const conversation = deps.state.legionConversations[key] ?? '(none)';
      if (deps.isChannel) {
        await deps.send(
          `Participant: ${deps.participantId}\n` +
          `Team: ${deps.teamName ?? deps.teamId ?? '(unknown)'}\n` +
          `Channel: ${deps.channelName ?? deps.channelId ?? '(unknown)'}\n` +
          `Thread: ${deps.conversationId ?? '(unknown)'}\n` +
          `Sender: ${deps.senderName ?? deps.aadObjectId}\n` +
          `Bot app: ${deps.appId}\nConversation: ${conversation}`,
        );
      } else if (deps.isGroup) {
        await deps.send(
          `Participant: ${deps.participantId}\n` +
          `Group conversation ID: ${deps.conversationId ?? '(unknown)'}\n` +
          `Sender: ${deps.senderName ?? deps.aadObjectId}\n` +
          `Bot app: ${deps.appId}\nConversation: ${conversation}`,
        );
      } else {
        await deps.send(
          `Participant: ${deps.participantId}\nTeams ID: ${deps.aadObjectId}\n` +
          `Bot app: ${deps.appId}\nConversation: ${conversation}`,
        );
      }
      return true;
    }
```

- [ ] **Step 6: Update `/help`**

Replace the `/help` case body with:

```ts
    case '/help': {
      const footer = deps.isChannel
        ? 'In a channel, /new, /switch, /compact, and /context act on this thread; /pair runs as you.'
        : deps.isGroup
          ? 'In a group chat, /new, /switch, /compact, and /context act on the group; /pair runs as you.'
          : '';
      await deps.send(
        'Commands:\n' +
        '/new — start a new conversation\n' +
        '/switch — list and switch to an existing conversation\n' +
        '/switch <conversation-id> — switch directly\n' +
        '/compact [instruction] — summarize/compact this conversation\n' +
        '/context — show usage and context details\n' +
        '/pair <code> <participant-id> — pair a pending Teams identity\n' +
        '/whoami — show your identity\n' +
        '/help — this message' +
        (footer ? `\n${footer}` : ''),
      );
      return true;
    }
```

- [ ] **Step 7: Run the command tests and typecheck**

Run: `npx vitest run src/commands.test.ts`
Expected: PASS.

Run: `npm run typecheck`
Expected: PASS.

- [ ] **Step 8: Commit**

```bash
git add src/commands.ts src/commands.test.ts
git commit -m "feat(commands): add channel-scoped command behavior"
```

---

### Task 5: Reply hint on the final channel text

**Files:**
- Modify: `src/communicate.ts`
- Test: `src/communicate.test.ts`

**Interfaces:**
- Consumes: `ResolvedOptions` (unchanged).
- Produces: `CommunicateDeps.finalTextSuffix?: string`, appended only to the final text of a normal turn.

- [ ] **Step 1: Write the failing reply-hint tests**

Append to `src/communicate.test.ts`:

```ts
describe('runCommunicate reply hint', () => {
  const hint = 'Reply with @Assistant to continue this thread.';

  it('appends the hint to the final text without a streamer', async () => {
    const send = vi.fn(async (_activity: unknown) => ({ id: 'act-1' }));
    const ctx = {
      streamTool: vi.fn(async () => ({
        conversationId: 'conv-1',
        gen: (async function* () {
          yield { type: 'text_delta', delta: 'Hi' };
          yield { type: 'stream:done', result: { status: 'success', data: { conversationId: 'thread-1' } } };
        })(),
      })),
    };
    await runCommunicate({
      ctx: ctx as never,
      userId: 'alice',
      botOwnerId: 'assistant',
      text: 'hello',
      options: resolveOptions({ stateDir: '/tmp/x', segmentPacingMs: 0 }),
      send,
      finalTextSuffix: hint,
    });
    expect(send).toHaveBeenLastCalledWith(expect.objectContaining({
      text: `Hi\n\n${hint}`,
    }));
  });

  it('appends the hint to a separate final response after streaming', async () => {
    const send = vi.fn(async (_activity: unknown) => ({ id: 'act-1' }));
    const emit = vi.fn();
    const ctx = {
      streamTool: vi.fn(async () => ({
        conversationId: 'conv-1',
        gen: (async function* () {
          yield { type: 'text_delta', delta: 'partial' };
          yield {
            type: 'stream:done',
            result: { status: 'success', data: { conversationId: 'thread-1', response: 'Final answer' } },
          };
        })(),
      })),
    };
    await runCommunicate({
      ctx: ctx as never,
      userId: 'alice',
      botOwnerId: 'assistant',
      text: 'hello',
      options: resolveOptions({ stateDir: '/tmp/x', segmentPacingMs: 0 }),
      stream: {
        emit,
        update() {},
        async close() { return { id: 'act-stream' }; },
      },
      send,
      finalTextSuffix: hint,
    });
    expect(send).toHaveBeenLastCalledWith(expect.objectContaining({
      text: `Final answer\n\n${hint}`,
    }));
  });

  it('appends the hint to the final streamed segment', async () => {
    const send = vi.fn(async (_activity: unknown) => ({ id: 'act-1' }));
    const emit = vi.fn();
    const ctx = {
      streamTool: vi.fn(async () => ({
        conversationId: 'conv-1',
        gen: (async function* () {
          yield { type: 'text_delta', delta: 'Hi' };
          yield { type: 'stream:done', result: { status: 'success', data: { conversationId: 'thread-1' } } };
        })(),
      })),
    };
    await runCommunicate({
      ctx: ctx as never,
      userId: 'alice',
      botOwnerId: 'assistant',
      text: 'hello',
      options: resolveOptions({ stateDir: '/tmp/x', segmentPacingMs: 0 }),
      stream: {
        emit,
        update() {},
        async close() { return { id: 'act-stream' }; },
      },
      send,
      finalTextSuffix: hint,
    });
    expect(emit).toHaveBeenCalledWith(`\n\n${hint}`);
  });

  it('does not append the hint when it is disabled', async () => {
    const send = vi.fn(async (_activity: unknown) => ({ id: 'act-1' }));
    const ctx = {
      streamTool: vi.fn(async () => ({
        conversationId: 'conv-1',
        gen: (async function* () {
          yield { type: 'text_delta', delta: 'Hi' };
          yield { type: 'stream:done', result: { status: 'success', data: { conversationId: 'thread-1' } } };
        })(),
      })),
    };
    await runCommunicate({
      ctx: ctx as never,
      userId: 'alice',
      botOwnerId: 'assistant',
      text: 'hello',
      options: resolveOptions({ stateDir: '/tmp/x', segmentPacingMs: 0 }),
      send,
      finalTextSuffix: undefined,
    });
    expect(send).toHaveBeenLastCalledWith(expect.objectContaining({ text: 'Hi' }));
  });
});
```

- [ ] **Step 2: Run the communicate tests to verify they fail**

Run: `npx vitest run src/communicate.test.ts`
Expected: FAIL because `finalTextSuffix` is not part of `CommunicateDeps` and the hint is not appended.

- [ ] **Step 3: Add the suffix to the interface**

In `src/communicate.ts`, add to `CommunicateDeps`:

```ts
  /** Appended only to the final text of a normal turn. */
  finalTextSuffix?: string;
```

- [ ] **Step 4: Implement the suffix**

Near the top of `runCommunicate`, after `segments`:

```ts
  const suffix = deps.finalTextSuffix?.trim();
  let hintDelivered = false;
  const withSuffix = (text: string): string => {
    if (!suffix) return text;
    hintDelivered = true;
    return `${text}\n\n${suffix}`;
  };
```

In the `stream:done` case, replace the existing body with:

```ts
      case 'stream:done': {
        final = chunk.result;
        deps.stopTyping?.();
        const doneData = chunk.result.data as { response?: unknown } | undefined;
        const doneResponse = typeof doneData?.response === 'string' ? doneData.response : undefined;
        const willSendFinalResponse =
          deps.options.maxDetail !== 'minimal' &&
          Boolean(deps.stream) &&
          hasText(doneResponse) &&
          doneResponse !== lastDelivered;
        const appendToSegment =
          Boolean(suffix) &&
          !sawError &&
          deps.options.maxDetail !== 'minimal' &&
          Boolean(deps.stream) &&
          !willSendFinalResponse &&
          hasText(current);
        if (appendToSegment) {
          current += `\n\n${suffix}`;
          hintDelivered = true;
          if (streaming) deps.stream?.emit(`\n\n${suffix}`);
        }
        await flushSegment();
        await refreshToolCards();
        if (streaming && deps.options.maxDetail !== 'minimal' && final.status === 'pending_approval') {
          deps.stream?.update('Awaiting approval…');
        }
        break;
      }
```

In the final text-selection block, wrap each final text with `withSuffix`:

```ts
  if (deps.options.maxDetail === 'minimal') {
    const text = hasText(finalResponse) ? finalResponse : segments[segments.length - 1] ?? current;
    if (hasText(text)) {
      const sent = await reply(withSuffix(text));
      if (sent.ok) {
        lastDelivered = withSuffix(text);
        outboundActivityId = sent.id ?? outboundActivityId;
      }
    }
  } else if (!deps.stream) {
    const text = hasText(current) ? current : finalResponse;
    if (hasText(text)) {
      const sent = await reply(withSuffix(text));
      if (sent.ok) {
        lastDelivered = withSuffix(text);
        outboundActivityId = sent.id ?? outboundActivityId;
      }
    }
  } else if (hasText(finalResponse) && finalResponse !== lastDelivered) {
    const sent = await reply(withSuffix(finalResponse));
    if (sent.ok) {
      lastDelivered = withSuffix(finalResponse);
      outboundActivityId = sent.id ?? outboundActivityId;
    }
  }
```

After the approval/error/rejected block, add the fallback for a turn that already streamed its final text:

```ts
  if (
    suffix &&
    !hintDelivered &&
    !sawError &&
    final?.status !== 'pending_approval' &&
    final?.status !== 'rejected' &&
    lastDelivered
  ) {
    const sent = await reply(suffix);
    if (sent.ok) hintDelivered = true;
  }
```

Note: `withSuffix(text)` is called twice in the success branch; it sets `hintDelivered` each time, which is harmless. If a send fails, `lastDelivered` is not updated.

- [ ] **Step 5: Run the communicate tests and typecheck**

Run: `npx vitest run src/communicate.test.ts`
Expected: PASS.

Run: `npm run typecheck`
Expected: PASS.

- [ ] **Step 6: Run the full suite to catch regressions**

Run: `npm test`
Expected: PASS. Existing turns do not pass `finalTextSuffix`, so their text is unchanged.

- [ ] **Step 7: Commit**

```bash
git add src/communicate.ts src/communicate.test.ts
git commit -m "feat(communicate): append channel reply hint to final text"
```

---

### Task 6: Channel inbound path

**Files:**
- Modify: `src/inbound.ts`
- Test: `src/inbound.test.ts`

**Interfaces:**
- Consumes:
  - `resolveChannelIdentity`, `findTeamsActor`, `provisionedChannelId`, `channelDisplayName` from Task 3.
  - `applyGroupPrefix` and `ResolvedOptions.channels` / `channelReplyHint` / `groupSenderPrefix` from Task 1.
  - `handleCommand` with `isChannel`, `channelId`, `channelName`, `teamId`, `teamName` from Task 4.
  - `runCommunicate` with `finalTextSuffix` from Task 5.
  - `unsupportedChatText` from Task 1.
  - `resolveReplyHint` from Task 1.
- Produces:
  - `hasBotMention(activity: TeamsActivity): boolean`
  - `threadConversationId(activity: TeamsActivity): string | undefined`
  - `handleInbound` supports `conversationType === 'channel'` when `options.channels` is true.
  - Channel state keys `<appId>:<participantId>:<threadConversationId>`.
  - Channel conversation records with channel/team metadata and `conversationType: 'channel'`.
  - Channel provisioning with `connector: 'teams-channel'`.
  - Final-text reply hint on normal channel turns.

- [ ] **Step 1: Update the existing unsupported-chat tests**

In `src/inbound.test.ts`, replace the first two rows of the `it.each` block:

```ts
  it.each([
    [{ conversation: { conversationType: 'meeting', id: 'meeting-1' } }, 'Only personal chats, group chats, and channels are supported.'],
    [{ conversation: { id: 'conv-1' } }, 'Only personal chats, group chats, and channels are supported.'],
    [{ channelData: { tenant: { id: 'other' } } }, 'This bot is not available in your tenant.'],
    [{ channelData: undefined }, 'This bot is not available in your tenant.'],
  ] as const)('rejects unsupported chat or tenant data before resolving identity', async (override, text) => {
```

- [ ] **Step 2: Add the channel activity helper**

Add near the existing `groupActivity` helper in `src/inbound.test.ts`:

```ts
const channelActivity = (text: string, overrides: Record<string, unknown> = {}) => ({
  id: 'msg-root',
  from: { id: '29:1', name: 'Alice', aadObjectId: 'aad-1' },
  recipient: { id: 'bot-1' },
  conversation: { id: '19:channel@thread.tacv2', conversationType: 'channel', name: 'General' },
  channelData: {
    tenant: { id: 't' },
    channel: { id: '19:channel@thread.tacv2', name: 'General', type: 'standard' },
    team: { id: 'team-1', name: 'Engineering' },
    replyChain: { id: 'msg-root' },
  },
  serviceUrl: 'https://smba.trafficmanager.net/teams/',
  entities: [
    { type: 'mention', text: '<at>Assistant</at>', mentioned: { id: 'bot-1', name: 'Assistant' } },
  ],
  text,
  ...overrides,
});
```

- [ ] **Step 3: Write the failing channel inbound tests**

Append to `src/inbound.test.ts`:

```ts
describe('handleInbound channels', () => {
  const channelId = '19:channel@thread.tacv2';
  const channel = {
    id: 'team-general', name: 'General', type: 'user', tools: {}, status: 'active',
    identities: [{ connector: 'teams-channel', externalId: channelId }],
  };

  it('communicates as the channel participant with attribution and a reply hint', async () => {
    const s = setup([alice, channel]);
    const send = captureReply();
    await handleInbound(inboundDeps(s), { activity: channelActivity('hello'), send });
    const key = `app:team-general:${channelId};messageid=msg-root`;
    expect(s.streamTool).toHaveBeenCalledWith('team-general', 'communicate', expect.objectContaining({
      to: 'assistant',
      message: '[Alice]: hello',
      conversationId: undefined,
    }));
    expect(s.state.conversations[key]).toMatchObject({
      conversationId: `${channelId};messageid=msg-root`,
      conversationType: 'channel',
      externalId: channelId,
      channelId,
      channelName: 'General',
      channelType: 'standard',
      teamId: 'team-1',
      teamName: 'Engineering',
      rootMessageId: 'msg-root',
    });
    expect(s.state.legionConversations[key]).toBe('thread-1');
    expect(s.state.legionConversationTargets['thread-1']).toBe(key);
    expect(s.ctx.registry.setActive).toHaveBeenCalledWith('team-general', 'teams');
  });

  it('uses the same thread key for a top-level post and a thread reply', async () => {
    const s = setup([alice, channel]);
    const send = captureReply();
    const threadId = `${channelId};messageid=msg-root`;
    await handleInbound(inboundDeps(s), { activity: channelActivity('hello'), send });
    await handleInbound(inboundDeps(s), {
      activity: channelActivity('follow-up', {
        id: 'msg-reply',
        conversation: { id: threadId, conversationType: 'channel' },
        channelData: {
          tenant: { id: 't' },
          channel: { id: channelId, name: 'General', type: 'standard' },
          team: { id: 'team-1', name: 'Engineering' },
          replyChain: { id: 'msg-root' },
        },
      }),
      send,
    });
    const key = `app:team-general:${threadId}`;
    expect(s.state.conversations[key]).toMatchObject({ conversationId: threadId });
    expect(s.streamTool).toHaveBeenNthCalledWith(2, 'team-general', 'communicate', expect.objectContaining({
      conversationId: 'thread-1',
    }));
  });

  it('ignores a channel message that does not mention the bot', async () => {
    const s = setup([alice, channel]);
    const send = captureReply();
    await handleInbound(inboundDeps(s), {
      activity: channelActivity('hello', {
        entities: [
          { type: 'mention', text: '<at>Bob</at>', mentioned: { id: 'human-2', name: 'Bob' } },
        ],
      }),
      send,
    });
    expect(send).not.toHaveBeenCalled();
    expect(s.streamTool).not.toHaveBeenCalled();
    expect(s.save).not.toHaveBeenCalled();
  });

  it('rejects private and shared channels', async () => {
    const s = setup([alice, channel]);
    for (const type of ['private', 'shared']) {
      const send = captureReply();
      await handleInbound(inboundDeps(s), {
        activity: channelActivity('hello', {
          channelData: {
            tenant: { id: 't' },
            channel: { id: channelId, name: 'General', type },
            team: { id: 'team-1', name: 'Engineering' },
            replyChain: { id: 'msg-root' },
          },
        }),
        send,
      });
      expect(send).toHaveBeenCalledWith(expect.objectContaining({
        text: 'Only standard channels are supported.',
      }));
    }
    expect(s.streamTool).not.toHaveBeenCalled();
  });

  it('rejects a channel activity without a channel or thread id', async () => {
    const s = setup([alice, channel]);
    const send = captureReply();
    await handleInbound(inboundDeps(s), {
      activity: channelActivity('hello', {
        channelData: { tenant: { id: 't' }, team: { id: 'team-1' } },
      }),
      send,
    });
    expect(send).toHaveBeenCalledWith(expect.objectContaining({
      text: 'Unable to read the channel conversation.',
    }));
    expect(s.streamTool).not.toHaveBeenCalled();
  });

  it('rejects channels when channels is disabled', async () => {
    const s = setup([alice, channel]);
    const send = captureReply();
    await handleInbound(
      inboundDeps(s, { channels: false }),
      { activity: channelActivity('hello'), send },
    );
    expect(send).toHaveBeenCalledWith(expect.objectContaining({
      text: 'Only personal chats and group chats are supported.',
    }));
    expect(s.streamTool).not.toHaveBeenCalled();
  });

  it('issues a pairing code for an unknown channel', async () => {
    const s = setup([alice]);
    const send = captureReply();
    await handleInbound(inboundDeps(s), { activity: channelActivity('hello'), send });
    const [code, pending] = Object.entries(s.state.pendingPairs)[0];
    expect(pending).toMatchObject({
      appId: 'app', connector: 'teams-channel', externalId: channelId,
    });
    expect(send).toHaveBeenCalledWith(expect.objectContaining({
      text: expect.stringMatching(/isn't registered.*Channel ID: 19:channel@thread\.tacv2/),
    }));
    expect(s.streamTool).not.toHaveBeenCalled();
    expect(code).toMatch(/^[2-9A-HJ-NP-Z]{6}$/);
  });

  it('tells a rejected channel how to register', async () => {
    const s = setup([alice]);
    const send = captureReply();
    await handleInbound(
      inboundDeps(s, { unknownUserPolicy: 'reject' }),
      { activity: channelActivity('hello'), send },
    );
    expect(send).toHaveBeenCalledWith(expect.objectContaining({
      text: expect.stringMatching(/19:channel@thread\.tacv2.*administrator/i),
    }));
  });

  it('auto-provisions and pairs an unknown channel', async () => {
    const s = setup([alice]);
    const send = captureReply();
    await handleInbound(
      inboundDeps(s, { unknownUserPolicy: 'auto-provision' }),
      { activity: channelActivity('hello'), send },
    );
    expect(s.callTool).toHaveBeenCalledWith('operator', 'create_user', expect.objectContaining({
      id: 'teams-channel-general-crajtp',
      name: '#General (Engineering)',
      tools: {
        communicate: 'auto',
        approval_response: 'auto',
        list_conversations: 'auto',
        get_conversation: 'auto',
        query_usage: 'auto',
        compact_conversation: 'auto',
      },
    }));
    expect(s.callTool).toHaveBeenCalledWith('operator', 'pair', {
      participantId: 'teams-channel-general-crajtp',
      connector: 'teams-channel',
      externalId: channelId,
    });
    expect(send.mock.calls[0][0]).toHaveProperty('text', expect.stringMatching(/Welcome/));
    expect(s.streamTool).not.toHaveBeenCalled();
  });

  it('isolates fallback channel conversations by thread', async () => {
    const s = setup([alice, { id: 'operator', name: 'Operator', type: 'user', tools: {}, status: 'active' }]);
    const deps = inboundDeps(s, { unknownUserPolicy: 'fallback', fallbackUserId: 'operator' });
    const send = captureReply();
    s.streamTool
      .mockResolvedValueOnce({
        conversationId: 'conv-1',
        gen: (async function* (): AsyncGenerator<StreamChunk> {
          yield { type: 'text_delta', delta: 'Hi' };
          yield { type: 'stream:done', result: { status: 'success', data: { conversationId: 'thread-c1' } } };
        })(),
      })
      .mockResolvedValueOnce({
        conversationId: 'conv-1',
        gen: (async function* (): AsyncGenerator<StreamChunk> {
          yield { type: 'text_delta', delta: 'Hi' };
          yield { type: 'stream:done', result: { status: 'success', data: { conversationId: 'thread-c2' } } };
        })(),
      });
    for (const root of ['root-1', 'root-2']) {
      await handleInbound(deps, {
        activity: channelActivity('hello', {
          id: root,
          channelData: {
            tenant: { id: 't' },
            channel: { id: channelId, name: 'General', type: 'standard' },
            team: { id: 'team-1', name: 'Engineering' },
            replyChain: { id: root },
          },
        }),
        send,
      });
    }
    expect(s.streamTool).toHaveBeenNthCalledWith(1, 'operator', 'communicate', expect.objectContaining({
      message: '[Alice]: hello',
    }));
    expect(s.state.conversations).toMatchObject({
      [`app:operator:${channelId};messageid=root-1`]: { conversationId: `${channelId};messageid=root-1` },
      [`app:operator:${channelId};messageid=root-2`]: { conversationId: `${channelId};messageid=root-2` },
    });
    expect(s.state.legionConversationTargets).toEqual({
      'thread-c1': `app:operator:${channelId};messageid=root-1`,
      'thread-c2': `app:operator:${channelId};messageid=root-2`,
    });
  });

  it('handles /new on the channel thread key without calling communicate', async () => {
    const s = setup([alice, channel]);
    const key = `app:team-general:${channelId};messageid=msg-root`;
    s.state.legionConversations[key] = 'old';
    s.state.legionConversationTargets['old'] = key;
    const send = captureReply();
    await handleInbound(inboundDeps(s), { activity: channelActivity('/new'), send });
    expect(s.state.legionConversations[key]).toBeUndefined();
    expect(s.state.legionConversationTargets['old']).toBeUndefined();
    expect(s.streamTool).not.toHaveBeenCalled();
  });

  it('runs /pair as the typing human in a channel', async () => {
    const s = setup([alice, channel]);
    const code = rememberPendingPair(
      s.state,
      { appId: 'app', connector: 'teams-channel', externalId: '19:other@thread.tacv2' },
      600,
    );
    await handleInbound(inboundDeps(s), {
      activity: channelActivity(`/pair ${code} team-other`),
      send: captureReply(),
    });
    expect(s.callTool).toHaveBeenCalledWith('alice', 'pair', {
      participantId: 'team-other',
      connector: 'teams-channel',
      externalId: '19:other@thread.tacv2',
    });
    expect(s.state.pendingPairs[code]).toBeUndefined();
  });

  it('appends the default reply hint to the final channel text', async () => {
    const s = setup([alice, channel]);
    const send = captureReply();
    await handleInbound(inboundDeps(s), { activity: channelActivity('hello'), send });
    expect(send).toHaveBeenLastCalledWith(expect.objectContaining({
      text: 'Hi\n\nReply with @Assistant to continue this thread.',
    }));
  });

  it('expands a custom reply hint and disables it with null', async () => {
    const s = setup([alice, channel]);
    const custom = captureReply();
    await handleInbound(
      inboundDeps(s, { channelReplyHint: 'Ping @{bot}.' }),
      { activity: channelActivity('hello'), send: custom },
    );
    expect(custom).toHaveBeenLastCalledWith(expect.objectContaining({
      text: 'Hi\n\nPing @Assistant.',
    }));

    const disabled = captureReply();
    await handleInbound(
      inboundDeps(s, { channelReplyHint: null }),
      { activity: channelActivity('hello'), send: disabled },
    );
    expect(disabled).toHaveBeenLastCalledWith(expect.objectContaining({ text: 'Hi' }));
  });
});
```

- [ ] **Step 4: Run the inbound tests to verify they fail**

Run: `npx vitest run src/inbound.test.ts`
Expected: FAIL because channels are rejected, the thread helpers are absent, and the channel branch does not exist.

- [ ] **Step 5: Extend the activity type and add the thread helpers**

In `src/inbound.ts`, replace the `TeamsActivity` `channelData` type:

```ts
  channelData?: {
    tenant?: { id?: string };
    channel?: { id?: string; name?: string; type?: string };
    team?: { id?: string; name?: string };
    replyChain?: { id?: string };
  };
```

Add these exported helpers after `tenantMismatchText`:

```ts
export function hasBotMention(activity: TeamsActivity): boolean {
  const recipientId = activity.recipient?.id?.trim();
  if (!recipientId) return false;
  return (activity.entities ?? []).some(
    (entity) => entity.type === 'mention' && entity.mentioned?.id?.trim() === recipientId,
  );
}

export function threadConversationId(activity: TeamsActivity): string | undefined {
  const conversationId = activity.conversation?.id?.trim();
  if (!conversationId) return undefined;
  if (/;messageid=/i.test(conversationId)) return conversationId;
  const root = activity.channelData?.replyChain?.id?.trim();
  return root ? `${conversationId};messageid=${root}` : conversationId;
}
```

- [ ] **Step 6: Add the channel imports**

At the top of `src/inbound.ts`, extend the identity import:

```ts
import {
  channelDisplayName,
  findTeamsActor,
  hash6,
  provisionedChannelId,
  provisionedGroupId,
  provisionedUserId,
  readTeamsId,
  resolveChannelIdentity,
  resolveGroupIdentity,
  resolveIdentity,
  type ResolvedGroup,
} from './identity.js';
```

Add:

```ts
import { resolveReplyHint } from './reply-hint.js';
import { unsupportedChatText } from './supported-types.js';
```

- [ ] **Step 7: Add the channel conversation writer**

Add after `upsertGroupConversation`:

```ts
function upsertChannelConversation(
  state: TeamsState,
  key: string,
  channelId: string,
  threadId: string,
  activity: TeamsActivity,
): void {
  state.conversations[key] = {
    conversationId: threadId,
    conversationType: 'channel',
    externalId: channelId,
    channelId,
    channelName: activity.channelData?.channel?.name,
    channelType: activity.channelData?.channel?.type,
    teamId: activity.channelData?.team?.id,
    teamName: activity.channelData?.team?.name,
    rootMessageId: activity.channelData?.replyChain?.id,
    tenantId: activity.channelData?.tenant?.id,
    serviceUrl: activity.serviceUrl,
    updatedAt: new Date().toISOString(),
  };
}
```

- [ ] **Step 8: Add channel auto-provisioning**

Add after `autoProvisionGroup`:

```ts
async function autoProvisionChannel(
  deps: InboundDeps,
  channelId: string,
  channelName: string | undefined,
  teamName: string | undefined,
  reply: (text: string) => Promise<void>,
): Promise<void> {
  const id = provisionedChannelId(channelName, channelId);
  const name = channelDisplayName(channelName, teamName, channelId);
  const existing = deps.collective.get(id);

  if (existing && (existing.type !== 'user' || existing.status === 'retired' || existing.identities?.some(
    (identity) => identity.connector === 'teams-channel' && identity.externalId !== channelId,
  ))) {
    await reply(`Participant ${id} is already in use; ask an administrator to pair this channel.`);
    return;
  }

  let provisioned;
  const tools = {
    ...existing?.tools,
    communicate: 'auto',
    approval_response: 'auto',
    list_conversations: 'auto',
    get_conversation: 'auto',
    query_usage: 'auto',
    compact_conversation: 'auto',
  };
  try {
    provisioned = existing
      ? await deps.ctx.callTool(deps.options.provisionerId, 'modify_user', { id, tools })
      : await deps.ctx.callTool(deps.options.provisionerId, 'create_user', { id, name, tools });
  } catch (error) {
    await reply(`Provisioning failed: ${error instanceof Error ? error.message : String(error)}`);
    return;
  }
  if (isAwaitingApproval(provisioned.result)) {
    await reply('Provisioning approval is pending.');
    return;
  }
  if (provisioned.result.status !== 'success') {
    await reply(`Provisioning failed: ${provisioned.result.error ?? provisioned.result.status}`);
    return;
  }

  let paired;
  try {
    paired = await deps.ctx.callTool(
      deps.options.pairingParticipantId ?? deps.options.provisionerId,
      'pair',
      { participantId: id, connector: 'teams-channel', externalId: channelId },
    );
  } catch (error) {
    await reply(`Pairing failed: ${error instanceof Error ? error.message : String(error)}`);
    return;
  }
  if (isAwaitingApproval(paired.result)) {
    await reply('Pairing approval is pending.');
    return;
  }
  if (paired.result.status !== 'success') {
    await reply(`Pairing failed: ${paired.result.error ?? paired.result.status}`);
    return;
  }

  await reply(`Welcome, ${name}. This channel is now paired as ${id}.`);
}
```

- [ ] **Step 9: Extend `runTurn`**

Change the `runTurn` argument type and the `runCommunicate` call:

```ts
async function runTurn(args: {
  deps: InboundDeps;
  context: TeamsContextLike;
  participantId: string;
  key: string;
  text: string;
  finalTextSuffix?: string;
  recordConversationId?: string;
}): Promise<void> {
  const {
    deps, context, participantId, key, text, finalTextSuffix, recordConversationId,
  } = args;
```

Add to the `runCommunicate` call:

```ts
      finalTextSuffix,
```

Replace the message-record conversation ID:

```ts
    const teamsConversationId = recordConversationId ?? context.activity.conversation?.id;
```

Keep the rest of `runTurn` unchanged.

- [ ] **Step 10: Add the channel branch**

In `handleInbound`, after the `const isGroup = ...` line, add:

```ts
  const isChannel = conversationType === 'channel';
```

Replace the supported-type guard with:

```ts
  if (
    conversationType !== 'personal' &&
    !(isGroup && deps.options.groupChats) &&
    !(isChannel && deps.options.channels)
  ) {
    await reply(unsupportedChatText(deps.options));
    return;
  }
```

After the `aadObjectId` check and before the `if (isGroup)` block, add the channel branch:

```ts
  if (isChannel) {
    if (!hasBotMention(activity)) return;

    const channelType = activity.channelData?.channel?.type;
    if (channelType === 'private' || channelType === 'shared') {
      await reply('Only standard channels are supported.');
      return;
    }

    const channelId = activity.channelData?.channel?.id?.trim();
    const threadId = threadConversationId(activity);
    if (!channelId || !threadId) {
      await reply('Unable to read the channel conversation.');
      return;
    }

    const outcome = resolveChannelIdentity({
      collective: deps.collective,
      state: deps.state,
      appId: deps.bot.appId,
      channelId,
      channelName: activity.channelData?.channel?.name,
      teamName: activity.channelData?.team?.name,
      options: deps.options,
    });

    switch (outcome.kind) {
      case 'pairing':
        await deps.stateStore.save(deps.state);
        await reply(
          `This channel isn't registered with Legion yet. Ask someone with the \`pair\` tool to run ` +
          `/pair ${outcome.code} <participant-id>. Channel ID: ${channelId}.`,
        );
        return;

      case 'reject':
        await reply(
          `This channel isn't registered with Legion yet. Channel ID: ${channelId}. ` +
          'Ask an administrator to register it.',
        );
        return;

      case 'auto-provision':
        await autoProvisionChannel(
          deps,
          channelId,
          activity.channelData?.channel?.name,
          activity.channelData?.team?.name,
          reply,
        );
        await deps.stateStore.save(deps.state);
        return;

      case 'resolved':
      case 'fallback': {
        const participant = outcome.channel;
        const key = `${deps.bot.appId}:${participant.participantId}:${threadId}`;
        upsertChannelConversation(deps.state, key, channelId, threadId, activity);
        await deps.stateStore.save(deps.state);
        deps.ctx.registry.setActive(participant.participantId, 'teams');

        const text = stripBotMention(activity);
        if (text.startsWith('/')) {
          const sender = findTeamsActor(deps.collective, aadObjectId);
          const stopTyping = startTyping(context, deps.options.typingIntervalMs);
          try {
            const handled = await handleCommand({
              appId: deps.bot.appId,
              participantId: participant.participantId,
              senderParticipantId: sender?.id,
              aadObjectId,
              senderName: activity.from?.name,
              conversationKey: key,
              conversationId: threadId,
              channelId,
              channelName: activity.channelData?.channel?.name,
              teamId: activity.channelData?.team?.id,
              teamName: activity.channelData?.team?.name,
              isFallback: outcome.kind === 'fallback',
              isChannel: true,
              text,
              state: deps.state,
              ctx: deps.ctx,
              options: deps.options,
              send: reply,
              sendCard,
              stopTyping,
            });
            if (handled) {
              await deps.stateStore.save(deps.state);
              return;
            }
          } finally {
            stopTyping();
          }
        }

        const message = text
          ? applyGroupPrefix(deps.options.groupSenderPrefix, activity.from?.name ?? 'Unknown', text)
          : '';
        await runTurn({
          deps,
          context,
          participantId: participant.participantId,
          key,
          text: message,
          finalTextSuffix: resolveReplyHint(deps.options.channelReplyHint, deps.bot.name),
          recordConversationId: threadId,
        });
        return;
      }
    }
  }
```

- [ ] **Step 11: Run the inbound tests and typecheck**

Run: `npx vitest run src/inbound.test.ts`
Expected: PASS.

Run: `npm run typecheck`
Expected: PASS.

- [ ] **Step 12: Run the full suite**

Run: `npm test`
Expected: PASS.

- [ ] **Step 13: Commit**

```bash
git add src/inbound.ts src/inbound.test.ts
git commit -m "feat(inbound): add standard team channel support"
```

---

### Task 7: Connector channel actions and queue keys

**Files:**
- Modify: `src/connector.ts`
- Test: `src/connector.test.ts`

**Interfaces:**
- Consumes:
  - `unsupportedChatText` from Task 1.
  - `findChannelActor` and `resolveChatParticipant` channel arguments from Task 3.
  - `threadConversationId` from Task 6.
- Produces:
  - `canDeliver` accepts `teams-channel`.
  - Channel queue key `<appId>:<threadConversationId>`.
  - Channel approval, tool, and switch actions work.
  - Supported-types rejection text matches the enabled options.

- [ ] **Step 1: Update the existing rejection tests**

In `src/connector.test.ts`, add `channels: false` to the connector options in the three tests that reject channels:

```ts
    const connector = new TeamsConnector({ stateDir: dir, transport: 'socket', channels: false }, deps, factory);
```

Apply this in:
- `returns an Adaptive Card invoke response and rejects channels, retired or foreign actors`
- `rejects tenant and conversation-type mismatches` (tool action)
- `rejects tenant and conversation-type mismatches for switch`

The expected rejection text remains `Only personal chats and group chats are supported.` because channels are disabled.

- [ ] **Step 2: Add the channel participant fixture**

In the `setup()` participant list in `src/connector.test.ts`, add:

```ts
    { id: 'team-general', name: 'General', type: 'user', tools: {}, status: 'active',
      identities: [{ connector: 'teams-channel', externalId: '19:channel@thread.tacv2' }] },
```

- [ ] **Step 3: Write the failing channel connector tests**

Append to `src/connector.test.ts` inside `describe('TeamsConnector', ...)`:

```ts
  it('can deliver to a channel participant', async () => {
    const { app, deps } = setup();
    const factory = vi.fn<TeamsAppFactory>(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-channel-deliver-'));
    const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
    await connector.start({} as never);
    try {
      expect(connector.canDeliver('team-general')).toBe(true);
      expect(connector.canDeliver('alice')).toBe(true);
    } finally {
      await connector.stop();
    }
  });

  it('accepts an approval action in a channel', async () => {
    const { app, deps } = setup();
    const factory = vi.fn<TeamsAppFactory>(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-channel-approval-'));
    const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
    const callTool = vi.fn(async () => ({
      result: { status: 'success', data: { results: [{ approvalId: 'ap-1', outcome: 'approve' }] } },
    }));
    await connector.start({ callTool } as never);
    try {
      const [entry, handlers] = factory.mock.calls[0];
      const send = vi.fn();
      const response = await handlers.onApproval(entry, {
        send,
        activity: {
          from: { aadObjectId: 'aad-1', name: 'Alice' },
          channelData: {
            tenant: { id: 't' },
            channel: { id: '19:channel@thread.tacv2', name: 'General', type: 'standard' },
            team: { id: 'team-1', name: 'Engineering' },
            replyChain: { id: 'root' },
          },
          conversation: {
            id: '19:channel@thread.tacv2;messageid=root',
            conversationType: 'channel',
          },
          value: { action: { data: {
            approvalId: 'ap-1',
            tool: 'file_write',
            argsText: '{"path":"test.txt"}',
            requesterId: 'assistant',
          } } },
        },
      } as never, 'approve');
      expect(callTool).toHaveBeenCalledWith('alice', 'approval_response', expect.objectContaining({
        approvalId: 'ap-1',
      }));
      expect(response).toHaveProperty('body.type', 'application/vnd.microsoft.card.adaptive');
    } finally {
      await connector.stop();
    }
  });

  it('uses the channel thread key for a tool action', async () => {
    const { app, deps } = setup();
    const factory = vi.fn<TeamsAppFactory>(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-channel-tool-'));
    const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
    const callTool = vi.fn(async () => ({ result: { status: 'success' }, conversationId: 'c' }));
    await connector.start({ callTool } as never);
    try {
      const key = 'app:team-general:19:channel@thread.tacv2;messageid=root';
      connector['state']!.legionConversations[key] = 'legion-1';
      const [entry, handlers] = factory.mock.calls[0];
      await handlers.onToolAction(entry, {
        send: vi.fn(),
        activity: {
          from: { aadObjectId: 'aad-1', name: 'Alice' },
          channelData: {
            tenant: { id: 't' },
            channel: { id: '19:channel@thread.tacv2', name: 'General', type: 'standard' },
            team: { id: 'team-1', name: 'Engineering' },
            replyChain: { id: 'root' },
          },
          conversation: {
            id: '19:channel@thread.tacv2;messageid=root',
            conversationType: 'channel',
          },
          replyToId: 'card-1',
          value: { action: { data: { tool: 'teams__post_reaction' } } },
        },
      } as never);
      await vi.waitFor(() => expect(callTool).toHaveBeenCalledWith(
        'alice',
        'teams__post_reaction',
        {},
        { conversationId: 'legion-1' },
      ));
    } finally {
      await connector.stop();
    }
  });

  it('uses the channel thread key for a switch action', async () => {
    const { app, deps } = setup();
    const factory = vi.fn<TeamsAppFactory>(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-channel-switch-'));
    const connector = new TeamsConnector({ stateDir: dir, transport: 'socket' }, deps, factory);
    const callTool = vi.fn(async () => ({ result: { status: 'success' }, conversationId: 'c' }));
    await connector.start({ callTool } as never);
    try {
      const key = 'app:team-general:19:channel@thread.tacv2;messageid=root';
      connector['state']!.legionConversations[key] = 'legion-1';
      const [entry, handlers] = factory.mock.calls[0];
      const response = await handlers.onConversationAction(entry, {
        send: vi.fn(),
        activity: {
          from: { aadObjectId: 'aad-1', name: 'Alice' },
          channelData: {
            tenant: { id: 't' },
            channel: { id: '19:channel@thread.tacv2', name: 'General', type: 'standard' },
            team: { id: 'team-1', name: 'Engineering' },
            replyChain: { id: 'root' },
          },
          conversation: {
            id: '19:channel@thread.tacv2;messageid=root',
            conversationType: 'channel',
          },
          value: { action: { data: { action: 'switch', offset: 0 } } },
        },
      } as never);
      expect(response).toHaveProperty('body.type', 'application/vnd.microsoft.card.adaptive');
      await vi.waitFor(() => expect(callTool).toHaveBeenCalledWith(
        'team-general',
        'list_conversations',
        expect.anything(),
      ));
    } finally {
      await connector.stop();
    }
  });
```

- [ ] **Step 4: Run the connector tests to verify they fail**

Run: `npx vitest run src/connector.test.ts`
Expected: FAIL because channels are rejected and the channel key branches are absent.

- [ ] **Step 5: Update imports**

In `src/connector.ts`, extend the identity import:

```ts
import {
  findChannelActor,
  findGroupActor,
  findTeamsActor,
  readTeamsId,
  resolveChatParticipant,
} from './identity.js';
```

Extend the inbound import:

```ts
import {
  handleInbound,
  isBotTenant,
  tenantMismatchText,
  threadConversationId,
  type TeamsContextLike,
} from './inbound.js';
```

Add:

```ts
import { unsupportedChatText } from './supported-types.js';
```

- [ ] **Step 6: Update `canDeliver`**

```ts
  canDeliver(participantId: string): boolean {
    const participant = this.deps.collective.get(participantId);
    if (participant?.identities?.some(
      (identity) =>
        identity.connector === 'teams' ||
        identity.connector === 'teams-group' ||
        identity.connector === 'teams-channel',
    )) return true;
    return this.options.fallbackUserId === participantId;
  }
```

- [ ] **Step 7: Update `queueKeyFor`**

```ts
  private queueKeyFor(bot: BotEntry, activity: TeamsContextLike['activity']): string {
    if (activity.conversation?.conversationType === 'groupChat') {
      return `${bot.appId}:${activity.conversation?.id || 'unknown'}`;
    }
    if (activity.conversation?.conversationType === 'channel') {
      return `${bot.appId}:${threadConversationId(activity) || activity.conversation?.id || 'unknown'}`;
    }
    return `${bot.appId}:${readTeamsId(activity.from) || 'unknown'}`;
  }
```

- [ ] **Step 8: Update the three supported-type guards**

In `onApproval`, `onToolAction`, and `onConversationAction`, replace:

```ts
    const conversationType = context.activity.conversation?.conversationType;
    if (conversationType !== 'personal' && !(conversationType === 'groupChat' && this.options.groupChats)) {
      return messageResponse(this.options.groupChats
        ? 'Only personal chats and group chats are supported.'
        : 'Only personal chats are supported.');
    }
```

with:

```ts
    const conversationType = context.activity.conversation?.conversationType;
    if (
      conversationType !== 'personal' &&
      !(conversationType === 'groupChat' && this.options.groupChats) &&
      !(conversationType === 'channel' && this.options.channels)
    ) {
      return messageResponse(unsupportedChatText(this.options));
    }
```

- [ ] **Step 9: Update the tool-action conversation key**

Replace the conversation-key block in `onToolAction`:

```ts
    let conversationKey: string | undefined;
    if (conversationType === 'groupChat') {
      const group = findGroupActor(this.deps.collective, teamsConversationId);
      conversationKey = group ? `${bot.appId}:${group.id}:${teamsConversationId}` : undefined;
    } else if (conversationType === 'channel') {
      const channelId = context.activity.channelData?.channel?.id?.trim();
      const channel = channelId ? findChannelActor(this.deps.collective, channelId) : undefined;
      conversationKey = channel ? `${bot.appId}:${channel.id}:${teamsConversationId}` : undefined;
    } else {
      conversationKey = `${bot.appId}:${participant.id}`;
    }
```

- [ ] **Step 10: Update the switch-action participant resolution**

In `onConversationAction`, replace:

```ts
    const isGroup = conversationType === 'groupChat';
    const teamsConversationId = context.activity.conversation?.id?.trim();
    const aadObjectId = readTeamsId(context.activity.from);
    const participant = resolveChatParticipant({
      collective: this.deps.collective,
      appId: bot.appId,
      aadObjectId,
      conversationId: teamsConversationId,
      isGroup,
      options: this.options,
    });
    if (!participant) {
      return messageResponse(isGroup ? 'This group is not registered.' : 'Not registered.');
    }
```

with:

```ts
    const isGroup = conversationType === 'groupChat';
    const isChannel = conversationType === 'channel';
    const teamsConversationId = context.activity.conversation?.id?.trim();
    const aadObjectId = readTeamsId(context.activity.from);
    const channelId = isChannel ? context.activity.channelData?.channel?.id?.trim() : undefined;
    const participant = resolveChatParticipant({
      collective: this.deps.collective,
      appId: bot.appId,
      aadObjectId,
      conversationId: teamsConversationId,
      isGroup,
      isChannel,
      channelId,
      options: this.options,
    });
    if (!participant) {
      return messageResponse(
        isChannel ? 'This channel is not registered.'
          : isGroup ? 'This group is not registered.'
            : 'Not registered.',
      );
    }
```

- [ ] **Step 11: Run the connector tests and typecheck**

Run: `npx vitest run src/connector.test.ts`
Expected: PASS.

Run: `npm run typecheck`
Expected: PASS.

- [ ] **Step 12: Run the full suite**

Run: `npm test`
Expected: PASS.

- [ ] **Step 13: Commit**

```bash
git add src/connector.ts src/connector.test.ts
git commit -m "feat(connector): handle channel actions and queue keys"
```

---

### Task 8: Channel outbound delivery

**Files:**
- Modify: `src/outbound.ts`
- Test: `src/outbound.test.ts`

**Interfaces:**
- Consumes: `ConversationRecord` channel fields from Task 2.
- Produces:
  - `teams-channel` identities are checked before `teams-group` and `teams`.
  - New proactive channel messages post at the channel top level and store a top-level channel record.
  - Mapped channel thread records deliver into their thread conversation ID.

- [ ] **Step 1: Write the failing outbound tests**

Append to `src/outbound.test.ts` inside `describe('deliverMessage', ...)`:

```ts
  it('posts a new top-level message to a channel participant', async () => {
    const s = setup(
      [
        { id: 'assistant', name: 'Assistant', type: 'agent', tools: {},
          identities: [{ connector: 'teams-bot', externalId: 'app' }] },
        { id: 'team-general', name: 'General', type: 'user', tools: {},
          identities: [{ connector: 'teams-channel', externalId: '19:channel@thread.tacv2' }] },
      ],
    );
    await deliverMessage(
      { collective: s.collective, state: s.state as never, stateStore: { save: s.save } as never,
        apps: s.apps as never, options: resolveOptions({ stateDir: '/tmp/x' }) },
      { senderId: 'assistant', recipientId: 'team-general', conversationId: 'legion-1', content: 'hello' },
    );
    expect(s.send).toHaveBeenLastCalledWith(
      '19:channel@thread.tacv2',
      expect.objectContaining({ text: 'hello' }),
    );
    expect(s.state.conversations['app:team-general:19:channel@thread.tacv2']).toMatchObject({
      conversationId: '19:channel@thread.tacv2',
      conversationType: 'channel',
      externalId: '19:channel@thread.tacv2',
      channelId: '19:channel@thread.tacv2',
    });
  });

  it('delivers a mapped channel conversation into its thread', async () => {
    const threadId = '19:channel@thread.tacv2;messageid=root';
    const s = setup(
      [
        { id: 'assistant', name: 'Assistant', type: 'agent', tools: {},
          identities: [{ connector: 'teams-bot', externalId: 'app' }] },
        { id: 'team-general', name: 'General', type: 'user', tools: {},
          identities: [{ connector: 'teams-channel', externalId: '19:channel@thread.tacv2' }] },
      ],
      {
        [`app:team-general:${threadId}`]: {
          conversationId: threadId,
          conversationType: 'channel',
          externalId: '19:channel@thread.tacv2',
          channelId: '19:channel@thread.tacv2',
          updatedAt: '2026-12-02T00:00:00.000Z',
        },
      },
    );
    s.state.legionConversationTargets['legion-1'] = `app:team-general:${threadId}`;
    await deliverMessage(
      { collective: s.collective, state: s.state as never, stateStore: { save: s.save } as never,
        apps: s.apps as never, options: resolveOptions({ stateDir: '/tmp/x' }) },
      { senderId: 'assistant', recipientId: 'team-general', conversationId: 'legion-1', content: 'hello' },
    );
    expect(s.send).toHaveBeenLastCalledWith(threadId, expect.objectContaining({ text: 'hello' }));
  });

  it('prefers a channel identity over a group identity', async () => {
    const s = setup(
      [
        { id: 'assistant', name: 'Assistant', type: 'agent', tools: {},
          identities: [{ connector: 'teams-bot', externalId: 'app' }] },
        { id: 'team-general', name: 'General', type: 'user', tools: {},
          identities: [
            { connector: 'teams-group', externalId: '19:group@thread.v2' },
            { connector: 'teams-channel', externalId: '19:channel@thread.tacv2' },
          ] },
      ],
    );
    await deliverMessage(
      { collective: s.collective, state: s.state as never, stateStore: { save: s.save } as never,
        apps: s.apps as never, options: resolveOptions({ stateDir: '/tmp/x' }) },
      { senderId: 'assistant', recipientId: 'team-general', conversationId: 'legion-1', content: 'hello' },
    );
    expect(s.send).toHaveBeenLastCalledWith(
      '19:channel@thread.tacv2',
      expect.objectContaining({ text: 'hello' }),
    );
    expect(s.state.conversations['app:team-general:19:channel@thread.tacv2']).toBeDefined();
  });
```

- [ ] **Step 2: Run the outbound tests to verify they fail**

Run: `npx vitest run src/outbound.test.ts`
Expected: FAIL because `teams-channel` is not routed and the top-level record is not created.

- [ ] **Step 3: Add the channel branch**

In `src/outbound.ts`, replace the `if (!record)` block's group branch with a channel-first branch:

```ts
  if (!record) {
    const channelIdentity = recipient?.identities?.find((i) => i.connector === 'teams-channel');
    const groupIdentity = recipient?.identities?.find((i) => i.connector === 'teams-group');
    if (channelIdentity) {
      const key = `${appId}:${message.recipientId}:${channelIdentity.externalId}`;
      record = deps.state.conversations[key] ?? {
        conversationId: channelIdentity.externalId,
        conversationType: 'channel',
        externalId: channelIdentity.externalId,
        channelId: channelIdentity.externalId,
        updatedAt: new Date().toISOString(),
      };
      deps.state.conversations[key] = record;
      recordKey = key;
    } else if (groupIdentity) {
      const key = `${appId}:${message.recipientId}:${groupIdentity.externalId}`;
      record = deps.state.conversations[key] ?? {
        conversationId: groupIdentity.externalId,
        conversationType: 'groupChat',
        externalId: groupIdentity.externalId,
        updatedAt: new Date().toISOString(),
      };
      deps.state.conversations[key] = record;
      recordKey = key;
    } else {
      const key = `${appId}:${message.recipientId}`;
      record = deps.state.conversations[key];
      recordKey = key;

      if (!record) {
        const userIdentity = recipient?.identities?.find((i) => i.connector === 'teams');
        if (userIdentity) {
          let conversation: { id: string };
          try {
            conversation = await app.api.conversations.create({
              members: [{ id: userIdentity.externalId }],
              tenantId: deps.options.tenantId,
              channelData: { tenant: { id: deps.options.tenantId } },
            });
          } catch (error) {
            const reason = describeError(error);
            console.error('Teams conversation creation failed', reason);
            return {
              status: 'failed',
              reason: `Teams conversation creation failed: ${reason}`,
            };
          }
          record = {
            conversationId: conversation.id,
            conversationType: 'personal',
            externalId: userIdentity.externalId,
            tenantId: deps.options.tenantId,
            updatedAt: new Date().toISOString(),
          };
          deps.state.conversations[key] = record;
        } else {
          for (const [candidateKey, candidate] of Object.entries(deps.state.conversations)) {
            if (
              candidateKey.startsWith(`${key}:`) &&
              (candidate.conversationType ?? 'personal') === 'personal' &&
              (!record || candidate.updatedAt > record.updatedAt)
            ) {
              record = candidate;
              recordKey = candidateKey;
            }
          }
        }
      }
    }
  }
```

- [ ] **Step 4: Run the outbound tests and typecheck**

Run: `npx vitest run src/outbound.test.ts`
Expected: PASS.

Run: `npm run typecheck`
Expected: PASS.

- [ ] **Step 5: Run the full suite**

Run: `npm test`
Expected: PASS.

- [ ] **Step 6: Commit**

```bash
git add src/outbound.ts src/outbound.test.ts
git commit -m "feat(outbound): deliver to channel participants and threads"
```

---

### Task 9: Channel tool targeting and metadata

**Files:**
- Modify: `src/tool-targets.ts`
- Modify: `src/tools.ts`
- Test: `src/tool-targets.test.ts`, `src/tools.test.ts`

**Interfaces:**
- Consumes: channel state fields from Task 2.
- Produces:
  - `resolveConversationTarget` resolves a `teams-channel` participant to a top-level channel record.
  - `teams__list_conversations` accepts `conversationType: 'channel'` and returns channel metadata.
  - `teams__send_card` with a channel `participantId` posts at the channel top level.
  - `teams__update_card` and `teams__post_reaction` work on recorded channel thread messages through their thread conversation IDs.

- [ ] **Step 1: Write the failing tool-target tests**

Append to `src/tool-targets.test.ts` inside `describe('resolveConversationTarget', ...)`:

```ts
  it('uses the channel identity conversation id and stores a top-level record', async () => {
    const channel = {
      id: 'team-general',
      identities: [{ connector: 'teams-channel', externalId: '19:channel@thread.tacv2' }],
    };
    const { deps, app } = setup({
      participants: [
        { id: 'assistant', identities: [{ connector: 'teams-bot', externalId: 'app' }] },
        channel,
      ],
    });
    expect(
      await resolveConversationTarget(deps, 'app', app, { participantId: 'team-general' }),
    ).toEqual({
      ok: true,
      value: { conversationId: '19:channel@thread.tacv2', key: 'app:team-general:19:channel@thread.tacv2' },
    });
    expect(deps.state.conversations['app:team-general:19:channel@thread.tacv2']).toMatchObject({
      conversationId: '19:channel@thread.tacv2',
      conversationType: 'channel',
      externalId: '19:channel@thread.tacv2',
      channelId: '19:channel@thread.tacv2',
    });
  });

  it('prefers a channel identity over a group identity', async () => {
    const { deps, app } = setup({
      participants: [
        { id: 'assistant', identities: [{ connector: 'teams-bot', externalId: 'app' }] },
        {
          id: 'team-mixed',
          identities: [
            { connector: 'teams-group', externalId: '19:group@thread.v2' },
            { connector: 'teams-channel', externalId: '19:channel@thread.tacv2' },
          ],
        },
      ],
    });
    expect(
      await resolveConversationTarget(deps, 'app', app, { participantId: 'team-mixed' }),
    ).toEqual({
      ok: true,
      value: { conversationId: '19:channel@thread.tacv2', key: 'app:team-mixed:19:channel@thread.tacv2' },
    });
  });

  it('resolves a recorded channel thread by conversation id', async () => {
    const threadId = '19:channel@thread.tacv2;messageid=root';
    const { deps, app } = setup({
      conversations: {
        [`app:team-general:${threadId}`]: {
          conversationId: threadId,
          conversationType: 'channel',
          externalId: '19:channel@thread.tacv2',
          channelId: '19:channel@thread.tacv2',
          updatedAt: '2026-12-02T00:00:00.000Z',
        },
      },
    });
    expect(
      await resolveConversationTarget(deps, 'app', app, { conversationId: threadId }),
    ).toEqual({
      ok: true,
      value: { conversationId: threadId, key: `app:team-general:${threadId}` },
    });
  });
```

- [ ] **Step 2: Write the failing list/tools tests**

In `src/tools.test.ts`, replace the invalid-type test's value `'channel'` with `'meeting'`:

```ts
  it('rejects an invalid conversation type', async () => {
    const s = setup();
    const result = await run(listConversationsTool(s.deps), s.context, {
      conversationType: 'meeting',
    });
    expect(result.status).toBe('error');
    expect(result.error).toContain('conversationType');
  });
```

Add a channel record to the `conversations` fixture:

```ts
    'app:team-general:19:channel@thread.tacv2;messageid=root': {
      conversationId: '19:channel@thread.tacv2;messageid=root',
      conversationType: 'channel',
      externalId: '19:channel@thread.tacv2',
      channelId: '19:channel@thread.tacv2',
      channelName: 'General',
      channelType: 'standard',
      teamId: 'team-1',
      teamName: 'Engineering',
      rootMessageId: 'root',
      updatedAt: '2026-01-03T00:00:00.000Z',
    },
```

Append to `describe('teams__list_conversations', ...)`:

```ts
  it('lists channel records with channel metadata', async () => {
    const s = setup({ conversations });
    const result = await run(listConversationsTool(s.deps), s.context, {
      conversationType: 'channel',
    });
    expect(result.status).toBe('success');
    const listed = (result.data as { conversations: Array<Record<string, unknown>> }).conversations;
    expect(listed).toHaveLength(1);
    expect(listed[0]).toMatchObject({
      conversationType: 'channel',
      externalId: '19:channel@thread.tacv2',
      channelId: '19:channel@thread.tacv2',
      channelName: 'General',
      channelType: 'standard',
      teamId: 'team-1',
      teamName: 'Engineering',
      rootMessageId: 'root',
    });
  });
```

The existing `"lists only the caller bot's conversations, newest first"` test now expects three records; update its expected keys:

```ts
    expect(listed.map((entry) => entry.key)).toEqual([
      'app:team-general:19:channel@thread.tacv2;messageid=root',
      'app:alice',
      'app:team-eng',
    ]);
```

The `caps the limit` test expects `2` from a limit of 500; update it to `3`:

```ts
    expect((capped.data as { conversations: unknown[] }).conversations).toHaveLength(3);
```

- [ ] **Step 3: Run the tool tests to verify they fail**

Run: `npx vitest run src/tool-targets.test.ts src/tools.test.ts`
Expected: FAIL because `teams-channel` is not resolved and `channel` is not accepted.

- [ ] **Step 4: Add the channel branch to `resolveConversationTarget`**

In `src/tool-targets.ts`, replace the group branch with a channel-first branch:

```ts
  const channel = participant.identities?.find((item) => item.connector === 'teams-channel');
  if (channel) {
    const key = `${appId}:${participantId}:${channel.externalId}`;
    const record = (deps.state.conversations[key] ??= {
      conversationId: channel.externalId,
      conversationType: 'channel',
      externalId: channel.externalId,
      channelId: channel.externalId,
      updatedAt: new Date().toISOString(),
    });
    return succeed({ conversationId: record.conversationId, key });
  }

  const group = participant.identities?.find((item) => item.connector === 'teams-group');
  if (group) {
    const key = `${appId}:${participantId}:${group.externalId}`;
    const record = (deps.state.conversations[key] ??= {
      conversationId: group.externalId,
      conversationType: 'groupChat',
      externalId: group.externalId,
      updatedAt: new Date().toISOString(),
    });
    return succeed({ conversationId: record.conversationId, key });
  }
```

- [ ] **Step 5: Add `channel` to the list filter**

In `src/tools.ts`, in `listConversationsTool`:

```ts
          enum: ['personal', 'groupChat', 'channel'],
```

and:

```ts
      if (
        type !== undefined &&
        type !== 'personal' &&
        type !== 'groupChat' &&
        type !== 'channel'
      ) {
        return fail(`teams__list_conversations: invalid conversationType '${String(type)}'`);
      }
```

In the mapped output, add channel metadata:

```ts
          ...(record.externalId === undefined ? {} : { externalId: record.externalId }),
          ...(record.name === undefined ? {} : { name: record.name }),
          ...(record.displayName === undefined ? {} : { displayName: record.displayName }),
          ...(record.channelId === undefined ? {} : { channelId: record.channelId }),
          ...(record.channelName === undefined ? {} : { channelName: record.channelName }),
          ...(record.channelType === undefined ? {} : { channelType: record.channelType }),
          ...(record.teamId === undefined ? {} : { teamId: record.teamId }),
          ...(record.teamName === undefined ? {} : { teamName: record.teamName }),
          ...(record.rootMessageId === undefined ? {} : { rootMessageId: record.rootMessageId }),
          updatedAt: record.updatedAt,
```

- [ ] **Step 6: Add a `teams__send_card` channel test**

Append to the `teams__send_card` describe block in `src/tools.test.ts`:

```ts
  it('posts a new top-level card to a channel participant', async () => {
    const s = setup({
      participants: [
        { id: 'assistant', identities: [{ connector: 'teams-bot', externalId: 'app' }] },
        { id: 'team-general', identities: [{ connector: 'teams-channel', externalId: '19:channel@thread.tacv2' }] },
      ],
    });
    const result = await run(sendCardTool(s.deps), s.context, {
      participantId: 'team-general',
      card: { type: 'AdaptiveCard', version: '1.4', body: [] },
    });
    expect(result.status).toBe('success');
    expect(s.sent).toHaveLength(1);
    expect(s.sent[0].conversationId).toBe('19:channel@thread.tacv2');
    expect(s.deps.state.conversations['app:team-general:19:channel@thread.tacv2']).toMatchObject({
      conversationType: 'channel',
      channelId: '19:channel@thread.tacv2',
    });
  });
```

- [ ] **Step 7: Add channel thread update and reaction tests**

Append to the `teams__post_reaction` describe block in `src/tools.test.ts`:

```ts
  it('posts a reaction on a recorded channel thread message', async () => {
    const threadId = '19:channel@thread.tacv2;messageid=root';
    const s = setup({
      conversations: {
        [`app:team-general:${threadId}`]: {
          conversationId: threadId,
          conversationType: 'channel',
          externalId: '19:channel@thread.tacv2',
          channelId: '19:channel@thread.tacv2',
          updatedAt: '2026-12-02T00:00:00.000Z',
        },
      },
    });
    recordMessage(s.deps.state, {
      appId: 'app',
      conversationId: threadId,
      activityId: 'act-msg',
      direction: 'outbound',
      legionMessageId: 'msg-1',
    }, 10);
    const result = await run(postReactionTool(s.deps), s.context, {
      messageId: 'msg-1',
      reaction: 'like',
    });
    expect(result.status).toBe('success');
    expect(s.reactions.add).toHaveBeenCalledWith(threadId, 'act-msg', 'like');
  });
```

Append to the `teams__update_card` describe block in `src/tools.test.ts`:

```ts
  it('updates a recorded channel thread card in place', async () => {
    const threadId = '19:channel@thread.tacv2;messageid=root';
    const s = setup({
      conversations: {
        [`app:team-general:${threadId}`]: {
          conversationId: threadId,
          conversationType: 'channel',
          externalId: '19:channel@thread.tacv2',
          channelId: '19:channel@thread.tacv2',
          updatedAt: '2026-12-02T00:00:00.000Z',
        },
      },
    });
    recordMessage(s.deps.state, {
      appId: 'app',
      conversationId: threadId,
      activityId: 'act-msg',
      direction: 'outbound',
      legionMessageId: 'msg-1',
    }, 10);
    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: 'msg-1',
      card: { type: 'AdaptiveCard', version: '1.4', body: [] },
    });
    expect(result.status).toBe('success');
    expect(s.sent).toHaveLength(1);
    expect(s.sent[0].conversationId).toBe(threadId);
    expect((s.sent[0].activity as { id?: string }).id).toBe('act-msg');
  });
```

- [ ] **Step 8: Run the tool tests and typecheck**

Run: `npx vitest run src/tool-targets.test.ts src/tools.test.ts`
Expected: PASS.

Run: `npm run typecheck`
Expected: PASS.

- [ ] **Step 9: Run the full suite**

Run: `npm test`
Expected: PASS.

- [ ] **Step 10: Commit**

```bash
git add src/tool-targets.ts src/tools.ts src/tool-targets.test.ts src/tools.test.ts
git commit -m "feat(tools): support channel targeting and metadata"
```

---

### Task 10: Provisioning manifest `team` scope

**Files:**
- Modify: `scripts/provision-teams-bot.mjs`
- Test: `src/provision-script.test.ts`

**Interfaces:**
- Produces:
  - App manifest `version: '1.2.0'`
  - `bots[0].scopes: ['personal', 'groupChat', 'team']`
  - `commandLists[0].scopes: ['personal', 'groupChat', 'team']`
  - No RSC permissions; `permissions` stays `['identity', 'messageTeamMembers']`

- [ ] **Step 1: Write the failing manifest test**

Create `src/provision-script.test.ts`:

```ts
import { execFileSync } from 'node:child_process';
import { mkdir, mkdtemp, readFile, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';

describe('provision-teams-bot manifest', () => {
  it('includes the team scope and version 1.2.0', async () => {
    const workspace = await mkdtemp(join(tmpdir(), 'teams-provision-'));
    const participants = join(workspace, '.legion/collective/participants');
    await mkdir(participants, { recursive: true });
    await writeFile(
      join(participants, 'assistant.json'),
      JSON.stringify({ id: 'assistant', name: 'Assistant' }),
    );

    execFileSync(process.execPath, [
      join(process.cwd(), 'scripts/provision-teams-bot.mjs'),
      '--participant', 'assistant',
      '--base-url', 'https://example.test',
      '--workspace', workspace,
      '--dry-run',
    ], { stdio: 'ignore' });

    const manifest = JSON.parse(await readFile(
      join(workspace, '.legion/teams-apps/assistant/manifest.json'),
      'utf8',
    ));
    expect(manifest.version).toBe('1.2.0');
    expect(manifest.bots[0].scopes).toEqual(['personal', 'groupChat', 'team']);
    expect(manifest.commandLists[0].scopes).toEqual(['personal', 'groupChat', 'team']);
    expect(manifest.permissions).toEqual(['identity', 'messageTeamMembers']);
  });
});
```

- [ ] **Step 2: Run the manifest test to verify it fails**

Run: `npx vitest run src/provision-script.test.ts`
Expected: FAIL because the manifest is version `1.1.0` and omits `team`.

- [ ] **Step 3: Update the manifest**

In `scripts/provision-teams-bot.mjs`, change:

```js
  version: '1.1.0',
```

to:

```js
  version: '1.2.0',
```

Change the bot scopes:

```js
  bots: [{ botId: appId, scopes: ['personal', 'groupChat', 'team'], supportsFiles: false, isNotificationOnly: false }],
```

Change the command-list scopes:

```js
      scopes: ['personal', 'groupChat', 'team'],
```

Do not add RSC permissions; keep:

```js
  permissions: ['identity', 'messageTeamMembers'],
```

- [ ] **Step 4: Run the manifest test and typecheck**

Run: `npx vitest run src/provision-script.test.ts`
Expected: PASS.

Run: `npm run typecheck`
Expected: PASS.

- [ ] **Step 5: Commit**

```bash
git add scripts/provision-teams-bot.mjs src/provision-script.test.ts
git commit -m "feat(provisioning): add team scope to the app manifest"
```

---

### Task 11: Documentation and full verification

**Files:**
- Modify: `README.md`
- Modify: `docs/deploy.md`

**Interfaces:** none (documentation only).

- [ ] **Step 1: Update the README introduction**

Replace the first sentence:

```md
The Teams connector exposes [Legion](https://github.com/Prograde-Labs/legion) participants as individual Teams bots for personal 1:1 chats, group chats, and standard team channels. It supports text, conversation continuity, pairing, approval cards, and channel threads. Private and shared channels are not supported. Messages, installs, and approval actions must report the tenant configured in the bot's credentials.
```

- [ ] **Step 2: Add the channel options**

In the options table, after `groupSenderPrefix`, add:

```md
| `channels` | `true` | Enable standard team-channel participation. |
| `channelReplyHint` | `"Reply with @{bot} to continue this thread."` | Suffix appended to the final text of channel turns; `{bot}` expands to the bot name, and `null` disables it. |
```

- [ ] **Step 3: Update the streaming paragraph**

Replace:

```md
Teams streaming is supported in 1:1 and group chats; team channels are not supported.
```

with:

```md
Teams streaming is supported in 1:1 chats, group chats, and standard team channels. Channel turns are serialized per thread.
```

- [ ] **Step 4: Add the channel identity paragraph**

After the group-chat paragraph (the one beginning `Group chats are modelled as one Legion`), add:

```md
Standard team channels are modelled as one Legion `user` participant with a `teams-channel` identity whose `externalId` is `channelData.channel.id`. Each channel thread is a separate Legion conversation keyed by the channel ID and the thread root message ID. The connector does not request RSC, so Teams delivers only channel messages that @mention the bot; a channel reply ends with `channelReplyHint` so users know to @mention the bot again. Card buttons and other invokes reach the bot without an @mention. Private and shared channels are rejected; only standard channels are supported. With `auto-provision`, the participant ID is `teams-channel-<channel-name>-<hash>` and the display name is `#<channel> (<team>)`.
```

- [ ] **Step 5: Update the outbound section**

Replace the first paragraph of `## Outbound initiation`:

```md
A participant that owns a `teams-bot` identity can start a conversation with an existing Teams participant using `communicate({ to, message })`. The target must already exist in the collective with a `teams` (personal), `teams-group` (group chat), or `teams-channel` (standard channel) identity. A new proactive channel message starts a top-level post in the channel; if the Legion conversation is mapped to a channel thread, the message is delivered into that thread. The connector reports `delivered`, `not-reachable`, or `failed`; `accepted` is part of the core contract but Teams never emits it. A failed send makes the synchronous `communicate` call return an error with a sanitized reason.
```

Add after the thread-learning paragraph:

```md
Cold outreach to a channel requires the channel participant to already exist with a `teams-channel` identity. It is created by the first @mention (pairing or auto-provision) or by manual pairing. Proactive messages before the first mention are best-effort and depend on the bot being installed in the team.
```

- [ ] **Step 6: Update the tools table**

Change the `teams__list_conversations` row:

```md
| `teams__list_conversations` | optional `conversationType` (`personal`, `groupChat`, or `channel`), optional `limit` (1–200, default 50) | List the Teams conversations known to the caller's bot, most recently updated first. Channel records include `channelId`, `channelName`, `channelType`, `teamId`, `teamName`, and `rootMessageId` when present. |
```

Update the `teams__send_card` row to mention channel behavior:

```md
| `teams__send_card` | `card` (required Adaptive Card object, schema 1.4+), exactly one of `participantId` or `conversationId`, optional `fallbackText`, optional `aiLabel`, optional `buttons` | Send an Adaptive Card. A `teams-channel` `participantId` starts a top-level channel post; a recorded channel thread `conversationId` posts into that thread. Cards larger than `maxCardBytes` are rejected. Buttons run granted tools as the clicking user. Returns the conversation and activity IDs. |
```

- [ ] **Step 7: Update the commands section**

In the command list, add:

```md
- In a channel, `/new`, `/switch`, `/compact`, and `/context` act on the current channel thread; `/pair` runs as the registered human who typed it.
```

- [ ] **Step 8: Update the manifest paragraph**

Replace:

```md
The manifest is version `1.1.0` and includes a `commandLists` entry for personal and group chats. Existing installs do not show the command list until the app package is updated in Teams; rerun the provisioning script for each bot and upload or update the generated package.
```

with:

```md
The manifest is version `1.2.0` and includes `personal`, `groupChat`, and `team` scopes for both the bot and its command list. It declares no RSC permissions. Existing installs must be re-uploaded or upgraded to gain the `team` scope and become installable in a team; rerun the provisioning script for each bot and upload or update the generated package.
```

- [ ] **Step 9: Update `docs/deploy.md`**

Replace the channel sentence in the tenant paragraph:

```md
The connector accepts personal chats, group chats, and standard team channels, and checks that incoming messages, install events, and approval actions match the tenant in the bot's credentials. Private and shared channels are rejected. Setting `groupChats: false` disables group chats and `channels: false` disables channels. With shared fallback enabled, inbound personal threads are isolated per Teams sender, inbound group threads per conversation, and inbound channel threads per channel thread; proactive routing uses the Legion conversation target map, then an exact participant route, then the last active fallback chat.
```

Replace the manifest paragraph:

```md
The generated Teams app manifest is version `1.2.0` and advertises the `/new`, `/switch`, `/compact`, `/context`, `/whoami`, `/pair`, and `/help` commands. It includes `personal`, `groupChat`, and `team` scopes and no RSC permissions. Updating an existing install requires uploading the new package (or updating the app) in Teams; the command list and `team` scope are not picked up from a bot restart alone.
```

- [ ] **Step 10: Run the full verification**

```bash
npm test
npm run typecheck
npm run build
```

Expected: PASS for all three.

- [ ] **Step 11: Confirm the final diff and commit**

```bash
git status -sb
git diff --check
git add README.md docs/deploy.md
git commit -m "docs(teams): document standard channel support"
```

---

## Live verification (after the unit suite is green)

Use a real standard Teams channel and the bot installed with the `1.2.0` manifest:

- [ ] @mention the bot in a top-level channel post; confirm the reply lands in a thread under that post.
- [ ] Reply in that thread with `@<bot>`; confirm the bot continues the same Legion conversation and appends the reply hint.
- [ ] Post a reply without an @mention; confirm the bot stays silent (no RSC).
- [ ] Run `/new`, `/switch`, `/compact`, `/context`, `/whoami`, `/help`, and `/pair` in a channel thread.
- [ ] Trigger an approval; confirm the card appears in the thread and an approval click resumes into the same thread.
- [ ] Use `teams__send_card` with the channel participant; confirm a new top-level post. Use it with a recorded thread ID; confirm it posts into that thread.
- [ ] Use `teams__update_card` and `teams__post_reaction` on a recorded channel thread message.
- [ ] Confirm a private or shared channel returns `Only standard channels are supported.`
