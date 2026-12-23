# Teams Outbound Mentions Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Let Legion participants render real Teams @mentions in group-chat/channel text and Adaptive Cards by resolving `@participantId` and unique `@Display Name` tokens locally against active `teams` identities.

**Architecture:** Add a pure `src/mentions.ts` module for token resolution, entity creation, mention-safe chunking, and Adaptive Card field expansion. Thread an optional mention context through inbound turns, streaming/plain replies, proactive delivery, resumed approvals, and card tools. Card size validation runs after expansion. System-generated content and personal chats bypass expansion.

**Tech Stack:** TypeScript ESM/NodeNext, Node >=22.12.0, `@microsoft/teams.api` 2.2.1, `@microsoft/teams.cards` 2.2.1, Vitest 2.1.0.

**Spec:** [docs/specs/2026-12-23-teams-outbound-mentions-design.md](../../specs/2026-12-23-teams-outbound-mentions-design.md)

## Global Constraints

- Work in `threads/2026-12-23-teams-outbound-mentions/legion-connector-teams` on `feat/teams-outbound-mentions`; base commit is `2924199 docs(teams): specify outbound mentions`.
- Connector-only: no Legion core, connector option, state schema/migration, or state version changes.
- Resolve mentions only for `groupChat` and `channel`; `personal` and missing/unknown conversation types remain literal.
- Eligible targets are active participants (`(status ?? 'active') === 'active'`) with a non-empty `teams` identity `externalId`; use `name?.trim() || id` as the display label.
- Syntax: exact `@participantId` first, then unique case-insensitive `@Display Name` with longest names first; `\@` escapes a literal `@`; unknown, ambiguous, retired, and non-Teams tokens stay literal.
- Mention wire format: body `<at>{escapedLabel}</at>`; message entity `{ type: 'mention', text: '<at>...</at>', mentioned: { id, name, role: 'user' } }`; card entities live under `msteams.entities`.
- HTML-escape `&`, `<`, and `>` in the label used inside `<at>...</at>`; the entity `text` must match the inserted markup exactly.
- System text/cards (errors, timeout, rejected/status messages, commands, channel reply hints, approval cards, account-review cards) are never mention-resolved.
- Keep `maxCardBytes` validation after mention expansion; preserve button validation/action cap and existing send/retry/fallback behavior.
- Node >=22.12.0; Teams packages pinned to 2.2.1.
- Connector test command: `npm test`; single file: `npx vitest run src/<file>.test.ts`; typecheck: `npm run typecheck`; build: `npm run build`.
- Commit after every task. Never commit `node_modules`, `dist`, or secrets.

---

### Task 0: Workspace setup and baseline

**Files:**
- None (environment only).

- [ ] **Step 1: Link dependencies if the worktree has no `node_modules`**

```bash
cd /home/chris/workspace/threads/2026-12-23-teams-outbound-mentions/legion-connector-teams
test -e node_modules || ln -s ../../../repos/legion-connector-teams/node_modules node_modules
```

- [ ] **Step 2: Verify the baseline suite and typecheck**

```bash
npm test
npm run typecheck
```

Expected: PASS. Do not begin implementation if the baseline is red.

- [ ] **Step 3: Confirm the branch**

```bash
git status -sb
```

Expected: `## feat/teams-outbound-mentions...github/main [ahead 1]` (the committed spec is the only ahead commit).

---

### Task 1: Add the mention parser, resolver, chunking, and card preparation module

**Files:**
- Create: `src/mentions.ts`
- Test: `src/mentions.test.ts`

**Interfaces:**
- Consumes: `CollectiveLike`/`DirectoryParticipant` from `src/directory.ts`, `ConversationType` from `src/state.ts`, `chunkMarkdown` from `src/render.ts`, `MessageActivityInput` from `@microsoft/teams.api`.
- Produces:
  - `MentionEntity`, `PreparedText`, `MentionContext`
  - `prepareText(text, collective, conversationType): PreparedText`
  - `prepareChunks(text, maxChars, collective, conversationType): PreparedText[]`
  - `prepareCard(card, collective, conversationType): Record<string, unknown>`
  - `addMentionEntities(activity, mentions): void`
  - `escapeMentionLabel(label): string`
  - `buildMentionEntity(label, externalId): MentionEntity`

- [ ] **Step 1: Write the failing mention tests**

Create `src/mentions.test.ts`:

```ts
import { describe, expect, it } from 'vitest';
import { MessageActivityInput } from '@microsoft/teams.api';
import type { CollectiveLike, DirectoryParticipant } from './directory.js';
import { chunkMarkdown } from './render.js';
import {
  addMentionEntities,
  buildMentionEntity,
  escapeMentionLabel,
  prepareCard,
  prepareChunks,
  prepareText,
} from './mentions.js';

function collective(participants: DirectoryParticipant[]): CollectiveLike {
  return {
    list: () => participants,
    get: (id) => participants.find((participant) => participant.id === id),
    findByIdentity: () => undefined,
  };
}

const bob: DirectoryParticipant = {
  id: 'bob',
  name: 'Bob',
  status: 'active',
  identities: [{ connector: 'teams', externalId: 'aad-bob' }],
};
const alice: DirectoryParticipant = {
  id: 'alice',
  name: 'Alice',
  status: 'active',
  identities: [{ connector: 'teams', externalId: 'aad-alice' }],
};
const bobMention = {
  type: 'mention',
  text: '<at>Bob</at>',
  mentioned: { id: 'aad-bob', name: 'Bob', role: 'user' },
};

describe('prepareText', () => {
  it('resolves an exact participant id to a Teams mention entity', () => {
    expect(prepareText('Hi @bob!', collective([bob]), 'groupChat')).toEqual({
      text: 'Hi <at>Bob</at>!',
      mentions: [bobMention],
    });
  });

  it('resolves unique display names case-insensitively and prefers longer names', () => {
    const bobSmith: DirectoryParticipant = {
      id: 'bob-smith',
      name: 'Bob Smith',
      status: 'active',
      identities: [{ connector: 'teams', externalId: 'aad-bob-smith' }],
    };
    const robert: DirectoryParticipant = {
      id: 'robert',
      name: 'Robert',
      status: 'active',
      identities: [{ connector: 'teams', externalId: 'aad-robert' }],
    };
    expect(
      prepareText('@BOB SMITH and @robert', collective([bobSmith, robert]), 'channel'),
    ).toEqual({
      text: '<at>Bob Smith</at> and <at>Robert</at>',
      mentions: [
        {
          type: 'mention',
          text: '<at>Bob Smith</at>',
          mentioned: { id: 'aad-bob-smith', name: 'Bob Smith', role: 'user' },
        },
        {
          type: 'mention',
          text: '<at>Robert</at>',
          mentioned: { id: 'aad-robert', name: 'Robert', role: 'user' },
        },
      ],
    });
  });

  it('prefers an exact participant id when an id and display name collide', () => {
    const first: DirectoryParticipant = {
      id: 'alice',
      name: 'Alice',
      status: 'active',
      identities: [{ connector: 'teams', externalId: 'aad-id' }],
    };
    const second: DirectoryParticipant = {
      id: 'other',
      name: 'alice',
      status: 'active',
      identities: [{ connector: 'teams', externalId: 'aad-name' }],
    };
    expect(prepareText('@alice', collective([first, second]), 'groupChat')).toEqual({
      text: '<at>Alice</at>',
      mentions: [{
        type: 'mention',
        text: '<at>Alice</at>',
        mentioned: { id: 'aad-id', name: 'Alice', role: 'user' },
      }],
    });
  });

  it('leaves unknown, ambiguous, retired, and non-Teams tokens literal', () => {
    const alexA: DirectoryParticipant = {
      id: 'alex-a', name: 'Alex', status: 'active',
      identities: [{ connector: 'teams', externalId: 'aad-a' }],
    };
    const alexB: DirectoryParticipant = {
      id: 'alex-b', name: 'Alex', status: 'active',
      identities: [{ connector: 'teams', externalId: 'aad-b' }],
    };
    const retired: DirectoryParticipant = {
      id: 'old', name: 'Old', status: 'retired',
      identities: [{ connector: 'teams', externalId: 'aad-old' }],
    };
    const groupOnly: DirectoryParticipant = {
      id: 'team-eng', name: 'Engineering',
      identities: [{ connector: 'teams-group', externalId: '19:g' }],
    };
    const noTeams: DirectoryParticipant = { id: 'noteams', name: 'No Teams' };
    expect(
      prepareText(
        '@ghost @Alex @old @team-eng @noteams @bob',
        collective([alexA, alexB, retired, groupOnly, noTeams, bob]),
        'groupChat',
      ),
    ).toEqual({
      text: '@ghost @Alex @old @team-eng @noteams <at>Bob</at>',
      mentions: [bobMention],
    });
  });

  it('preserves email addresses and enforces token boundaries', () => {
    const bobby: DirectoryParticipant = {
      id: 'bobby', name: 'Bobby', status: 'active',
      identities: [{ connector: 'teams', externalId: 'aad-bobby' }],
    };
    expect(
      prepareText(
        'bob@example.com (@bob) @bobby. @bobby-suffix',
        collective([bob, bobby]),
        'groupChat',
      ),
    ).toEqual({
      text: 'bob@example.com (<at>Bob</at>) <at>Bobby</at>. @bobby-suffix',
      mentions: [
        bobMention,
        {
          type: 'mention',
          text: '<at>Bobby</at>',
          mentioned: { id: 'aad-bobby', name: 'Bobby', role: 'user' },
        },
      ],
    });
  });

  it('unescapes escaped @ without creating a mention and preserves other backslashes', () => {
    expect(prepareText('\\@bob and \\\\@bob and @bob', collective([bob]), 'groupChat')).toEqual({
      text: '@bob and \\@bob and <at>Bob</at>',
      mentions: [bobMention],
    });
  });

  it('escapes HTML metacharacters in mention labels and matches entity text', () => {
    const special: DirectoryParticipant = {
      id: 'special',
      name: 'Alice & <Bob>',
      status: 'active',
      identities: [{ connector: 'teams', externalId: 'aad-special' }],
    };
    const result = prepareText('@special', collective([special]), 'groupChat');
    expect(result.text).toBe('<at>Alice &amp; &lt;Bob&gt;</at>');
    expect(result.mentions).toEqual([{
      type: 'mention',
      text: '<at>Alice &amp; &lt;Bob&gt;</at>',
      mentioned: { id: 'aad-special', name: 'Alice & <Bob>', role: 'user' },
    }]);
    expect(escapeMentionLabel('A & <B>')).toBe('A &amp; &lt;B&gt;');
  });

  it('deduplicates repeated mentions of the same participant', () => {
    const result = prepareText('@bob @bob! @bob', collective([bob]), 'groupChat');
    expect(result.text).toBe('<at>Bob</at> <at>Bob</at>! <at>Bob</at>');
    expect(result.mentions).toEqual([bobMention]);
  });

  it('disables resolution for personal or missing conversation types and enables group/channel', () => {
    const c = collective([bob]);
    expect(prepareText('Hi @bob', c, 'personal')).toEqual({ text: 'Hi @bob', mentions: [] });
    expect(prepareText('Hi @bob', c, undefined)).toEqual({ text: 'Hi @bob', mentions: [] });
    expect(prepareText('Hi \\@bob', c, 'personal')).toEqual({ text: 'Hi \\@bob', mentions: [] });
    expect(prepareText('Hi @bob', c, 'groupChat').mentions).toHaveLength(1);
    expect(prepareText('Hi @bob', c, 'channel').mentions).toHaveLength(1);
  });
});

describe('prepareChunks', () => {
  it('keeps mention tokens atomic while chunking and scopes entities per chunk', () => {
    const bobSmith: DirectoryParticipant = {
      id: 'bob-smith', name: 'Bob Smith', status: 'active',
      identities: [{ connector: 'teams', externalId: 'aad-bob-smith' }],
    };
    expect(prepareChunks('Hi @Bob Smith', 6, collective([bobSmith]), 'groupChat')).toEqual([
      { text: 'Hi ', mentions: [] },
      {
        text: '<at>Bob Smith</at>',
        mentions: [{
          type: 'mention',
          text: '<at>Bob Smith</at>',
          mentioned: { id: 'aad-bob-smith', name: 'Bob Smith', role: 'user' },
        }],
      },
    ]);
  });

  it('preserves existing chunk boundaries when no mention tokens resolve', () => {
    const text = 'Hello world again';
    expect(prepareChunks(text, 8, collective([bob]), 'groupChat').map((chunk) => chunk.text))
      .toEqual(chunkMarkdown(text, 8));
  });
});

describe('prepareCard', () => {
  it('expands TextBlock and FactSet fields without mutating the input', () => {
    const bobSmith: DirectoryParticipant = {
      id: 'bob-smith', name: 'Bob Smith', status: 'active',
      identities: [{ connector: 'teams', externalId: 'aad-bob-smith' }],
    };
    const carol: DirectoryParticipant = {
      id: 'carol', name: 'Carol Jones', status: 'active',
      identities: [{ connector: 'teams', externalId: 'aad-carol' }],
    };
    const input: Record<string, unknown> = {
      type: 'AdaptiveCard',
      version: '1.4',
      msteams: {
        width: 'full',
        entities: [{
          type: 'mention',
          text: '<at>Existing</at>',
          mentioned: { id: 'existing', name: 'Existing' },
        }],
      },
      body: [
        { type: 'TextBlock', text: 'Hi @bob' },
        { type: 'FactSet', facts: [{ title: 'Owner', value: '@alice' }] },
        { type: 'Container', items: [{ type: 'TextBlock', text: 'CC @Carol Jones' }] },
      ],
      actions: [{ type: 'Action.Execute', title: '@bob', data: { note: '@bob' } }],
    };
    const prepared = prepareCard(input, collective([bob, alice, bobSmith, carol]), 'groupChat');
    expect(prepared).not.toBe(input);
    expect(prepared.body).toEqual([
      { type: 'TextBlock', text: 'Hi <at>Bob</at>' },
      { type: 'FactSet', facts: [{ title: 'Owner', value: '<at>Alice</at>' }] },
      { type: 'Container', items: [{ type: 'TextBlock', text: 'CC <at>Carol Jones</at>' }] },
    ]);
    expect(prepared.msteams).toEqual({
      width: 'full',
      entities: [
        {
          type: 'mention',
          text: '<at>Existing</at>',
          mentioned: { id: 'existing', name: 'Existing' },
        },
        {
          type: 'mention',
          text: '<at>Bob</at>',
          mentioned: { id: 'aad-bob', name: 'Bob', role: 'user' },
        },
        {
          type: 'mention',
          text: '<at>Alice</at>',
          mentioned: { id: 'aad-alice', name: 'Alice', role: 'user' },
        },
        {
          type: 'mention',
          text: '<at>Carol Jones</at>',
          mentioned: { id: 'aad-carol', name: 'Carol Jones', role: 'user' },
        },
      ],
    });
    expect((input.body as Array<{ text?: string }>)[0].text).toBe('Hi @bob');
    expect((input.msteams as { entities: unknown[] }).entities).toHaveLength(1);
    expect(prepared.actions).toEqual([
      { type: 'Action.Execute', title: '@bob', data: { note: '@bob' } },
    ]);
  });

  it('leaves cards unchanged for personal chats', () => {
    const card = {
      type: 'AdaptiveCard',
      version: '1.4',
      body: [{ type: 'TextBlock', text: 'Hi @bob' }],
    };
    expect(prepareCard(card, collective([bob]), 'personal')).toBe(card);
  });
});

describe('mention entities', () => {
  it('adds mention entities alongside existing activity entities and deduplicates', () => {
    const activity = new MessageActivityInput('Hi <at>Bob</at>');
    activity.addAiGenerated();
    const entity = buildMentionEntity('Bob', 'aad-bob');
    addMentionEntities(activity, [entity, entity]);
    addMentionEntities(activity, [entity]);
    expect(activity.entities).toEqual([
      expect.objectContaining({ additionalType: ['AIGeneratedContent'] }),
      entity,
    ]);
  });
});
```

- [ ] **Step 2: Run the focused test to verify it fails**

Run: `npx vitest run src/mentions.test.ts`

Expected: FAIL because `src/mentions.ts` does not exist.

- [ ] **Step 3: Implement `src/mentions.ts`**

```ts
import type { MessageActivityInput } from '@microsoft/teams.api';
import type { CollectiveLike } from './directory.js';
import { chunkMarkdown } from './render.js';
import type { ConversationType } from './state.js';

export interface MentionEntity {
  type: 'mention';
  text: string;
  mentioned: { id: string; name: string; role: 'user' };
}

export interface PreparedText {
  text: string;
  mentions: MentionEntity[];
}

export interface MentionContext {
  collective: CollectiveLike;
  conversationType?: ConversationType;
}

interface EligibleParticipant {
  id: string;
  label: string;
  externalId: string;
}

interface DisplayNameEntry {
  nameLower: string;
  nameLength: number;
  participants: EligibleParticipant[];
}

interface MentionLookup {
  byId: Map<string, EligibleParticipant>;
  names: DisplayNameEntry[];
}

type ScanAction =
  | { kind: 'escaped'; end: number }
  | { kind: 'mention'; end: number; participant: EligibleParticipant };

const TOKEN_CONTINUATION = /[\p{L}\p{N}_-]/u;
const EMAIL_LOCAL = /[\p{L}\p{N}._%+-]/u;
const PARTICIPANT_ID_TEXT = /^[A-Za-z0-9][A-Za-z0-9_-]*/;
const CARD_SCAN_SKIP = new Set(['actions', 'data', 'msteams']);

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function supportsMentions(conversationType: string | undefined): boolean {
  return conversationType === 'groupChat' || conversationType === 'channel';
}

function eligibleParticipants(collective: CollectiveLike): EligibleParticipant[] {
  const eligible: EligibleParticipant[] = [];
  for (const participant of collective.list()) {
    if ((participant.status ?? 'active') !== 'active') continue;
    const identity = participant.identities?.find(
      (item) => item.connector === 'teams' && item.externalId.trim() !== '',
    );
    const externalId = identity?.externalId.trim();
    if (!externalId) continue;
    const label = participant.name?.trim() || participant.id.trim();
    if (!label) continue;
    eligible.push({ id: participant.id, label, externalId });
  }
  return eligible;
}

function buildLookup(collective: CollectiveLike): MentionLookup {
  const eligible = eligibleParticipants(collective);
  const byId = new Map<string, EligibleParticipant>();
  const byName = new Map<string, EligibleParticipant[]>();
  for (const participant of eligible) {
    byId.set(participant.id, participant);
    const key = participant.label.toLowerCase();
    const list = byName.get(key) ?? [];
    list.push(participant);
    byName.set(key, list);
  }
  const names: DisplayNameEntry[] = [...byName.entries()]
    .map(([nameLower, participants]) => ({
      nameLower,
      nameLength: participants[0].label.length,
      participants,
    }))
    .sort((left, right) => right.nameLength - left.nameLength);
  return { byId, names };
}

function isContinuation(char: string | undefined): boolean {
  return char !== undefined && TOKEN_CONTINUATION.test(char);
}

function isEmailBoundary(text: string, index: number): boolean {
  return index === 0 || !EMAIL_LOCAL.test(text[index - 1]);
}

function findMentionEnd(
  text: string,
  atIndex: number,
  lookup: MentionLookup,
): { participant: EligibleParticipant; end: number } | undefined {
  const start = atIndex + 1;
  const idMatch = PARTICIPANT_ID_TEXT.exec(text.slice(start));
  if (idMatch) {
    const candidate = idMatch[0];
    const end = start + candidate.length;
    if (!isContinuation(text[end])) {
      const participant = lookup.byId.get(candidate);
      if (participant) return { participant, end };
    }
  }
  for (const entry of lookup.names) {
    const end = start + entry.nameLength;
    const candidate = text.slice(start, end);
    if (candidate.toLowerCase() !== entry.nameLower) continue;
    if (isContinuation(text[end])) continue;
    if (entry.participants.length !== 1) return undefined;
    return { participant: entry.participants[0], end };
  }
  return undefined;
}

function scanAt(text: string, index: number, lookup: MentionLookup): ScanAction | undefined {
  if (text[index] === '\\' && text[index + 1] === '@') {
    return { kind: 'escaped', end: index + 2 };
  }
  if (text[index] !== '@') return undefined;
  if (!isEmailBoundary(text, index)) return undefined;
  const resolved = findMentionEnd(text, index, lookup);
  if (!resolved) return undefined;
  return { kind: 'mention', end: resolved.end, participant: resolved.participant };
}

export function escapeMentionLabel(label: string): string {
  return label
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;');
}

export function buildMentionEntity(label: string, externalId: string): MentionEntity {
  return {
    type: 'mention',
    text: `<at>${escapeMentionLabel(label)}</at>`,
    mentioned: { id: externalId, name: label, role: 'user' },
  };
}

function mentionKey(entity: MentionEntity): string {
  return `${entity.text}\u0000${entity.mentioned.id}`;
}

function prepareWithLookup(
  text: string,
  lookup: MentionLookup,
  entities: Map<string, MentionEntity>,
): string {
  let output = '';
  let index = 0;
  while (index < text.length) {
    const action = scanAt(text, index, lookup);
    if (!action) {
      output += text[index];
      index += 1;
      continue;
    }
    if (action.kind === 'escaped') {
      output += '@';
      index = action.end;
      continue;
    }
    const entity = buildMentionEntity(action.participant.label, action.participant.externalId);
    output += entity.text;
    const key = mentionKey(entity);
    if (!entities.has(key)) entities.set(key, entity);
    index = action.end;
  }
  return output;
}

export function prepareText(
  text: string,
  collective: CollectiveLike,
  conversationType: ConversationType | undefined,
): PreparedText {
  if (!supportsMentions(conversationType)) return { text, mentions: [] };
  const lookup = buildLookup(collective);
  const entities = new Map<string, MentionEntity>();
  return {
    text: prepareWithLookup(text, lookup, entities),
    mentions: [...entities.values()],
  };
}

export function addMentionEntities(
  activity: MessageActivityInput,
  mentions: MentionEntity[],
): void {
  if (!mentions.length) return;
  const existing = new Set<string>();
  for (const entity of activity.entities ?? []) {
    if (entity.type === 'mention') {
      existing.add(`${entity.text ?? ''}\u0000${entity.mentioned.id}`);
    }
  }
  for (const mention of mentions) {
    const key = mentionKey(mention);
    if (existing.has(key)) continue;
    existing.add(key);
    activity.addEntity(mention);
  }
}

function prepareCardNode(
  value: unknown,
  lookup: MentionLookup,
  entities: Map<string, MentionEntity>,
): void {
  if (Array.isArray(value)) {
    for (const item of value) prepareCardNode(item, lookup, entities);
    return;
  }
  if (!isRecord(value)) return;
  if (value.type === 'TextBlock' && typeof value.text === 'string') {
    value.text = prepareWithLookup(value.text, lookup, entities);
  }
  if (value.type === 'FactSet' && Array.isArray(value.facts)) {
    for (const fact of value.facts) {
      if (!isRecord(fact)) continue;
      if (typeof fact.title === 'string') {
        fact.title = prepareWithLookup(fact.title, lookup, entities);
      }
      if (typeof fact.value === 'string') {
        fact.value = prepareWithLookup(fact.value, lookup, entities);
      }
    }
  }
  for (const [key, child] of Object.entries(value)) {
    if (CARD_SCAN_SKIP.has(key)) continue;
    if (Array.isArray(child) || isRecord(child)) prepareCardNode(child, lookup, entities);
  }
}

export function prepareCard(
  card: Record<string, unknown>,
  collective: CollectiveLike,
  conversationType: ConversationType | undefined,
): Record<string, unknown> {
  if (!supportsMentions(conversationType)) return card;
  const clone = structuredClone(card);
  const lookup = buildLookup(collective);
  const entities = new Map<string, MentionEntity>();
  prepareCardNode(clone, lookup, entities);
  if (entities.size > 0) {
    const msteams = isRecord(clone.msteams) ? clone.msteams : {};
    const existing = Array.isArray(msteams.entities) ? msteams.entities : [];
    clone.msteams = { ...msteams, entities: [...existing, ...entities.values()] };
  }
  return clone;
}

function atomicSpans(
  text: string,
  collective: CollectiveLike,
): Array<{ start: number; end: number }> {
  const lookup = buildLookup(collective);
  const spans: Array<{ start: number; end: number }> = [];
  let index = 0;
  while (index < text.length) {
    const action = scanAt(text, index, lookup);
    if (!action) {
      index += 1;
      continue;
    }
    spans.push({ start: index, end: action.end });
    index = action.end;
  }
  return spans;
}

function chunkTextAtomic(
  text: string,
  limit: number,
  spans: Array<{ start: number; end: number }>,
): string[] {
  const chunks: string[] = [];
  let offset = 0;
  while (offset < text.length) {
    const base = chunkMarkdown(text.slice(offset), limit)[0];
    if (!base) break;
    let cut = offset + base.length;
    const span = spans.find((item) => item.start < cut && cut < item.end);
    if (span) cut = span.start > offset ? span.start : span.end;
    chunks.push(text.slice(offset, cut));
    offset = cut;
  }
  return chunks;
}

export function prepareChunks(
  text: string,
  maxChars: number,
  collective: CollectiveLike,
  conversationType: ConversationType | undefined,
): PreparedText[] {
  const limit = Number.isFinite(maxChars) ? Math.max(1, Math.floor(maxChars)) : 1;
  if (!supportsMentions(conversationType)) {
    return chunkMarkdown(text, maxChars).map((chunk) => ({ text: chunk, mentions: [] }));
  }
  const spans = atomicSpans(text, collective);
  const chunks = spans.length === 0
    ? chunkMarkdown(text, maxChars)
    : chunkTextAtomic(text, limit, spans);
  return chunks.map((chunk) => prepareText(chunk, collective, conversationType));
}
```

- [ ] **Step 4: Run the focused tests and typecheck**

Run: `npx vitest run src/mentions.test.ts && npm run typecheck`

Expected: PASS for all new mention tests and typecheck.

- [ ] **Step 5: Commit**

```bash
git add src/mentions.ts src/mentions.test.ts
git commit -m "feat(teams): add outbound mention preparation"
```

---

### Task 2: Resolve mentions in inbound text replies and streaming

**Files:**
- Modify: `src/communicate.ts`
- Test: `src/communicate.test.ts`

**Interfaces:**
- Consumes: `MentionContext`, `PreparedText`, `prepareText`, `addMentionEntities` from `src/mentions.ts`.
- Produces: optional `CommunicateDeps.mentions?: MentionContext`; prepared agent text for plain sends, streamed segment replay, final responses, and channel-hint updates.

- [ ] **Step 1: Update the stream fake and add failing communicate mention tests**

In `src/communicate.test.ts`, extend `fakeStream()` so emitted `MessageActivityInput` objects are captured while preserving existing string assertions:

```ts
function fakeStream() {
  const stream = {
    emitted: [] as string[],
    activities: [] as MessageActivityInput[],
    messages: [] as string[],
    updates: [] as string[],
    open: '',
    closes: 0,
    clears: 0,
    closeTimes: [] as number[],
    failCloseOnce: false,
    closeError: undefined as unknown,
    closeUndefinedOnce: false,
    hangCloseMs: 0,
    emit(activity: MessageActivityInput | string) {
      const text = typeof activity === 'string' ? activity : activity.text ?? '';
      stream.emitted.push(text);
      stream.open += text;
      if (typeof activity !== 'string') stream.activities.push(activity);
    },
    update(text: string) {
      stream.updates.push(text);
    },
    clearText() {
      stream.clears++;
      stream.open = '';
      stream.emitted.length = 0;
      stream.activities.length = 0;
    },
    async close() {
      stream.closes++;
      stream.closeTimes.push(Date.now());
      if (stream.hangCloseMs) await new Promise((resolve) => setTimeout(resolve, stream.hangCloseMs));
      if (stream.closeError !== undefined) {
        const error = stream.closeError;
        stream.closeError = undefined;
        throw error;
      }
      if (stream.closeUndefinedOnce) {
        stream.closeUndefinedOnce = false;
        return undefined;
      }
      if (stream.failCloseOnce) {
        stream.failCloseOnce = false;
        throw new Error('Bearer secret-token');
      }
      const text = stream.open;
      stream.open = '';
      if (text) stream.messages.push(text);
      return { id: `m${stream.closes}` };
    },
  };
  return stream;
}
```

Add `import type { CollectiveLike } from './directory.js';` and these helpers beside the existing `options`/`aiLabel` helpers:

```ts
const mentionCollective = {
  list: () => [
    {
      id: 'assistant', name: 'Assistant', status: 'active',
      identities: [{ connector: 'teams-bot', externalId: 'app' }],
    },
    {
      id: 'bob', name: 'Bob', status: 'active',
      identities: [{ connector: 'teams', externalId: 'aad-bob' }],
    },
  ],
  get: () => undefined,
  findByIdentity: () => undefined,
} as unknown as CollectiveLike;
const groupMentions = { collective: mentionCollective, conversationType: 'groupChat' as const };
const bobMention = {
  type: 'mention',
  text: '<at>Bob</at>',
  mentioned: { id: 'aad-bob', name: 'Bob', role: 'user' },
};
```

Add this describe block after the existing `runCommunicate reply hint edge cases` tests:

```ts
describe('runCommunicate mentions', () => {
  it('resolves mentions in a plain final response and keeps the AI label', async () => {
    const send = vi.fn(async (_activity: MessageActivityInput) => undefined);
    await runCommunicate({
      ctx: fakeCtx([{
        type: 'stream:done',
        result: { status: 'success', data: { response: 'Hi @bob' } },
      }]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi', options: options(), send,
      mentions: groupMentions,
    });
    expect(send).toHaveBeenCalledWith(expect.objectContaining({
      text: 'Hi <at>Bob</at>',
      entities: [
        expect.objectContaining({ additionalType: ['AIGeneratedContent'] }),
        bobMention,
      ],
    }));
  });

  it('replays a streamed segment with mention entities before closing', async () => {
    const stream = fakeStream();
    const send = vi.fn(async (_activity: MessageActivityInput) => undefined);
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'text_delta', delta: 'Hi @bob' },
        { type: 'stream:done', result: { status: 'success' } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi',
      options: options(), stream, send, mentions: groupMentions,
    });
    expect(stream.clears).toBe(1);
    expect(stream.activities).toHaveLength(1);
    expect(stream.activities[0]).toMatchObject({
      text: 'Hi <at>Bob</at>',
      entities: [bobMention],
    });
    expect(stream.messages).toEqual(['Hi <at>Bob</at>']);
    expect(send).not.toHaveBeenCalled();
  });

  it('uses prepared mention entities on the plain fallback after a failed stream close', async () => {
    const stream = fakeStream();
    stream.failCloseOnce = true;
    const send = vi.fn(async (_activity: MessageActivityInput) => ({ id: 'fallback-1' }));
    const log = vi.spyOn(console, 'error').mockImplementation(() => undefined);
    try {
      await runCommunicate({
        ctx: fakeCtx([
          { type: 'text_delta', delta: 'Hi @bob' },
          { type: 'stream:done', result: { status: 'success' } },
        ]),
        userId: 'alice', botOwnerId: 'assistant', text: 'hi',
        options: options(), stream, send, mentions: groupMentions,
      });
      expect(send).toHaveBeenCalledWith(expect.objectContaining({
        text: 'Hi <at>Bob</at>',
        entities: [
          expect.objectContaining({ additionalType: ['AIGeneratedContent'] }),
          bobMention,
        ],
      }));
    } finally { log.mockRestore(); }
  });

  it('does not resolve mentions in error replies', async () => {
    const send = vi.fn(async (_activity: MessageActivityInput) => undefined);
    await runCommunicate({
      ctx: fakeCtx([{ type: 'stream:error', error: '@bob failed' }]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi', options: options(), send,
      mentions: groupMentions,
    });
    const activity = send.mock.calls.at(-1)?.[0] as {
      text?: string;
      entities?: Array<{ type?: string }>;
    };
    expect(activity.text).toBe('Error: @bob failed');
    expect(activity.entities?.some((entity) => entity.type === 'mention')).toBe(false);
  });

  it('does not resolve mentions in rejected replies', async () => {
    const send = vi.fn(async (_activity: MessageActivityInput) => undefined);
    await runCommunicate({
      ctx: fakeCtx([{
        type: 'stream:done',
        result: { status: 'rejected', message: 'Rejected @bob' },
      }]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi', options: options(), send,
      mentions: groupMentions,
    });
    const activity = send.mock.calls.at(-1)?.[0] as {
      text?: string;
      entities?: Array<{ type?: string }>;
    };
    expect(activity.text).toBe('Rejected @bob');
    expect(activity.entities?.some((entity) => entity.type === 'mention')).toBe(false);
  });

  it('does not resolve the channel hint and preserves mention entities', async () => {
    const stream = fakeStream();
    const send = vi.fn(async (_activity: MessageActivityInput) => undefined);
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'text_delta', delta: 'Hi @bob' },
        { type: 'stream:done', result: { status: 'success', data: { response: 'Hi @bob' } } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi', options: options(),
      stream, send, finalTextSuffix: 'Ping @bob to continue.',
      mentions: { collective: mentionCollective, conversationType: 'channel' },
    });
    expect(stream.messages).toEqual(['Hi <at>Bob</at>\n\nPing @bob to continue.']);
    expect(stream.activities.at(-1)?.entities).toEqual([bobMention]);
    expect(send).not.toHaveBeenCalled();
  });

  it('keeps mention entities when updating a delivered answer with the channel hint', async () => {
    const send = vi.fn(async (_activity: MessageActivityInput) => ({ id: 'act-1' }));
    const stream = fakeStream();
    const hint = 'Ping @bob to continue.';
    await runCommunicate({
      ctx: fakeCtx([
        { type: 'text_delta', delta: 'Hi @bob' },
        { type: 'iteration_start', iteration: 1 },
        { type: 'stream:done', result: { status: 'success', data: { response: 'Hi @bob' } } },
      ]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi', options: options(),
      stream, send, finalTextSuffix: hint,
      mentions: { collective: mentionCollective, conversationType: 'channel' },
    });
    expect(send).toHaveBeenCalledTimes(1);
    expect(send).toHaveBeenCalledWith(expect.objectContaining({
      id: 'm1',
      text: `Hi <at>Bob</at>\n\n${hint}`,
      entities: [
        expect.objectContaining({ additionalType: ['AIGeneratedContent'] }),
        bobMention,
      ],
    }));
  });

  it('keeps mention tokens literal in personal chats', async () => {
    const send = vi.fn(async (_activity: MessageActivityInput) => undefined);
    await runCommunicate({
      ctx: fakeCtx([{
        type: 'stream:done',
        result: { status: 'success', data: { response: 'Hi @bob' } },
      }]),
      userId: 'alice', botOwnerId: 'assistant', text: 'hi', options: options(), send,
      mentions: { collective: mentionCollective, conversationType: 'personal' },
    });
    const activity = send.mock.calls[0][0] as MessageActivityInput;
    expect(activity.text).toBe('Hi @bob');
    expect(activity.entities?.some((entity) => entity.type === 'mention')).toBe(false);
  });
});
```

- [ ] **Step 2: Run the focused tests to verify they fail**

Run: `npx vitest run src/communicate.test.ts`

Expected: new mention tests fail because `CommunicateDeps` has no `mentions` support and streamed sends do not carry entities. Existing tests must remain green.

- [ ] **Step 3: Implement mention-aware communication**

In `src/communicate.ts`, add imports:

```ts
import {
  addMentionEntities,
  prepareText,
  type MentionContext,
  type PreparedText,
} from './mentions.js';
```

Add `mentions` to `CommunicateDeps`:

```ts
  /** Optional outbound mention context; omitted keeps literal behavior. */
  mentions?: MentionContext;
```

Remove the old string-based `withSuffix` helper and replace the `reply` helper with prepared-send helpers. Replace the existing `reply` implementation with this block after `sendWithRetry`:

```ts
  const prepareAgentText = (text: string): PreparedText =>
    deps.mentions
      ? prepareText(text, deps.mentions.collective, deps.mentions.conversationType)
      : { text, mentions: [] };

  const addSuffix = (prepared: PreparedText, suffixText: string): PreparedText => ({
    text: `${prepared.text}\n\n${suffixText}`,
    mentions: prepared.mentions,
  });

  const withSuffix = (prepared: PreparedText): PreparedText => {
    // Error turns never carry the channel hint.
    if (!suffix || final?.status === 'error') return prepared;
    hintDelivered = true;
    return addSuffix(prepared, suffix);
  };

  const sendPrepared = async (prepared: PreparedText): Promise<{ ok: boolean; id?: string }> => {
    const activity = new MessageActivityInput(prepared.text);
    if (deps.options.aiLabel) activity.addAiGenerated();
    addMentionEntities(activity, prepared.mentions);
    try {
      const sent = await sendWithRetry(activity);
      return { ok: true, id: (sent as { id?: string } | undefined)?.id };
    } catch (error) {
      logFailure('text send', error);
      return { ok: false };
    }
  };

  /** Send system text without mention resolution. */
  const reply = (text: string): Promise<{ ok: boolean; id?: string }> =>
    sendPrepared({ text, mentions: [] });

  /** Send agent-authored text, applying mention resolution and the channel hint. */
  const replyAgent = (text: string): Promise<{ ok: boolean; id?: string }> =>
    sendPrepared(withSuffix(prepareAgentText(text)));
```

Replace `flushSegment` with:

```ts
  const flushSegment = async (rawText?: string, appendedSuffix?: string): Promise<void> => {
    // Without a streamer, keep the full text for the final fallback send.
    if (!deps.stream) return;
    const text = current;
    current = '';
    if (!hasText(text)) {
      if (text && streaming) clearStreamText();
      return;
    }
    segments.push(text);
    // The delivered message may include the hint, but equality checks compare
    // against the raw text so a matching final response is not re-sent.
    const delivered = rawText ?? text;
    // Minimal detail still segments so the final response can be selected,
    // but it never streams or closes a message.
    if (deps.options.maxDetail === 'minimal') return;
    const preparedForAgent = prepareAgentText(text);
    const prepared = appendedSuffix ? addSuffix(preparedForAgent, appendedSuffix) : preparedForAgent;
    const needsReplay = preparedForAgent.mentions.length > 0 || preparedForAgent.text !== text;
    // After a failed close the SDK stream may still be settling; use plain
    // sends for the rest of the turn so a stale close cannot take new text.
    if (!streaming) {
      const sent = await sendPrepared(prepared);
      if (sent.ok) {
        lastDelivered = delivered;
        outboundActivityId = sent.id ?? outboundActivityId;
      }
      return;
    }
    try {
      if (needsReplay) {
        // Replace the streamed raw text with resolved <at> markup and entities
        // so the SDK's final activity preserves the mention metadata.
        clearStreamText();
        const activity = new MessageActivityInput(prepared.text);
        addMentionEntities(activity, prepared.mentions);
        deps.stream?.emit(activity);
      }
      const sent = await closeWithRetry();
      lastDelivered = delivered;
      outboundActivityId = sent?.id ?? outboundActivityId;
    } catch (error) {
      streaming = false;
      logFailure('stream close', error);
      // The SDK keeps the failed cycle's text; discard it so the next segment
      // does not re-emit this segment's text.
      clearStreamText();
      const sent = await sendPrepared(prepared);
      if (sent.ok) {
        lastDelivered = delivered;
        outboundActivityId = sent.id ?? outboundActivityId;
      }
    }
  };
```

In the `stream:done` case, stop appending the hint to `current` and pass it separately to `flushSegment`:

```ts
        const rawCurrent = current;
        let appendedSuffix: string | undefined;
        if (appendToSegment) {
          appendedSuffix = suffix;
          hintDelivered = true;
          if (streaming) deps.stream?.emit(`\n\n${suffix}`);
        }
        await flushSegment(appendToSegment ? rawCurrent : undefined, appendedSuffix);
```

Replace the three agent final-send calls with `replyAgent`:

```ts
  if (deps.options.maxDetail === 'minimal') {
    const text = hasText(finalResponse) ? finalResponse : segments[segments.length - 1] ?? current;
    if (hasText(text)) {
      const sent = await replyAgent(text);
      if (sent.ok) {
        lastDelivered = text;
        outboundActivityId = sent.id ?? outboundActivityId;
      }
    }
  } else if (!deps.stream) {
    const text = hasText(current) ? current : finalResponse;
    if (hasText(text)) {
      const sent = await replyAgent(text);
      if (sent.ok) {
        lastDelivered = text;
        outboundActivityId = sent.id ?? outboundActivityId;
      }
    }
  } else if (hasText(finalResponse) && finalResponse !== lastDelivered) {
    const sent = await replyAgent(finalResponse);
    if (sent.ok) {
      lastDelivered = finalResponse;
      outboundActivityId = sent.id ?? outboundActivityId;
    }
  }
```

Replace the final in-place hint update with a prepared activity that resolves only the agent text and keeps the hint literal:

```ts
    if (outboundActivityId) {
      const prepared = addSuffix(prepareAgentText(lastDelivered), suffix);
      const activity = new MessageActivityInput(prepared.text);
      activity.id = outboundActivityId;
      if (deps.options.aiLabel) activity.addAiGenerated();
      addMentionEntities(activity, prepared.mentions);
      try {
        await sendWithRetry(activity);
        hintDelivered = true;
      } catch (error) {
        logFailure('text update', error);
      }
    }
```

Keep system calls using `reply(...)`: timeout notice, `Error: ...`, `final.error`, and rejected message.

- [ ] **Step 4: Run the focused tests and typecheck**

Run: `npx vitest run src/communicate.test.ts && npm run typecheck`

Expected: PASS; all existing communicate tests and new mention tests pass.

- [ ] **Step 5: Commit**

```bash
git add src/communicate.ts src/communicate.test.ts
git commit -m "feat(teams): resolve mentions in outgoing replies"
```

---

### Task 3: Resolve mentions in proactive delivery with atomic chunking

**Files:**
- Modify: `src/outbound.ts`
- Test: `src/outbound.test.ts`

**Interfaces:**
- Consumes: `prepareChunks`, `addMentionEntities` from `src/mentions.ts`.
- Produces: proactive `communicate`/`replyTo` deliveries chunked by `prepareChunks` and carrying per-chunk mention entities; personal/unknown conversation types unchanged.

- [ ] **Step 1: Write failing proactive-delivery mention tests**

Append this describe block to `src/outbound.test.ts`:

```ts
describe('deliverMessage mentions', () => {
  const assistant = {
    id: 'assistant', name: 'Assistant', type: 'agent', tools: {},
    identities: [{ connector: 'teams-bot', externalId: 'app' }],
  };
  const bob = {
    id: 'bob', name: 'Bob', type: 'user', tools: {}, status: 'active',
    identities: [{ connector: 'teams', externalId: 'aad-bob' }],
  };

  it.each([
    {
      type: 'groupChat' as const,
      conversationId: '19:g@thread.v2',
      target: {
        id: 'team-eng', name: 'Engineering', type: 'user', tools: {}, status: 'active',
        identities: [{ connector: 'teams-group', externalId: '19:g@thread.v2' }],
      },
    },
    {
      type: 'channel' as const,
      conversationId: '19:channel@thread.tacv2',
      target: {
        id: 'team-general', name: 'General', type: 'user', tools: {}, status: 'active',
        identities: [{ connector: 'teams-channel', externalId: '19:channel@thread.tacv2' }],
      },
    },
  ])('resolves mentions in proactive $type deliveries', async ({ type, conversationId, target }) => {
    const key = `app:${target.id}:${conversationId}`;
    const s = setup([assistant, bob, target], {
      [key]: {
        conversationId,
        conversationType: type,
        externalId: conversationId,
        updatedAt: 'now',
      },
    });
    s.state.legionConversationTargets['legion-1'] = key;
    await deliverMessage(
      {
        collective: s.collective,
        state: s.state as never,
        stateStore: { save: s.save } as never,
        apps: s.apps as never,
        options: resolveOptions({ stateDir: '/tmp/x', aiLabel: false }),
      },
      {
        senderId: 'assistant',
        recipientId: target.id,
        conversationId: 'legion-1',
        content: 'Hi @bob',
      },
    );
    expect(s.send).toHaveBeenCalledWith(conversationId, expect.objectContaining({
      text: 'Hi <at>Bob</at>',
      entities: [{
        type: 'mention',
        text: '<at>Bob</at>',
        mentioned: { id: 'aad-bob', name: 'Bob', role: 'user' },
      }],
    }));
  });

  it('keeps mention tokens atomic across proactive chunks and scopes entities per chunk', async () => {
    const bobSmith = {
      id: 'bob-smith', name: 'Bob Smith', type: 'user', tools: {}, status: 'active',
      identities: [{ connector: 'teams', externalId: 'aad-bob-smith' }],
    };
    const target = {
      id: 'team-eng', name: 'Engineering', type: 'user', tools: {}, status: 'active',
      identities: [{ connector: 'teams-group', externalId: '19:g@thread.v2' }],
    };
    const conversationId = '19:g@thread.v2';
    const key = `app:${target.id}:${conversationId}`;
    const s = setup([assistant, bobSmith, target], {
      [key]: {
        conversationId,
        conversationType: 'groupChat',
        externalId: conversationId,
        updatedAt: 'now',
      },
    });
    s.state.legionConversationTargets['legion-1'] = key;
    await deliverMessage(
      {
        collective: s.collective,
        state: s.state as never,
        stateStore: { save: s.save } as never,
        apps: s.apps as never,
        options: resolveOptions({ stateDir: '/tmp/x', aiLabel: false, maxMessageChars: 6 }),
      },
      {
        senderId: 'assistant',
        recipientId: target.id,
        conversationId: 'legion-1',
        content: 'Hi @Bob Smith',
      },
    );
    const activities = s.send.mock.calls.map((call) => call[1] as {
      text?: string;
      entities?: Array<{ type?: string }>;
    });
    expect(activities.map((activity) => activity.text)).toEqual(['Hi ', '<at>Bob Smith</at>']);
    expect(activities[0].entities).toBeUndefined();
    expect(activities[1].entities).toEqual([{
      type: 'mention',
      text: '<at>Bob Smith</at>',
      mentioned: { id: 'aad-bob-smith', name: 'Bob Smith', role: 'user' },
    }]);
  });

  it('leaves mention tokens literal for personal deliveries', async () => {
    const alice = {
      id: 'alice', name: 'Alice', type: 'user', tools: {}, status: 'active',
      identities: [{ connector: 'teams', externalId: 'aad-alice' }],
    };
    const s = setup([assistant, bob, alice], {
      'app:alice': {
        conversationId: 'conv-1',
        conversationType: 'personal',
        updatedAt: 'now',
      },
    });
    await deliverMessage(
      {
        collective: s.collective,
        state: s.state as never,
        stateStore: { save: s.save } as never,
        apps: s.apps as never,
        options: resolveOptions({ stateDir: '/tmp/x', aiLabel: false }),
      },
      {
        senderId: 'assistant',
        recipientId: 'alice',
        conversationId: 'legion-1',
        content: 'Hi @bob',
      },
    );
    const activity = s.send.mock.calls[0][1] as { text?: string; entities?: unknown };
    expect(activity.text).toBe('Hi @bob');
    expect(activity.entities).toBeUndefined();
  });
});
```

- [ ] **Step 2: Run the focused tests to verify they fail**

Run: `npx vitest run src/outbound.test.ts`

Expected: new mention tests fail because delivery neither expands tokens nor attaches entities.

- [ ] **Step 3: Implement mention-aware proactive delivery**

In `src/outbound.ts`, replace the render import:

```ts
import { chunkMarkdown, type ApprovalRequest } from './render.js';
```

with:

```ts
import type { ApprovalRequest } from './render.js';
import { addMentionEntities, prepareChunks } from './mentions.js';
```

Replace the send loop:

```ts
  let firstChunk = true;
  for (const chunk of prepareChunks(
    message.content,
    deps.options.maxMessageChars,
    deps.collective,
    record.conversationType,
  )) {
    const activity = new MessageActivityInput(chunk.text);
    if (deps.options.aiLabel) activity.addAiGenerated();
    addMentionEntities(activity, chunk.mentions);
    try {
      const sent = await app.send(record.conversationId, activity);
      const activityId = sent?.id;
      if (activityId) {
        recordMessage(
          deps.state,
          {
            appId,
            conversationId: record.conversationId,
            activityId,
            direction: 'outbound',
            ...(firstChunk && message.id !== undefined ? { legionMessageId: message.id } : {}),
            legionConversationId: message.conversationId,
          },
          deps.options.maxMessageRecords,
        );
      }
      firstChunk = false;
    } catch (error) {
      const reason = describeError(error);
      console.error('Teams message delivery failed', reason);
      return { status: 'failed', reason: `Teams message delivery failed: ${reason}` };
    }
  }
```

- [ ] **Step 4: Run the focused tests and typecheck**

Run: `npx vitest run src/outbound.test.ts && npm run typecheck`

Expected: PASS.

- [ ] **Step 5: Commit**

```bash
git add src/outbound.ts src/outbound.test.ts
git commit -m "feat(teams): resolve mentions in proactive messages"
```

---

### Task 4: Pass mention context from inbound turns

**Files:**
- Modify: `src/inbound.ts`
- Test: `src/inbound.test.ts`

**Interfaces:**
- Consumes: `MentionContext` shape expected by `runCommunicate` and `ConversationType` from `src/state.ts`.
- Produces: every inbound `runCommunicate` call receives `{ collective: deps.collective, conversationType }` with `'personal'`, `'groupChat'`, or `'channel'`.

- [ ] **Step 1: Add failing inbound mention tests**

In `src/inbound.test.ts`, add a helper beside `captureReply`:

```ts
const finalResponseStream = (response: string) => ({
  conversationId: 'conv-1',
  gen: (async function* (): AsyncGenerator<StreamChunk> {
    yield { type: 'stream:done', result: { status: 'success', data: { response } } };
  })(),
});
```

Append this describe block before `describe('handleInbound message records', ...)`:

```ts
describe('handleInbound outbound mentions', () => {
  const bob = {
    id: 'bob', name: 'Bob', type: 'user', tools: {}, status: 'active',
    identities: [{ connector: 'teams', externalId: 'aad-bob' }],
  };
  const group = {
    id: 'team-eng', name: 'Engineering', type: 'user', tools: {}, status: 'active',
    identities: [{ connector: 'teams-group', externalId: '19:group@thread.v2' }],
  };
  const channel = {
    id: 'team-general', name: 'General', type: 'user', tools: {}, status: 'active',
    identities: [{ connector: 'teams-channel', externalId: '19:channel@thread.tacv2' }],
  };

  it.each([
    { label: 'group chat', makeActivity: groupActivity, participant: group },
    { label: 'channel', makeActivity: channelActivity, participant: channel },
  ])('resolves mentions in $label replies', async ({ makeActivity, participant }) => {
    const s = setup([alice, participant, bob]);
    s.streamTool.mockResolvedValueOnce(finalResponseStream('Hi @bob'));
    const send = captureReply();
    await handleInbound(inboundDeps(s), { activity: makeActivity('hello'), send });
    const activity = send.mock.calls.at(-1)?.[0] as {
      text?: string;
      entities?: Array<Record<string, unknown>>;
    };
    expect(activity.text).toBe('Hi <at>Bob</at>');
    expect(activity.entities).toContainEqual({
      type: 'mention',
      text: '<at>Bob</at>',
      mentioned: { id: 'aad-bob', name: 'Bob', role: 'user' },
    });
  });

  it('keeps mention tokens literal in personal replies', async () => {
    const s = setup([alice, bob]);
    s.streamTool.mockResolvedValueOnce(finalResponseStream('Hi @bob'));
    const send = captureReply();
    await handleInbound(inboundDeps(s), { activity: activity('hello'), send });
    const sent = send.mock.calls.at(-1)?.[0] as {
      text?: string;
      entities?: Array<{ type?: string }>;
    };
    expect(sent.text).toBe('Hi @bob');
    expect(sent.entities?.some((entity) => entity.type === 'mention')).toBe(false);
  });

  it('does not resolve mentions in command replies', async () => {
    const s = setup([alice, group, bob]);
    const send = captureReply();
    await handleInbound(inboundDeps(s), {
      activity: groupActivity('/whoami', {
        from: { id: '29:1', name: '@bob', aadObjectId: 'aad-1' },
      }),
      send,
    });
    const sent = send.mock.calls.at(-1)?.[0] as {
      text?: string;
      entities?: Array<{ type?: string }>;
    };
    expect(sent.text).toContain('Sender: @bob');
    expect(sent.text).not.toContain('<at>');
    expect(sent.entities?.some((entity) => entity.type === 'mention')).toBe(false);
  });
});
```

- [ ] **Step 2: Run the focused tests to verify they fail**

Run: `npx vitest run src/inbound.test.ts`

Expected: group/channel replies still contain `@bob` instead of `<at>Bob</at>` and carry no mention entity.

- [ ] **Step 3: Thread conversation type into `runTurn` and `runCommunicate`**

In `src/inbound.ts`, extend the state import:

```ts
import type { ConversationType, StateStore, TeamsState } from './state.js';
```

In `runTurn`'s argument type, add:

```ts
  conversationType?: ConversationType;
```

Destructure it and pass mention context to `runCommunicate`:

```ts
  const {
    deps, context, participantId, key, text, finalTextSuffix, recordConversationId,
    conversationType,
  } = args;
```

```ts
    const turn = await runCommunicate({
      ctx: deps.ctx,
      userId: participantId,
      botOwnerId: deps.bot.participantId,
      text,
      conversationId: deps.state.legionConversations[key],
      options: deps.options,
      finalTextSuffix,
      mentions: {
        collective: deps.collective,
        conversationType,
      },
      stream: context.stream,
      send: (activity) => context.send(activity),
      stopTyping,
      logContext: {
        botAppId: deps.bot.appId,
        teamsConversationId: context.activity.conversation?.id,
        inboundActivityId: context.activity.id,
        clientSecret: deps.bot.credentials.clientSecret,
      },
    });
```

Add `conversationType` to each of the three `runTurn` call sites in `src/inbound.ts`:

```ts
// channel branch
        await runTurn({
          deps,
          context,
          participantId: participant.participantId,
          key,
          text: message,
          finalTextSuffix: resolveReplyHint(deps.options.channelReplyHint, deps.bot.name),
          recordConversationId: threadId,
          conversationType: 'channel',
        });
```

```ts
// group branch
        await runTurn({
          deps,
          context,
          participantId: group.participantId,
          key,
          text: message,
          conversationType: 'groupChat',
        });
```

```ts
// personal branch
      await runTurn({
        deps,
        context,
        participantId: user.participantId,
        key,
        text,
        conversationType: 'personal',
      });
```

- [ ] **Step 4: Run the focused tests and typecheck**

Run: `npx vitest run src/inbound.test.ts && npm run typecheck`

Expected: PASS.

- [ ] **Step 5: Commit**

```bash
git add src/inbound.ts src/inbound.test.ts
git commit -m "feat(teams): pass mention context on inbound turns"
```

---

### Task 5: Resolve mentions in resumed approval replies

**Files:**
- Modify: `src/approvals.ts`
- Modify: `src/connector.ts`
- Test: `src/approvals.test.ts`
- Test: `src/connector.test.ts`

**Interfaces:**
- Consumes: `MentionContext`, `prepareText`, `addMentionEntities` from `src/mentions.ts`; `ConversationType` from `src/state.ts`.
- Produces: `sendResumed(resumed, send, aiLabel, mentions?: MentionContext)` prepares eligible resumed responses; `onApproval` passes the activity conversation type and collective.

- [ ] **Step 1: Add failing approval mention tests**

In `src/approvals.test.ts`, add the import:

```ts
import type { CollectiveLike } from './directory.js';
```

Append these tests inside `describe('approvals', ...)`:

```ts
  it('resumes with mention expansion for eligible conversations', async () => {
    const collective = {
      list: () => [{
        id: 'bob', name: 'Bob', status: 'active',
        identities: [{ connector: 'teams', externalId: 'aad-bob' }],
      }],
      get: () => undefined,
      findByIdentity: () => undefined,
    } as unknown as CollectiveLike;
    const send = vi.fn(async (_activity: unknown) => undefined);
    await sendResumed(
      [{ conversationId: 'c1', response: 'Hi @bob' }],
      send,
      false,
      { collective, conversationType: 'groupChat' },
    );
    expect(send.mock.calls[0][0]).toMatchObject({
      text: 'Hi <at>Bob</at>',
      entities: [{
        type: 'mention',
        text: '<at>Bob</at>',
        mentioned: { id: 'aad-bob', name: 'Bob', role: 'user' },
      }],
    });
  });

  it('keeps resumed mention tokens literal in personal chats', async () => {
    const collective = {
      list: () => [{
        id: 'bob', name: 'Bob', status: 'active',
        identities: [{ connector: 'teams', externalId: 'aad-bob' }],
      }],
      get: () => undefined,
      findByIdentity: () => undefined,
    } as unknown as CollectiveLike;
    const send = vi.fn(async (_activity: unknown) => undefined);
    await sendResumed(
      [{ conversationId: 'c1', response: 'Hi @bob' }],
      send,
      false,
      { collective, conversationType: 'personal' },
    );
    expect(send.mock.calls[0][0]).toMatchObject({ text: 'Hi @bob' });
    expect((send.mock.calls[0][0] as { entities?: unknown }).entities).toBeUndefined();
  });
```

In `src/connector.test.ts`, append this test near the other approval tests:

```ts
  it('resolves mentions in resumed group approval replies', async () => {
    const { app, deps, participants } = setup();
    participants.push({
      id: 'bob', name: 'Bob', type: 'user', tools: {}, status: 'active',
      identities: [{ connector: 'teams', externalId: 'aad-bob' }],
    });
    const factory = vi.fn<TeamsAppFactory>(() => app);
    const dir = await mkdtemp(join(tmpdir(), 'teams-approval-mentions-'));
    const connector = new TeamsConnector(
      { stateDir: dir, transport: 'socket' },
      deps,
      factory,
    );
    const callTool = vi.fn(async () => ({
      result: {
        status: 'success',
        data: {
          results: [{ approvalId: 'ap-1', outcome: 'approve' }],
          resumed: [{ conversationId: 'c1', response: 'Hi @bob' }],
        },
      },
    }));
    await connector.start({ callTool } as never);
    try {
      const [entry, handlers] = factory.mock.calls[0];
      const send = vi.fn();
      await handlers.onApproval(entry, {
        send,
        activity: {
          from: { aadObjectId: 'aad-1', name: 'Alice' },
          channelData: { tenant: { id: 't' } },
          conversation: { conversationType: 'groupChat' },
          value: {
            action: {
              data: {
                approvalId: 'ap-1',
                tool: 'file_write',
                argsText: '{}',
                requesterId: 'assistant',
              },
            },
          },
        },
      } as never, 'approve');
      await vi.waitFor(() => expect(send).toHaveBeenCalledOnce());
      expect(send.mock.calls[0][0]).toMatchObject({
        text: 'Hi <at>Bob</at>',
        entities: [
          expect.objectContaining({ additionalType: ['AIGeneratedContent'] }),
          {
            type: 'mention',
            text: '<at>Bob</at>',
            mentioned: { id: 'aad-bob', name: 'Bob', role: 'user' },
          },
        ],
      });
    } finally { await connector.stop(); }
  });
```

- [ ] **Step 2: Run the focused tests to verify they fail**

Run: `npx vitest run src/approvals.test.ts src/connector.test.ts`

Expected: resumed mention tests fail because `sendResumed` has no mention parameter/context and emits literal `@bob`.

- [ ] **Step 3: Implement mention-aware resumed replies**

In `src/approvals.ts`, replace the render import:

```ts
import { approvalCard, sendText, type ApprovalRequest } from './render.js';
```

with:

```ts
import { approvalCard, type ApprovalRequest } from './render.js';
import {
  addMentionEntities,
  prepareText,
  type MentionContext,
} from './mentions.js';
```

Replace `sendResumed` with:

```ts
export async function sendResumed(
  resumed: ResumedItem[],
  send: (activity: MessageActivityInput) => Promise<unknown>,
  aiLabel: boolean,
  mentions?: MentionContext,
): Promise<void> {
  for (const item of resumed) {
    if (item.response) {
      const prepared = mentions
        ? prepareText(item.response, mentions.collective, mentions.conversationType)
        : { text: item.response, mentions: [] };
      const activity = new MessageActivityInput(prepared.text);
      if (aiLabel) activity.addAiGenerated();
      addMentionEntities(activity, prepared.mentions);
      await send(activity);
    }
    if (item.approvalRequests?.length) await sendApprovalCards(item.approvalRequests, send);
  }
}
```

In `src/connector.ts`, import `ConversationType` from state:

```ts
import { StateStore, type ConversationType, type TeamsState } from './state.js';
```

In `onApproval`, after validating the conversation type, derive the mention conversation type:

```ts
    const mentionConversationType: ConversationType | undefined =
      conversationType === 'personal' ||
      conversationType === 'groupChat' ||
      conversationType === 'channel'
        ? conversationType
        : undefined;
```

Pass mention context to `sendResumed`:

```ts
            try {
              await sendResumed(resumed, send, aiLabel, {
                collective: this.deps.collective,
                conversationType: mentionConversationType,
              });
            } catch (error) {
              console.error('Teams resumed delivery failed', describeError(error));
            }
```

- [ ] **Step 4: Run the focused tests and typecheck**

Run: `npx vitest run src/approvals.test.ts src/connector.test.ts && npm run typecheck`

Expected: PASS.

- [ ] **Step 5: Commit**

```bash
git add src/approvals.ts src/connector.ts src/approvals.test.ts src/connector.test.ts
git commit -m "feat(teams): resolve mentions in resumed approvals"
```

---

### Task 6: Expose target conversation types from tool target resolvers

**Files:**
- Modify: `src/tool-targets.ts`
- Test: `src/tool-targets.test.ts`

**Interfaces:**
- Consumes: `ConversationType` from `src/state.ts`.
- Produces:
  - `ConversationTarget` gains optional `conversationType?: ConversationType`; exact targets keep required `conversationType`.
  - `resolveConversationTarget(...)` includes the stored conversation type when known.
  - `resolveMessageTarget(...)` returns `{ conversationId, activityId, conversationType? }` from the matching conversation record; omitted when unknown/missing.

- [ ] **Step 1: Update/add failing tool-target tests**

Update the existing exact-object assertions in `src/tool-targets.test.ts` to include `conversationType` where a conversation record exists:

| Existing test | Change to the `value` object |
| --- | --- |
| `uses a stored personal conversation` | add `conversationType: 'personal'` |
| `uses the group identity conversation id` | add `conversationType: 'groupChat'` |
| `uses the channel identity conversation id and stores a top-level record` | add `conversationType: 'channel'` |
| `prefers a channel identity over a group identity` | add `conversationType: 'channel'` |
| `resolves a recorded channel thread by conversation id` | add `conversationType: 'channel'` |
| `falls back to a personal variant record without identities` | add `conversationType: 'personal'` |
| `picks the most recently updated personal variant` | add `conversationType: 'personal'` |
| `uses a group route for a mixed participant when channels are disabled` | add `conversationType: 'groupChat'` |
| `resolves a raw conversation that belongs to the bot` | add `conversationType: 'personal'` |
| `resolves a message by Legion id` | add `conversationType: 'personal'` |
| `accepts a raw activity id with a bot conversation` | add `conversationType: 'personal'` |

Add a new test to `describe('resolveMessageTarget', ...)`:

```ts
  it('exposes stored group types for raw conversation and message targets', async () => {
    const { deps, app } = setup({
      conversations: {
        'app:team-eng:19:g@thread.v2': {
          conversationId: '19:g@thread.v2',
          conversationType: 'groupChat',
          updatedAt: '2026-01-01T00:00:00.000Z',
        },
      },
    });
    expect(
      await resolveConversationTarget(deps, 'app', app, { conversationId: '19:g@thread.v2' }),
    ).toMatchObject({
      ok: true,
      value: { conversationId: '19:g@thread.v2', conversationType: 'groupChat' },
    });
    recordMessage(
      deps.state,
      {
        appId: 'app',
        conversationId: '19:g@thread.v2',
        activityId: 'act-group',
        direction: 'outbound',
      },
      10,
    );
    expect(resolveMessageTarget(deps, 'app', { messageId: 'act-group' })).toMatchObject({
      ok: true,
      value: { conversationId: '19:g@thread.v2', conversationType: 'groupChat' },
    });
  });
```

- [ ] **Step 2: Run the focused tests to verify they fail**

Run: `npx vitest run src/tool-targets.test.ts`

Expected: updated assertions and the new test fail because target results do not expose `conversationType`.

- [ ] **Step 3: Implement conversation-type propagation**

In `src/tool-targets.ts`, extend `ConversationTarget`:

```ts
interface ConversationTarget {
  conversationId: string;
  key?: string;
  conversationType?: ConversationType;
}
```

Add helpers after `conversationForApp`:

```ts
function conversationTarget(
  conversationId: string,
  key: string | undefined,
  conversationType: ConversationType | undefined,
): ConversationTarget {
  return {
    conversationId,
    ...(key === undefined ? {} : { key }),
    ...(conversationType === undefined ? {} : { conversationType }),
  };
}

function messageTarget(
  deps: TeamsToolDeps,
  appId: string,
  conversationId: string,
  activityId: string,
): { conversationId: string; activityId: string; conversationType?: ConversationType } {
  const key = conversationForApp(deps.state, appId, conversationId);
  const conversationType = key === undefined
    ? undefined
    : deps.state.conversations[key]?.conversationType;
  return {
    conversationId,
    activityId,
    ...(conversationType === undefined ? {} : { conversationType }),
  };
}
```

Change `createPersonalTarget` to return an exact target with `'personal'`:

```ts
async function createPersonalTarget(
  state: TeamsState,
  app: TeamsAppLike,
  key: string,
  externalId: string,
  tenantId?: string,
  exact = false,
): Promise<Resolved<ExactConversationTarget>> {
  try {
    const conversation = await app.api.conversations.create({
      members: [{ id: externalId }],
      tenantId,
      channelData: { tenant: { id: tenantId } },
    });
    if (exact && !nonBlankId(conversation.id)) return fail('Teams did not return a personal conversation ID');
    state.conversations[key] = {
      conversationId: conversation.id,
      conversationType: 'personal',
      externalId,
      tenantId,
      updatedAt: new Date().toISOString(),
    };
    return succeed({ conversationId: conversation.id, key, conversationType: 'personal' });
  } catch (error) {
    return fail(`Teams conversation creation failed: ${describeError(error)}`);
  }
}
```

In `resolveExactTarget`, replace the personal branch return:

```ts
  if (conversationType === 'personal') {
    return createPersonalTarget(deps.state, app, key, externalId, tenantId, true);
  }
```

In `resolveConversationTarget`, update each branch:

```ts
  if (args.conversationId !== undefined) {
    if (args.exact) return fail('an exact destination requires a participantId');
    const key = conversationForApp(deps.state, appId, args.conversationId);
    if (!key) {
      return fail(`conversation '${args.conversationId}' does not belong to the caller's bot`);
    }
    if (isDisabledChannel(deps, appId, args.conversationId)) {
      return fail(channelDisabledError(args.conversationId));
    }
    return succeed(conversationTarget(
      args.conversationId,
      key,
      deps.state.conversations[key]?.conversationType,
    ));
  }
```

```ts
  if (channel) {
    const key = `${appId}:${participantId}:${channel.externalId}`;
    const record = (deps.state.conversations[key] ??= {
      conversationId: channel.externalId,
      conversationType: 'channel',
      externalId: channel.externalId,
      channelId: channel.externalId,
      updatedAt: new Date().toISOString(),
    });
    return succeed(conversationTarget(record.conversationId, key, record.conversationType));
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
    return succeed(conversationTarget(record.conversationId, key, record.conversationType));
  }

  const key = `${appId}:${participantId}`;
  const existing = deps.state.conversations[key];
  if (existing) {
    return succeed(conversationTarget(existing.conversationId, key, existing.conversationType));
  }
```

```ts
    return succeed(conversationTarget(variant.conversationId, variantKey, variant.conversationType));
```

Change `resolveMessageTarget`'s return type and three returns:

```ts
export function resolveMessageTarget(
  deps: TeamsToolDeps,
  appId: string,
  args: ResolveMessageArgs,
): Resolved<{ conversationId: string; activityId: string; conversationType?: ConversationType }> {
```

```ts
    return succeed(messageTarget(
      deps,
      appId,
      legionRecord.conversationId,
      legionRecord.activityId,
    ));
```

```ts
    return succeed(messageTarget(deps, appId, record.conversationId, record.activityId));
```

```ts
    return succeed(messageTarget(deps, appId, args.conversationId, args.messageId));
```

- [ ] **Step 4: Run the focused tests and typecheck**

Run: `npx vitest run src/tool-targets.test.ts && npm run typecheck`

Expected: PASS.

- [ ] **Step 5: Commit**

```bash
git add src/tool-targets.ts src/tool-targets.test.ts
git commit -m "feat(teams): expose target conversation types"
```

---

### Task 7: Expand mentions in Adaptive Card tools

**Files:**
- Modify: `src/tools.ts`
- Test: `src/tools.test.ts`

**Interfaces:**
- Consumes: `prepareCard` from `src/mentions.ts`; target `conversationType` from Task 6.
- Produces: `teams__send_card` and `teams__update_card` expand mention tokens in card `TextBlock`/`FactSet` fields before `maxCardBytes` validation, merging entities into `msteams.entities`; personal/unknown targets remain untouched.

- [ ] **Step 1: Write failing card-tool mention tests**

Append this describe block to `src/tools.test.ts`:

```ts
describe('card mentions', () => {
  const assistant = {
    id: 'assistant', name: 'Assistant', type: 'agent', tools: {},
    identities: [{ connector: 'teams-bot', externalId: 'app' }],
  };
  const bob = {
    id: 'bob', name: 'Bob', type: 'user', tools: {}, status: 'active',
    identities: [{ connector: 'teams', externalId: 'aad-bob' }],
  };
  const alice = {
    id: 'alice', name: 'Alice', type: 'user', tools: {}, status: 'active',
    identities: [{ connector: 'teams', externalId: 'aad-alice' }],
  };
  const teamEng = {
    id: 'team-eng', name: 'Engineering', type: 'user', tools: {}, status: 'active',
    identities: [{ connector: 'teams-group', externalId: '19:g@thread.v2' }],
  };
  const bobEntity = {
    type: 'mention',
    text: '<at>Bob</at>',
    mentioned: { id: 'aad-bob', name: 'Bob', role: 'user' },
  };
  const aliceEntity = {
    type: 'mention',
    text: '<at>Alice</at>',
    mentioned: { id: 'aad-alice', name: 'Alice', role: 'user' },
  };

  function sentCard(s: ReturnType<typeof setup>): Record<string, unknown> | undefined {
    const activity = s.sent[0]?.activity as {
      attachments?: Array<{ content?: Record<string, unknown> }>;
    };
    return activity.attachments?.[0]?.content;
  }

  it('expands TextBlock and FactSet mentions in a group-chat card and merges entities', async () => {
    const s = setup({ participants: [assistant, teamEng, bob, alice] });
    const input: Record<string, unknown> = {
      type: 'AdaptiveCard',
      version: '1.4',
      msteams: {
        width: 'full',
        entities: [{
          type: 'mention',
          text: '<at>Existing</at>',
          mentioned: { id: 'existing', name: 'Existing' },
        }],
      },
      body: [
        { type: 'TextBlock', text: 'Hi @bob' },
        { type: 'FactSet', facts: [{ title: 'Owner', value: '@alice' }] },
      ],
      actions: [{ type: 'Action.Execute', title: '@bob', data: { note: '@bob' } }],
    };
    const result = await run(sendCardTool(s.deps), s.context, {
      participantId: 'team-eng',
      card: input,
    });
    expect(result.status).toBe('success');
    const card = sentCard(s);
    expect(card?.body).toEqual([
      { type: 'TextBlock', text: 'Hi <at>Bob</at>' },
      { type: 'FactSet', facts: [{ title: 'Owner', value: '<at>Alice</at>' }] },
    ]);
    expect(card?.msteams).toEqual({
      width: 'full',
      entities: [
        {
          type: 'mention',
          text: '<at>Existing</at>',
          mentioned: { id: 'existing', name: 'Existing' },
        },
        bobEntity,
        aliceEntity,
      ],
    });
    expect(card?.actions).toEqual([
      { type: 'Action.Execute', title: '@bob', data: { note: '@bob' } },
    ]);
    expect((input.body as Array<{ text?: string }>)[0].text).toBe('Hi @bob');
  });

  it('resolves mentions for a raw group conversation target using its stored type', async () => {
    const conversationId = '19:g@thread.v2';
    const s = setup({
      participants: [assistant, bob],
      conversations: {
        [`app:team-eng:${conversationId}`]: {
          conversationId,
          conversationType: 'groupChat',
          updatedAt: '2026-01-01T00:00:00.000Z',
        },
      },
    });
    const result = await run(sendCardTool(s.deps), s.context, {
      conversationId,
      card: {
        type: 'AdaptiveCard',
        version: '1.4',
        body: [{ type: 'TextBlock', text: 'Hi @bob' }],
      },
    });
    expect(result.status).toBe('success');
    const card = sentCard(s);
    expect(card?.body).toEqual([{ type: 'TextBlock', text: 'Hi <at>Bob</at>' }]);
    expect(card?.msteams).toEqual({ entities: [bobEntity] });
  });

  it('expands mentions in an updated channel-thread card', async () => {
    const threadId = '19:channel@thread.tacv2;messageid=root';
    const s = setup({
      participants: [assistant, bob],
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
      card: {
        type: 'AdaptiveCard',
        version: '1.4',
        body: [{ type: 'TextBlock', text: 'Hi @bob' }],
      },
    });
    expect(result.status).toBe('success');
    const card = sentCard(s);
    expect(card?.body).toEqual([{ type: 'TextBlock', text: 'Hi <at>Bob</at>' }]);
    expect(card?.msteams).toEqual({ entities: [bobEntity] });
  });

  it('leaves mention tokens literal in personal cards', async () => {
    const s = setup({
      participants: [assistant, alice, bob],
      conversations: {
        'app:alice': {
          conversationId: 'conv-1',
          conversationType: 'personal',
          updatedAt: '2026-01-01T00:00:00.000Z',
        },
      },
    });
    const result = await run(sendCardTool(s.deps), s.context, {
      participantId: 'alice',
      card: {
        type: 'AdaptiveCard',
        version: '1.4',
        body: [{ type: 'TextBlock', text: 'Hi @bob' }],
      },
    });
    expect(result.status).toBe('success');
    const card = sentCard(s);
    expect(card?.body).toEqual([{ type: 'TextBlock', text: 'Hi @bob' }]);
    expect(card?.msteams).toBeUndefined();
  });

  it('enforces maxCardBytes after mention expansion', async () => {
    const s = setup({
      participants: [assistant, teamEng, bob],
      options: { maxCardBytes: 140 },
    });
    const result = await run(sendCardTool(s.deps), s.context, {
      participantId: 'team-eng',
      card: {
        type: 'AdaptiveCard',
        version: '1.4',
        body: [{ type: 'TextBlock', text: 'Hi @bob' }],
      },
    });
    expect(result.status).toBe('error');
    expect(result.error).toContain('max');
  });
});
```

- [ ] **Step 2: Run the focused tests to verify they fail**

Run: `npx vitest run src/tools.test.ts`

Expected: new card mention tests fail because card tools do not expand tokens or merge `msteams.entities`.

- [ ] **Step 3: Implement card mention expansion**

In `src/tools.ts`, add imports:

```ts
import type { CollectiveLike } from './directory.js';
import type { ConversationType } from './state.js';
import { prepareCard } from './mentions.js';
```

Rename the existing local `prepareCard` helper to `prepareOutgoingCard` and extend it with mention expansion before the size check:

```ts
function prepareOutgoingCard(
  card: Record<string, unknown>,
  buttons: unknown,
  maxCardBytes: number,
  collective: CollectiveLike,
  conversationType?: ConversationType,
): { ok: true; card: Record<string, unknown> } | { ok: false; error: string } {
  const checked = validateButtons(buttons);
  if (!checked.ok) return { ok: false, error: checked.error };

  const existingActions: unknown[] = Array.isArray(card.actions) ? card.actions : [];
  const actions = [...existingActions, ...toolButtonActions(checked.buttons)];
  if (checked.buttons.length > 0 && actions.length > MAX_CARD_ACTIONS) {
    return {
      ok: false,
      error: `card has ${actions.length} actions (at most ${MAX_CARD_ACTIONS} actions)`,
    };
  }
  const withActions = actions.length ? { ...card, actions } : card;
  const outgoingCard = prepareCard(withActions, collective, conversationType);

  const bytes = Buffer.byteLength(JSON.stringify(outgoingCard), 'utf8');
  if (bytes > maxCardBytes) {
    return { ok: false, error: `card is ${bytes} bytes (max ${maxCardBytes})` };
  }
  return { ok: true, card: outgoingCard };
}
```

Update both call sites (`sendCardTool` and `updateCardTool`) to pass collective and target type:

```ts
      const prepared = prepareOutgoingCard(
        card as Record<string, unknown>,
        raw.buttons,
        deps.options.maxCardBytes,
        deps.collective,
        target.value.conversationType,
      );
```

- [ ] **Step 4: Run the focused tests and typecheck**

Run: `npx vitest run src/tools.test.ts && npm run typecheck`

Expected: PASS.

- [ ] **Step 5: Commit**

```bash
git add src/tools.ts src/tools.test.ts
git commit -m "feat(teams): resolve mentions in Adaptive Cards"
```

---

### Task 8: Document mentions and run full verification

**Files:**
- Modify: `README.md`
- Test: none added (documentation plus full suite verification).

- [ ] **Step 1: Add the outbound mention documentation**

Insert this section in `README.md` immediately before `## Tools`:

````markdown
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
````

- [ ] **Step 2: Run full verification**

```bash
cd /home/chris/workspace/threads/2026-12-23-teams-outbound-mentions/legion-connector-teams
npm test
npm run typecheck
npm run build
```

Expected: all tests pass, typecheck passes, and build writes `dist/` without errors; `dist/` is gitignored.

- [ ] **Step 3: Commit documentation**

```bash
git add README.md
git commit -m "docs(teams): document outbound mentions"
```

- [ ] **Step 4: Verify final worktree state**

```bash
git status -sb
git log --oneline github/main..HEAD
```

Expected: clean worktree and one commit per task plus the spec/plan documentation commits.

---

## Self-Review Checklist

- [ ] Spec coverage:
  - Token syntax, boundaries, escaping, HTML label escaping, lookup order, ambiguity/retirement/non-Teams literal behavior → Task 1.
  - Message entities, dedupe, personal/missing conversation types, card `TextBlock`/`FactSet` + `msteams.entities`, card `maxCardBytes` after expansion, card `actions`/`data` not scanned → Tasks 1 and 7.
  - Streaming `clearText` replay, failed-close fallback, plain/final sends, system-reply bypass, channel hint literal + entity preservation + in-place update → Task 2.
  - Proactive chunking with atomic mention tokens and per-chunk entities; personal literal delivery → Task 3.
  - Inbound group/channel/personal resolver context and unmodified command replies → Task 4.
  - Resumed approval replies with eligible context and personal literal → Task 5.
  - Tool target stored `conversationType` for `send_card` and `update_card`, including raw conversation targets → Tasks 6 and 7.
  - README syntax, escaping, eligible targets/chats, text/card examples, and limitations → Task 8.
  - No Legion core, option, or state changes → Global Constraints; all tasks touch only connector files.
- [ ] Placeholder scan: no unresolved placeholder markers or deferred implementation steps; code and test snippets are concrete.
- [ ] Type consistency: `MentionContext` is `{ collective: CollectiveLike; conversationType?: ConversationType }`; `prepareText`/`prepareChunks` accept `ConversationType | undefined`; `prepareCard` accepts `Record<string, unknown>`; `addMentionEntities` accepts `MessageActivityInput` and `MentionEntity[]`; tool targets expose optional `conversationType` matching Tasks 5–7.
