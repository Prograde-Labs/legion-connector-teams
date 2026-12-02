# Adaptive Card Update Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Add a `teams__update_card` tool that replaces an existing Adaptive Card message in place through the caller's Teams bot.

**Architecture:** A new tool in `src/tools.ts` reuses `resolveCallerBot` and `resolveMessageTarget` (extended with an optional direction filter), shares card validation with `teams__send_card` through a new `prepareCard` helper, and sends a `MessageActivityInput` with `withId(activityId)` set. The Teams SDK routes a payload with an `id` to `conversations.updateActivity`, so no new SDK or bot-pool surface is needed. The tool is registered under the existing `cards` tool group and makes no state writes.

**Tech Stack:** TypeScript ESM/NodeNext, Node 22, `@microsoft/teams.apps` 2.2.1, `@microsoft/teams.api` 2.2.1, Vitest.

**Spec:** `docs/specs/2026-12-01-card-update-design.md`

**Working location:** This repo is trunk-workflow. Work directly in `repos/legion-connector-teams` on `main`.

## Global Constraints

- Node **22.x**. Teams SDK packages stay pinned to **2.2.1**.
- **No Legion core changes.**
- **No state schema change** and **no new connector option**.
- `teams__update_card` is contributed when `deps.options.tools.has('cards')`, alongside `teams__send_card`.
- All tool errors are prefixed `teams__update_card:`.
- Same limits as `teams__send_card`: at most **6** buttons/actions when buttons are supplied, and `maxCardBytes` (**28000** by default) on the serialized card.
- Full-card replacement: the supplied card is the complete new card.
- On update failure, return an error; never send a fallback message.
- No connector state writes.

---

### Task 1: Add an outbound direction filter to `resolveMessageTarget`

**Files:**
- Modify: `src/tool-targets.ts:140-170`
- Test: `src/tool-targets.test.ts:230-318`

**Interfaces:**
- Consumes: `lookupMessageByLegionId`, `lookupMessageByActivityId` from `./tool-state.js`.
- Produces:
  - `resolveMessageTarget(deps: TeamsToolDeps, appId: string, args: { messageId: string; conversationId?: string; direction?: 'inbound' | 'outbound' }): Resolved<{ conversationId: string; activityId: string }>`
  - When `direction` is set and a matching record has the other direction, the call fails with `message '<id>' was not sent by the caller's bot` (outbound required, inbound record) or `message '<id>' is <actual>, expected <expected>`. A direction mismatch never falls through to the raw-id path.
  - Omitting `direction` preserves today's behavior for `teams__post_reaction`.

- [ ] **Step 1: Write the failing tests**

Append these tests inside the existing `describe('resolveMessageTarget', ...)` block in `src/tool-targets.test.ts`:

```ts
  it('rejects an inbound Legion message when outbound is required', () => {
    const { deps } = setup();
    recordMessage(
      deps.state,
      {
        appId: 'app',
        conversationId: 'conv-1',
        activityId: 'act-1',
        direction: 'inbound',
        legionMessageId: 'msg-1',
      },
      10,
    );
    const result = resolveMessageTarget(deps, 'app', {
      messageId: 'msg-1',
      direction: 'outbound',
    });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error).toContain('was not sent by');
  });

  it('rejects an inbound recorded activity id even when a conversation is supplied', () => {
    const { deps } = setup({
      conversations: {
        'app:alice': {
          conversationId: 'conv-1',
          conversationType: 'personal',
          updatedAt: '2026-01-01T00:00:00.000Z',
        },
      },
    });
    recordMessage(
      deps.state,
      {
        appId: 'app',
        conversationId: 'conv-1',
        activityId: 'act-in',
        direction: 'inbound',
      },
      10,
    );
    const result = resolveMessageTarget(deps, 'app', {
      messageId: 'act-in',
      conversationId: 'conv-1',
      direction: 'outbound',
    });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error).toContain('was not sent by');
  });

  it('keeps resolving inbound messages when no direction is required', () => {
    const { deps } = setup();
    recordMessage(
      deps.state,
      {
        appId: 'app',
        conversationId: 'conv-1',
        activityId: 'act-1',
        direction: 'inbound',
        legionMessageId: 'msg-1',
      },
      10,
    );
    expect(resolveMessageTarget(deps, 'app', { messageId: 'msg-1' })).toEqual({
      ok: true,
      value: { conversationId: 'conv-1', activityId: 'act-1' },
    });
  });
```

- [ ] **Step 2: Run the tests to verify they fail**

Run: `npm test -- src/tool-targets.test.ts`
Expected: the two direction tests fail because `direction` is not part of the argument type/behavior; the third test passes.

- [ ] **Step 3: Implement the direction filter**

In `src/tool-targets.ts`, add a `ResolveMessageArgs` interface and a `directionMismatch` helper above `resolveMessageTarget`, then replace the function with:

```ts
export interface ResolveMessageArgs {
  messageId: string;
  conversationId?: string;
  direction?: 'inbound' | 'outbound';
}

function directionMismatch(
  messageId: string,
  actual: 'inbound' | 'outbound',
  expected: 'inbound' | 'outbound',
): string {
  return expected === 'outbound' && actual === 'inbound'
    ? `message '${messageId}' was not sent by the caller's bot`
    : `message '${messageId}' is ${actual}, expected ${expected}`;
}

export function resolveMessageTarget(
  deps: TeamsToolDeps,
  appId: string,
  args: ResolveMessageArgs,
): Resolved<{ conversationId: string; activityId: string }> {
  const legionRecord = lookupMessageByLegionId(deps.state, args.messageId);
  if (legionRecord) {
    if (legionRecord.appId !== appId) {
      return fail(`message '${args.messageId}' belongs to another bot`);
    }
    if (args.direction !== undefined && legionRecord.direction !== args.direction) {
      return fail(directionMismatch(args.messageId, legionRecord.direction, args.direction));
    }
    return succeed({
      conversationId: legionRecord.conversationId,
      activityId: legionRecord.activityId,
    });
  }

  const record = lookupMessageByActivityId(deps.state, args.messageId, appId, args.conversationId);
  if (record) {
    if (args.direction !== undefined && record.direction !== args.direction) {
      return fail(directionMismatch(args.messageId, record.direction, args.direction));
    }
    return succeed({ conversationId: record.conversationId, activityId: record.activityId });
  }

  if (args.conversationId !== undefined) {
    const key = conversationForApp(deps.state, appId, args.conversationId);
    if (!key) {
      return fail(`conversation '${args.conversationId}' does not belong to the caller's bot`);
    }
    return succeed({ conversationId: args.conversationId, activityId: args.messageId });
  }

  return fail(`message '${args.messageId}' not found`);
}
```

- [ ] **Step 4: Run the tests to verify they pass**

Run: `npm test -- src/tool-targets.test.ts`
Expected: PASS for all tests in the file.

- [ ] **Step 5: Commit**

```bash
git add src/tool-targets.ts src/tool-targets.test.ts
git commit -m "feat(teams): filter message targets by direction"
```

---

### Task 2: Extract shared card preparation from `sendCardTool`

**Files:**
- Modify: `src/tools.ts:17-210`

**Interfaces:**
- Consumes: `validateButtons`, `toolButtonActions`, `MAX_CARD_ACTIONS`.
- Produces:
  - `prepareCard(card: Record<string, unknown>, buttons: unknown, maxCardBytes: number): { ok: true; card: Record<string, unknown> } | { ok: false; error: string }`
  - The returned error strings are unprefixed; each tool prefixes them with its own name.
  - `teams__send_card` behavior and error text are unchanged.

- [ ] **Step 1: Run the existing card tests to confirm a green baseline**

Run: `npm test -- src/tools.test.ts`
Expected: PASS. This is a refactor, so the existing suite is the safety net.

- [ ] **Step 2: Add the `prepareCard` helper**

In `src/tools.ts`, insert this function after `saveQuietly` and before `sendCardTool`:

```ts
function prepareCard(
  card: Record<string, unknown>,
  buttons: unknown,
  maxCardBytes: number,
): { ok: true; card: Record<string, unknown> } | { ok: false; error: string } {
  const checked = validateButtons(buttons);
  if (!checked.ok) return { ok: false, error: checked.error };

  const existingActions = Array.isArray(card.actions) ? card.actions : [];
  const actions = [...existingActions, ...toolButtonActions(checked.buttons)];
  if (checked.buttons.length > 0 && actions.length > MAX_CARD_ACTIONS) {
    return {
      ok: false,
      error: `card has ${actions.length} actions (at most ${MAX_CARD_ACTIONS} actions)`,
    };
  }
  const outgoingCard = actions.length ? { ...card, actions } : card;

  const bytes = Buffer.byteLength(JSON.stringify(outgoingCard), 'utf8');
  if (bytes > maxCardBytes) {
    return { ok: false, error: `card is ${bytes} bytes (max ${maxCardBytes})` };
  }
  return { ok: true, card: outgoingCard };
}
```

- [ ] **Step 3: Replace the inlined preparation in `sendCardTool`**

Replace the block from `const checked = validateButtons(raw.buttons);` through the `maxCardBytes` check with:

```ts
      const prepared = prepareCard(
        card as Record<string, unknown>,
        raw.buttons,
        deps.options.maxCardBytes,
      );
      if (!prepared.ok) return fail(`teams__send_card: ${prepared.error}`);
```

Then change the card attachment line from:

```ts
      activity.addCard('adaptive', outgoingCard as IAdaptiveCard);
```

to:

```ts
      activity.addCard('adaptive', prepared.card as IAdaptiveCard);
```

- [ ] **Step 4: Run the tests to verify the refactor is behavior-preserving**

Run: `npm test -- src/tools.test.ts`
Expected: PASS, including the button, action-cap, and `maxCardBytes` tests.

- [ ] **Step 5: Commit**

```bash
git add src/tools.ts
git commit -m "refactor(teams): share card preparation between card tools"
```

---

### Task 3: Add and register `teams__update_card`

**Files:**
- Modify: `src/tools.ts` (new tool function and `buildTeamsTools`)
- Test: `src/tools.test.ts`

**Interfaces:**
- Consumes:
  - `resolveCallerBot(deps, participantId): Resolved<CallerBot>`
  - `resolveMessageTarget(deps, appId, { messageId, conversationId?, direction? })` from Task 1
  - `prepareCard(card, buttons, maxCardBytes)` from Task 2
- Produces:
  - `updateCardTool(deps: TeamsToolDeps): Tool`
  - Tool name `teams__update_card`; parameters `messageId` (required), `conversationId` (optional), `card` (required), `buttons` (optional), `fallbackText` (optional), `aiLabel` (optional).
  - Success data `{ conversationId: string; activityId: string }`.
  - Registered in `buildTeamsTools` when `deps.options.tools.has('cards')`.

- [ ] **Step 1: Update the test imports and write the failing tests**

Change the import in `src/tools.test.ts` to include `updateCardTool`:

```ts
import {
  buildTeamsTools,
  sendCardTool,
  updateCardTool,
  postReactionTool,
  listConversationsTool,
} from './tools.js';
```

Append this new describe block after the `teams__send_card` block (before `teams__post_reaction`):

```ts
describe('teams__update_card', () => {
  const card = { type: 'AdaptiveCard', version: '1.4', body: [] };
  const conversations: TeamsState['conversations'] = {
    'app:alice': {
      conversationId: 'conv-1',
      conversationType: 'personal',
      updatedAt: '2026-01-01T00:00:00.000Z',
    },
  };

  it('updates a card by a recorded activity id without a conversation', async () => {
    const s = setup({ conversations });
    recordMessage(
      s.deps.state,
      { appId: 'app', conversationId: 'conv-1', activityId: 'act-out', direction: 'outbound' },
      10,
    );

    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: 'act-out',
      card,
    });

    expect(result.status).toBe('success');
    expect(result.data).toMatchObject({ conversationId: 'conv-1', activityId: 'act-out' });
    expect(s.sent).toHaveLength(1);
    expect(s.sent[0]?.conversationId).toBe('conv-1');
    const activity = s.sent[0]?.activity as {
      id?: string;
      attachments?: Array<{ contentType: string; content: { type?: string } }>;
    };
    expect(activity.id).toBe('act-out');
    expect(activity.attachments?.[0]?.contentType).toBe(
      'application/vnd.microsoft.card.adaptive',
    );
    expect(activity.attachments?.[0]?.content?.type).toBe('AdaptiveCard');
  });

  it('updates a raw activity id with a conversation', async () => {
    const s = setup({ conversations });
    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: 'act-raw',
      conversationId: 'conv-1',
      card,
    });
    expect(result.status).toBe('success');
    expect(s.sent[0]?.conversationId).toBe('conv-1');
    expect((s.sent[0]?.activity as { id?: string }).id).toBe('act-raw');
  });

  it('applies the fallback summary and AI label', async () => {
    const s = setup({ conversations });
    recordMessage(
      s.deps.state,
      { appId: 'app', conversationId: 'conv-1', activityId: 'act-out', direction: 'outbound' },
      10,
    );
    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: 'act-out',
      card,
      fallbackText: 'Working on it',
    });
    expect(result.status).toBe('success');
    const activity = s.sent[0]?.activity as {
      summary?: string;
      entities?: Array<{ additionalType?: string[] }>;
    };
    expect(activity.summary).toBe('Working on it');
    expect(
      activity.entities?.some((entity) => entity.additionalType?.includes('AIGeneratedContent')),
    ).toBe(true);
  });

  it('omits the AI label when aiLabel is false', async () => {
    const s = setup({ conversations });
    recordMessage(
      s.deps.state,
      { appId: 'app', conversationId: 'conv-1', activityId: 'act-out', direction: 'outbound' },
      10,
    );
    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: 'act-out',
      card,
      aiLabel: false,
    });
    expect(result.status).toBe('success');
    const activity = s.sent[0]?.activity as {
      entities?: Array<{ additionalType?: string[] }>;
    };
    expect(
      activity.entities?.some((entity) => entity.additionalType?.includes('AIGeneratedContent')),
    ).toBeFalsy();
  });

  it('uses the supplied card as the complete card and appends buttons', async () => {
    const s = setup({ conversations });
    recordMessage(
      s.deps.state,
      { appId: 'app', conversationId: 'conv-1', activityId: 'act-out', direction: 'outbound' },
      10,
    );
    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: 'act-out',
      card: {
        type: 'AdaptiveCard',
        version: '1.4',
        body: [{ type: 'TextBlock', text: 'Done' }],
      },
      buttons: [{ title: 'Refresh', tool: 'teams__list_conversations' }],
    });
    expect(result.status).toBe('success');
    const activity = s.sent[0]?.activity as {
      attachments?: Array<{ content: { actions?: unknown[] } }>;
    };
    expect(activity.attachments?.[0]?.content?.actions).toEqual([
      {
        type: 'Action.Execute',
        title: 'Refresh',
        data: { action: 'tool', tool: 'teams__list_conversations' },
      },
    ]);
  });

  it('rejects an unknown message id', async () => {
    const s = setup();
    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: 'nope',
      card,
    });
    expect(result.status).toBe('error');
    expect(result.error).toContain('not found');
  });

  it('rejects a message recorded for another bot', async () => {
    const s = setup();
    recordMessage(
      s.deps.state,
      {
        appId: 'other',
        conversationId: 'conv-1',
        activityId: 'act-other',
        direction: 'outbound',
        legionMessageId: 'msg-other',
      },
      10,
    );
    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: 'msg-other',
      card,
    });
    expect(result.status).toBe('error');
    expect(result.error).toContain('another bot');
  });

  it('rejects a recorded inbound Legion message id', async () => {
    const s = setup({ conversations });
    recordMessage(
      s.deps.state,
      {
        appId: 'app',
        conversationId: 'conv-1',
        activityId: 'act-in',
        direction: 'inbound',
        legionMessageId: 'msg-in',
      },
      10,
    );
    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: 'msg-in',
      card,
    });
    expect(result.status).toBe('error');
    expect(result.error).toContain('was not sent by');
  });

  it('rejects a non-object card', async () => {
    const s = setup({ conversations });
    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: 'act-out',
      card: [],
    });
    expect(result.status).toBe('error');
    expect(result.error).toContain('card must be an object');
  });

  it('rejects invalid buttons and more than six buttons', async () => {
    const s = setup({ conversations });
    recordMessage(
      s.deps.state,
      { appId: 'app', conversationId: 'conv-1', activityId: 'act-out', direction: 'outbound' },
      10,
    );
    const noTitle = await run(updateCardTool(s.deps), s.context, {
      messageId: 'act-out',
      card,
      buttons: [{ tool: 'teams__post_reaction' }],
    });
    expect(noTitle.status).toBe('error');
    expect(noTitle.error).toContain('title');

    const tooMany = await run(updateCardTool(s.deps), s.context, {
      messageId: 'act-out',
      card,
      buttons: Array.from({ length: 7 }, (_, index) => ({ title: `B${index}`, tool: 't' })),
    });
    expect(tooMany.status).toBe('error');
    expect(tooMany.error).toContain('at most 6');
  });

  it('rejects a card whose existing actions plus buttons exceed six', async () => {
    const s = setup({ conversations });
    recordMessage(
      s.deps.state,
      { appId: 'app', conversationId: 'conv-1', activityId: 'act-out', direction: 'outbound' },
      10,
    );
    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: 'act-out',
      card: {
        type: 'AdaptiveCard',
        version: '1.4',
        body: [],
        actions: Array.from({ length: 5 }, () => ({
          type: 'Action.Execute',
          title: 'x',
          data: {},
        })),
      },
      buttons: [
        { title: 'A', tool: 't' },
        { title: 'B', tool: 't' },
      ],
    });
    expect(result.status).toBe('error');
    expect(result.error).toContain('at most 6 actions');
  });

  it('enforces maxCardBytes', async () => {
    const s = setup({ conversations, options: { maxCardBytes: 10 } });
    recordMessage(
      s.deps.state,
      { appId: 'app', conversationId: 'conv-1', activityId: 'act-out', direction: 'outbound' },
      10,
    );
    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: 'act-out',
      card,
    });
    expect(result.status).toBe('error');
    expect(result.error).toContain('max 10');
  });

  it('reports SDK update failures and does not send a second message', async () => {
    const s = setup({ conversations });
    recordMessage(
      s.deps.state,
      { appId: 'app', conversationId: 'conv-1', activityId: 'act-out', direction: 'outbound' },
      10,
    );
    const send = vi.fn(async () => {
      throw new Error('update boom');
    });
    s.app.send = send;

    const result = await run(updateCardTool(s.deps), s.context, {
      messageId: 'act-out',
      card,
    });

    expect(result.status).toBe('error');
    expect(result.error).toContain('update boom');
    expect(send).toHaveBeenCalledTimes(1);
  });
});
```

Then update the tool-selection block at the bottom of `src/tools.test.ts` to account for the new tool:

```ts
describe('buildTeamsTools selection', () => {
  it('returns all four tools by default', () => {
    const s = setup();
    expect(buildTeamsTools(s.deps).map((tool) => tool.name)).toEqual([
      'teams__send_card',
      'teams__update_card',
      'teams__post_reaction',
      'teams__list_conversations',
    ]);
  });

  it('contributes both card tools when cards is enabled', () => {
    const s = setup({ options: { tools: ['cards'] } });
    expect(buildTeamsTools(s.deps).map((tool) => tool.name)).toEqual([
      'teams__send_card',
      'teams__update_card',
    ]);
  });

  it('returns only the enabled tools', () => {
    const s = setup({ options: { tools: ['reactions'] } });
    expect(buildTeamsTools(s.deps).map((tool) => tool.name)).toEqual(['teams__post_reaction']);
  });

  it('returns no tools when disabled', () => {
    const s = setup({ options: { tools: false } });
    expect(buildTeamsTools(s.deps)).toEqual([]);
  });
});
```

- [ ] **Step 2: Run the tests to verify they fail**

Run: `npm test -- src/tools.test.ts`
Expected: FAIL — `updateCardTool` is not exported, and the default tool list is missing `teams__update_card`.

- [ ] **Step 3: Implement `updateCardTool`**

Add this function to `src/tools.ts` after `sendCardTool` and before `postReactionTool`:

```ts
export function updateCardTool(deps: TeamsToolDeps): Tool {
  return {
    name: 'teams__update_card',
    description:
      "Replace the Adaptive Card on an existing Teams message through the caller's Teams bot. " +
      'The supplied card is the complete card; optional buttons run granted tools as the clicking user.',
    parameters: {
      type: 'object',
      properties: {
        messageId: {
          type: 'string',
          description: 'Legion message id or Teams activity id, e.g. the activityId from teams__send_card',
        },
        conversationId: {
          type: 'string',
          description:
            'Raw Teams conversation id; required when messageId is an activity id the connector has not recorded',
        },
        card: {
          type: 'object',
          description: 'Complete Adaptive Card JSON (schema version 1.4 or later)',
        },
        buttons: {
          type: 'array',
          description: 'Optional tool buttons. Each runs a granted tool as the clicking user.',
          items: {
            type: 'object',
            properties: {
              title: { type: 'string' },
              tool: { type: 'string' },
              args: { type: 'object' },
              resultCard: { type: 'object' },
            },
            required: ['title', 'tool'],
          },
        },
        fallbackText: {
          type: 'string',
          description: 'Plain-text summary shown when the card cannot render',
        },
        aiLabel: {
          type: 'boolean',
          description: 'Mark the message as AI-generated',
        },
      },
      required: ['messageId', 'card'],
    },
    async execute(args: unknown, context: ToolContext): Promise<ToolResult> {
      const raw = (args ?? {}) as Record<string, unknown>;
      const card = raw.card;
      if (typeof card !== 'object' || card === null || Array.isArray(card)) {
        return fail('teams__update_card: card must be an object');
      }

      const messageId = typeof raw.messageId === 'string' ? raw.messageId.trim() : '';
      if (!messageId) return fail('teams__update_card: messageId is required');

      const conversationId =
        typeof raw.conversationId === 'string' && raw.conversationId.trim()
          ? raw.conversationId.trim()
          : undefined;

      const caller = resolveCallerBot(deps, context.participant.id);
      if (!caller.ok) return fail(caller.error);

      const target = resolveMessageTarget(deps, caller.value.appId, {
        messageId,
        conversationId,
        direction: 'outbound',
      });
      if (!target.ok) return fail(target.error);

      const prepared = prepareCard(
        card as Record<string, unknown>,
        raw.buttons,
        deps.options.maxCardBytes,
      );
      if (!prepared.ok) return fail(`teams__update_card: ${prepared.error}`);

      const activity =
        typeof raw.fallbackText === 'string' && raw.fallbackText.trim()
          ? new MessageActivityInput('', { summary: raw.fallbackText })
          : new MessageActivityInput();
      activity.addCard('adaptive', prepared.card as IAdaptiveCard);
      activity.withId(target.value.activityId);

      const aiLabel = typeof raw.aiLabel === 'boolean' ? raw.aiLabel : deps.options.aiLabel;
      if (aiLabel) activity.addAiGenerated();

      try {
        await caller.value.app.send(target.value.conversationId, activity);
      } catch (error) {
        return fail(`teams__update_card: ${describeError(error)}`);
      }

      return ok({
        conversationId: target.value.conversationId,
        activityId: target.value.activityId,
      });
    },
  };
}
```

- [ ] **Step 4: Register the tool in `buildTeamsTools`**

Replace the `cards` branch at the bottom of `src/tools.ts`:

```ts
export function buildTeamsTools(deps: TeamsToolDeps): AnyTool[] {
  const tools: AnyTool[] = [];
  if (deps.options.tools.has('cards')) {
    tools.push(sendCardTool(deps));
    tools.push(updateCardTool(deps));
  }
  if (deps.options.tools.has('reactions')) tools.push(postReactionTool(deps));
  if (deps.options.tools.has('list')) tools.push(listConversationsTool(deps));
  return tools;
}
```

- [ ] **Step 5: Run the tests to verify they pass**

Run: `npm test -- src/tools.test.ts`
Expected: PASS for every test in the file.

- [ ] **Step 6: Run the full suite and typecheck**

Run: `npm test && npm run typecheck`
Expected: all tests pass; typecheck reports no errors.

- [ ] **Step 7: Commit**

```bash
git add src/tools.ts src/tools.test.ts
git commit -m "feat(teams): add teams__update_card"
```

---

### Task 4: Document the update tool in the README

**Files:**
- Modify: `README.md` (Tools section, tool table, grant example, targeting notes)

**Interfaces:**
- Consumes: the `teams__update_card` contract from Task 3.
- Produces: README documentation only; no code changes.

- [ ] **Step 1: Update the tool count and table**

Change:

```markdown
The connector contributes three Teams tools (controlled by the `tools` option):
```

to:

```markdown
The connector contributes four Teams tools (controlled by the `tools` option):
```

Add this row to the tool table immediately after the `teams__send_card` row:

```markdown
| `teams__update_card` | `messageId` (required Legion message id or Teams activity id), optional `conversationId`, `card` (required complete Adaptive Card object, schema 1.4+), optional `fallbackText`, optional `aiLabel`, optional `buttons` | Replace the card on an existing message the caller's bot sent. The supplied card is the complete card: text, summary, and actions not present are removed. Returns the conversation and activity IDs. |
```

- [ ] **Step 2: Update the grant example and authorization guidance**

Add `teams__update_card` to the grant example:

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

Extend the authorization guidance paragraph with:

```markdown
`teams__update_card` mutates a message the bot already posted, so treat it like
`teams__send_card` when deciding between `auto` and `requires_approval`.
```

- [ ] **Step 3: Add an "Updating cards" subsection**

Insert this subsection after the existing "Tool buttons" section and before "Targeting":

```markdown
### Updating cards

`teams__update_card` replaces an existing card message in place:

```json
{
  "messageId": "act-123",
  "card": { "type": "AdaptiveCard", "version": "1.4", "body": [] }
}
```

Use the `activityId` returned by `teams__send_card` as `messageId`. The card you
pass is the complete new card: body text, attachments, summary, and actions not
resent are removed, which is how you disable a button after a click. Pass
`fallbackText` and `aiLabel` again if you want them preserved. If `messageId` is
a raw activity id the connector has not recorded, also pass `conversationId`.

Teams rate-limits message updates (practically around one per second per
conversation), so update coarsely rather than streaming. If the update fails
(deleted message, wrong id), the tool returns an error and does not send a new
card.
```

- [ ] **Step 4: Add the targeting bullet**

Add this bullet to the "Targeting" list, after the `teams__post_reaction` bullet:

```markdown
- `teams__update_card` accepts a Legion message ID or a Teams activity ID as `messageId`, plus an optional `conversationId` for a raw activity ID the connector has not recorded. Only messages the caller's bot sent can be updated; recorded inbound messages are rejected.
```

- [ ] **Step 5: Verify the README renders and run the final checks**

Run: `npm test && npm run typecheck && npm run build`
Expected: tests pass, typecheck passes, build succeeds.

- [ ] **Step 6: Commit**

```bash
git add README.md
git commit -m "docs(teams): document teams__update_card"
```

---

## Self-Review

**Spec coverage**

- Dedicated `teams__update_card` gated under `cards` — Task 3, Steps 3-4.
- `messageId` + optional `conversationId` targeting — Task 3, Step 3.
- Outbound-only direction check — Task 1 and Task 3, Step 3.
- Full-card replace with optional `buttons`, 6-action cap, `maxCardBytes` — Task 2 and Task 3.
- `fallbackText` and `aiLabel` with connector default — Task 3, Step 3, and its tests.
- Return `{ conversationId, activityId }` — Task 3, Step 3, and its first test.
- Error-only failure, no fallback send — Task 3, Step 3, and its SDK-failure test.
- No state writes — Task 3 never calls `recordMessage` or `saveQuietly`.
- README docs — Task 4.
- No schema/option changes — Global Constraints and Tasks 1-4.

**Placeholder scan:** No TBD/TODO markers; every step has concrete code or an exact command.

**Type consistency:** `prepareCard` returns `{ ok: true; card: Record<string, unknown> }` in Task 2 and is consumed with the same shape in Task 3. `resolveMessageTarget`'s `ResolveMessageArgs` is defined in Task 1 and used with `direction: 'outbound'` in Task 3. `updateCardTool` returns `Tool`, matching the `run` helper's `ReturnType<typeof sendCardTool>` (both `Tool`).
