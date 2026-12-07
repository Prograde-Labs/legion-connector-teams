import type { IAdaptiveCard } from '@microsoft/teams.cards';
import { describe, expect, it } from 'vitest';
import {
  accountRequestCard, accountRequestStatusCard, accountReviewCard,
  readAccountRequestInput, readAccountReviewDecision,
} from './account-request-cards.js';
import type { AccountRequest } from './account-request-state.js';

const pending: AccountRequest = {
  id: 'request-1',
  requester: {
    appId: 'bot-id', tenantId: 'tenant-id', externalId: 'sender-id', conversationId: 'dm-route',
  },
  name: '[Taylor](https://example.test)',
  note: '[More details](https://example.test) <at>reviewer</at>',
  createdAt: '2026-12-07T00:00:00Z',
  status: 'pending',
};

function inputs(card: IAdaptiveCard) {
  return card.body?.filter((element) => element.type === 'Input.Text') ?? [];
}

describe('account request cards', () => {
  it('prefills the request form and includes the visibility notice and pairing fallback', () => {
    const card = accountRequestCard(pending.name, 'ABCD1234');
    expect(inputs(card)).toEqual([
      expect.objectContaining({ id: 'name', value: pending.name, maxLength: 120 }),
      expect.objectContaining({ id: 'note', maxLength: 500 }),
    ]);
    expect(card.actions).toEqual([
      expect.objectContaining({ type: 'Action.Execute', verb: 'account-request', data: {} }),
    ]);
    expect(JSON.stringify(card.body)).toMatch(/name and note.*visible/i);
    expect(JSON.stringify(card.body)).toContain('/pair ABCD1234');
  });

  it('prefills JSON settings and uses only the request ID and decision in action data', () => {
    const card = accountReviewCard(pending, {
      groups: ['staff'],
      contacts: [],
      contactGroups: ['assistants'],
      workspaceRoot: 'teams',
      tools: { communicate: { policy: 'auto', scope: { to: { enum: ['helpdesk'] } } } },
    });
    const approve = card.actions?.filter((action) => action.type === 'Action.ShowCard')
      .find((action) => action.title === 'Approve')?.card;
    expect(approve?.type).toBe('AdaptiveCard');
    expect(inputs(approve!)).toEqual([
      expect.objectContaining({ id: 'name', value: pending.name, maxLength: 120 }),
      expect.objectContaining({ id: 'groups', value: '["staff"]' }),
      expect.objectContaining({ id: 'contacts', value: '[]' }),
      expect.objectContaining({ id: 'contactGroups', value: '["assistants"]' }),
      expect.objectContaining({ id: 'workspaceRoot', value: 'teams', maxLength: 1024 }),
      expect.objectContaining({ id: 'tools' }),
    ]);
    expect(JSON.parse(inputs(approve!).find(({ id }) => id === 'tools')!.value!)).toEqual({
      communicate: { policy: 'auto', scope: { to: { enum: ['helpdesk'] } } },
      approval_response: 'auto',
      list_conversations: 'auto',
      get_conversation: 'auto',
      query_usage: 'auto',
      compact_conversation: 'auto',
    });
    expect(approve?.actions).toEqual([
      expect.objectContaining({
        type: 'Action.Execute', verb: 'account-review', associatedInputs: 'auto',
        data: { requestId: 'request-1', action: 'approve' },
      }),
    ]);
  });

  it('scopes the decline invoke to the optional reason by keeping the parent text-only and the forms siblings', () => {
    const card = accountReviewCard(pending, {});
    expect(card.body?.every(({ type }) => type === 'TextBlock' || type === 'RichTextBlock')).toBe(true);
    expect(card.actions).toEqual([
      expect.objectContaining({ type: 'Action.ShowCard', title: 'Approve' }),
      expect.objectContaining({ type: 'Action.ShowCard', title: 'Decline' }),
    ]);
    const decline = card.actions?.filter((action) => action.type === 'Action.ShowCard')
      .find((action) => action.title === 'Decline')?.card;
    expect(decline?.type).toBe('AdaptiveCard');
    expect(decline?.body).toEqual([
      expect.objectContaining({ type: 'Input.Text', id: 'reason', maxLength: 500 }),
    ]);
    expect(inputs(decline!)[0]?.isRequired).not.toBe(true);
    expect(decline?.actions).toEqual([
      expect.objectContaining({
        type: 'Action.Execute', verb: 'account-review', associatedInputs: 'auto',
        data: { requestId: 'request-1', action: 'decline' },
      }),
    ]);
  });

  it('shows requester-authored text as literal runs without inline actions', () => {
    const card = accountReviewCard(pending, {}, 'Check the submitted fields.');
    expect(card.body).toEqual(expect.arrayContaining([
      expect.objectContaining({
        type: 'RichTextBlock',
        inlines: [{ type: 'TextRun', text: `Requested name: ${pending.name}` }],
      }),
      expect.objectContaining({
        type: 'RichTextBlock',
        inlines: [{ type: 'TextRun', text: `Note: ${pending.note}` }],
      }),
    ]));
    expect(JSON.stringify(card.body)).toContain('Check the submitted fields.');
  });

  it.each(['reserved', 'creating', 'created', 'blocked', 'approved', 'declined', 'already-paired'] as const)(
    'makes the review card read-only when %s', (status) => {
      const card = accountReviewCard({ ...pending, status }, {});
      expect(inputs(card)).toEqual([]);
      expect(card.actions ?? []).toEqual([]);
    },
  );

  it('displays the final decline decision and reason as text', () => {
    const card = accountReviewCard({ ...pending, status: 'declined', declineReason: pending.note }, {});
    expect(JSON.stringify(card.body)).toMatch(/declined/i);
    expect(card.body).toEqual(expect.arrayContaining([
      expect.objectContaining({
        type: 'RichTextBlock',
        inlines: [{ type: 'TextRun', text: `Reason: ${pending.note}` }],
      }),
    ]));
  });

  it('adds only a delivery retry action when requested', () => {
    const status = accountRequestStatusCard('Request pending.');
    expect(inputs(status)).toEqual([]);
    expect(status.actions ?? []).toEqual([]);
    const retry = accountRequestStatusCard('Delivery failed.', true);
    expect(inputs(retry)).toEqual([]);
    expect(retry.actions).toEqual([
      expect.objectContaining({ type: 'Action.Execute', verb: 'account-request-retry', data: {} }),
    ]);
  });
});

describe('readAccountRequestInput', () => {
  it('trims text and reads only the name and note', () => {
    expect(readAccountRequestInput({
      name: ' Taylor ', note: ' Hello ', externalId: 'another-user', conversationId: 'other-chat',
    })).toEqual({ name: 'Taylor', note: 'Hello' });
    expect(readAccountRequestInput({ name: ' Taylor ', note: '  ' })).toEqual({ name: 'Taylor' });
  });

  it.each([
    [null, /object/i], [{ name: '  ' }, /name/i], [{ name: 42 }, /name/i],
    [{ name: 'n'.repeat(121) }, /name/i], [{ name: 'Taylor', note: 'n'.repeat(501) }, /note/i],
  ])('rejects invalid request input %#', (data, error) => {
    expect(() => readAccountRequestInput(data)).toThrow(error);
  });
});

describe('readAccountReviewDecision', () => {
  it('keeps an empty contact list and uses the edited tool map verbatim', () => {
    expect(readAccountReviewDecision({
      action: 'approve', name: ' Taylor ', contacts: '[]', tools: '{}',
    })).toEqual({ action: 'approve', name: 'Taylor', settings: { contacts: [], tools: {} } });
  });

  it('omits blank optional settings and treats blank tools as no grants', () => {
    expect(readAccountReviewDecision({
      action: 'approve', name: 'Taylor', groups: ' ', contacts: ' ', contactGroups: ' ',
      workspaceRoot: ' ', tools: ' ', operator: true, participantId: 'chosen-id',
    })).toEqual({ action: 'approve', name: 'Taylor', settings: { tools: {} } });
  });

  it('parses array and scoped policy JSON without merging default grants', () => {
    expect(readAccountReviewDecision({
      action: 'approve', name: 'Taylor', groups: ' ["staff"] ', contactGroups: '[]',
      workspaceRoot: ' teams ', tools: '{"communicate":{"policy":"auto","scope":{"to":{"enum":["helpdesk"]}}}}',
    })).toEqual({
      action: 'approve', name: 'Taylor', settings: {
        groups: ['staff'], contactGroups: [], workspaceRoot: 'teams',
        tools: { communicate: { policy: 'auto', scope: { to: { enum: ['helpdesk'] } } } },
      },
    });
  });

  it.each([
    [{ action: 'other' }, /action/i],
    [{ name: '' }, /name/i],
    [{ name: 'n'.repeat(121) }, /name/i],
    [{ groups: '{}' }, /groups/i],
    [{ contacts: [] }, /contacts/i],
    [{ contactGroups: '[""]' }, /contactGroups/i],
    [{ workspaceRoot: 'r'.repeat(1025) }, /workspaceRoot/i],
    [{ tools: '[]' }, /tools/i],
    [{ tools: 'null' }, /tools/i],
    [{ tools: '{"communicate":"deny"}' }, /tools/i],
    [{ action: 'decline', reason: 'r'.repeat(501) }, /reason/i],
  ])('rejects invalid review input %#', (fields, error) => {
    expect(() => readAccountReviewDecision({ action: 'approve', name: 'Taylor', ...fields })).toThrow(error);
  });

  it('does not echo malformed JSON', () => {
    expect(() => readAccountReviewDecision({
      action: 'approve', name: 'Taylor', tools: '{secret raw text',
    })).toThrow(/^tools must be valid JSON\.$/);
  });

  it('does not parse approval inputs when declining', () => {
    expect(readAccountReviewDecision({
      action: 'decline', reason: ' Duplicate ', name: 42, tools: '{invalid',
    })).toEqual({ action: 'decline', reason: 'Duplicate' });
    expect(readAccountReviewDecision({ action: 'decline', reason: '  ' })).toEqual({ action: 'decline' });
  });
});
