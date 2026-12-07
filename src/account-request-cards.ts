import type { IAdaptiveCard, IRichTextBlock, IShowCardAction, ITextBlock } from '@microsoft/teams.cards';
import type { AccountRequest } from './account-request-state.js';
import type { AccountReviewDecision } from './account-requests.js';
import {
  provisionedUserSettings, resolveProvisionedUserDefaults, type ProvisionedUserDefaults,
} from './provision-defaults.js';

const MAX_NAME = 120;
const MAX_NOTE_OR_REASON = 500;
const MAX_WORKSPACE_ROOT = 1024;

const reviewStatus: Record<AccountRequest['status'], string> = {
  pending: 'Account request pending review',
  reserved: 'Account approval in progress',
  creating: 'Account creation in progress',
  created: 'Account created; Teams pairing pending',
  blocked: 'Account approval blocked; manual follow-up required',
  approved: 'Account request approved',
  declined: 'Account request declined',
  'already-paired': 'Request closed; the requester is already paired',
};

function heading(text: string): ITextBlock {
  return { type: 'TextBlock', text, weight: 'Bolder', wrap: true };
}

function plainText(text: string): IRichTextBlock {
  // Teams renders TextRun as literal text; links require an explicit selectAction.
  return { type: 'RichTextBlock', inlines: [{ type: 'TextRun', text }] };
}

// The Teams SDK looks up card.action.* using data.action. Reviewer choices use data.decision.
export function accountRequestCard(suggestedName: string, code: string): IAdaptiveCard {
  return {
    type: 'AdaptiveCard',
    version: '1.4',
    body: [
      heading('Request a Legion account'),
      { type: 'TextBlock', text: 'Your name and note will be visible in the review conversation.', wrap: true },
      {
        type: 'Input.Text', id: 'name', label: 'Display name', maxLength: MAX_NAME,
        value: suggestedName.trim().slice(0, MAX_NAME), isRequired: true, errorMessage: 'Enter a display name.',
      },
      { type: 'Input.Text', id: 'note', label: 'Note (optional)', maxLength: MAX_NOTE_OR_REASON, isMultiline: true },
      plainText(`You can also pair directly: /pair ${code} (or /pair ${code} <participant-id>).`),
    ],
    actions: [{
      type: 'Action.Execute', title: 'Submit request', verb: 'account-request', data: { action: 'account-request' },
    }],
  };
}

function reviewForm(
  requestId: string, decision: AccountReviewDecision['action'], body: NonNullable<IAdaptiveCard['body']>,
): IShowCardAction {
  return {
    type: 'Action.ShowCard',
    title: decision === 'approve' ? 'Approve' : 'Decline',
    card: {
      type: 'AdaptiveCard',
      body,
      actions: [{
        type: 'Action.Execute', title: 'Confirm', verb: 'account-review',
        associatedInputs: 'auto', data: { action: 'account-review', requestId, decision },
      }],
    },
  };
}

export function accountReviewCard(
  request: AccountRequest, settings: ProvisionedUserDefaults, message?: string,
): IAdaptiveCard {
  const body: NonNullable<IAdaptiveCard['body']> = [
    heading(reviewStatus[request.status]),
    plainText(`Requested name: ${request.name}`),
  ];
  if (request.note) body.push(plainText(`Note: ${request.note}`));
  if (request.declineReason) body.push(plainText(`Reason: ${request.declineReason}`));
  if (message) body.push(plainText(message));

  const card: IAdaptiveCard = { type: 'AdaptiveCard', version: '1.4', body };
  if (request.status !== 'pending') {
    if (request.status === 'reserved' || request.status === 'creating' || request.status === 'created') {
      card.actions = [{
        type: 'Action.Execute', title: 'Retry pairing', verb: 'account-review', associatedInputs: 'none',
        data: { action: 'account-review', requestId: request.id, decision: 'approve' },
      }];
    }
    return card;
  }

  // An invoke gathers inputs from its own card and its ancestors, never a sibling.
  card.actions = [
    reviewForm(request.id, 'approve', [
      { type: 'Input.Text', id: 'name', label: 'Name for approval', value: request.name, maxLength: MAX_NAME },
      {
        type: 'Input.Text', id: 'groups', label: 'Groups (JSON array)',
        value: JSON.stringify(settings.groups), isMultiline: true,
      },
      {
        type: 'Input.Text', id: 'contacts', label: 'Contacts (JSON array)',
        value: JSON.stringify(settings.contacts), isMultiline: true,
      },
      {
        type: 'Input.Text', id: 'contactGroups', label: 'Contact groups (JSON array)',
        value: JSON.stringify(settings.contactGroups), isMultiline: true,
      },
      {
        type: 'Input.Text', id: 'workspaceRoot', label: 'Workspace root',
        value: settings.workspaceRoot, maxLength: MAX_WORKSPACE_ROOT,
      },
      {
        type: 'Input.Text', id: 'tools', label: 'Tool policies (JSON object)',
        value: JSON.stringify(provisionedUserSettings(settings).tools), isMultiline: true,
      },
    ]),
    reviewForm(request.id, 'decline', [{
      type: 'Input.Text', id: 'reason', label: 'Decline reason (optional)',
      maxLength: MAX_NOTE_OR_REASON, isMultiline: true,
    }]),
  ];
  return card;
}

export function accountRequestStatusCard(message: string, retryDelivery = false): IAdaptiveCard {
  return {
    type: 'AdaptiveCard',
    version: '1.4',
    body: [plainText(message)],
    ...(retryDelivery ? {
      actions: [{
        type: 'Action.Execute', title: 'Retry delivery', verb: 'account-request-retry',
        data: { action: 'account-request-retry' },
      }],
    } : {}),
  };
}

function formFields(data: unknown): Record<string, unknown> {
  if (typeof data !== 'object' || data === null || Array.isArray(data)) {
    throw new Error('Card data must be an object.');
  }
  return { ...data };
}

function readText(value: unknown, field: string, maxLength?: number): string | undefined {
  if (value === undefined) return undefined;
  if (typeof value !== 'string') throw new Error(`${field} must be text.`);
  const text = value.trim();
  if (maxLength !== undefined && text.length > maxLength) {
    throw new Error(`${field} must be at most ${maxLength} characters.`);
  }
  return text || undefined;
}

function readName(value: unknown): string {
  const name = readText(value, 'name', MAX_NAME);
  if (!name) throw new Error('A display name is required.');
  return name;
}

function readJson(value: unknown, field: string): unknown {
  // The invoke handler applies the configured byte limit to the submitted payload.
  const text = readText(value, field);
  if (text === undefined) return undefined;
  try {
    return JSON.parse(text);
  } catch {
    throw new Error(`${field} must be valid JSON.`);
  }
}

export function readAccountRequestInput(data: unknown): { name: string; note?: string } {
  const fields = formFields(data);
  const name = readName(fields.name);
  const note = readText(fields.note, 'note', MAX_NOTE_OR_REASON);
  return note === undefined ? { name } : { name, note };
}

export function readAccountReviewDecision(data: unknown): AccountReviewDecision {
  const fields = formFields(data);
  if (fields.decision === 'decline') {
    const reason = readText(fields.reason, 'reason', MAX_NOTE_OR_REASON);
    return reason === undefined ? { action: 'decline' } : { action: 'decline', reason };
  }
  if (fields.decision !== 'approve') throw new Error('Review action must be approve or decline.');

  const name = readName(fields.name);
  const tools = readJson(fields.tools, 'tools');
  const settings: Record<string, unknown> = { tools: tools === undefined ? {} : tools };
  for (const field of ['groups', 'contacts', 'contactGroups'] as const) {
    const value = readJson(fields[field], field);
    if (value !== undefined) settings[field] = value;
  }
  const workspaceRoot = readText(fields.workspaceRoot, 'workspaceRoot', MAX_WORKSPACE_ROOT);
  if (workspaceRoot !== undefined) settings.workspaceRoot = workspaceRoot;
  try {
    return { action: 'approve', name, settings: resolveProvisionedUserDefaults(settings)! };
  } catch (error) {
    // Template diagnostics can include tool names from the submitted JSON.
    if (error instanceof Error && error.message.startsWith('provisionedUserDefaults.tools')) {
      throw new Error('tools must be a JSON object of valid tool policies.');
    }
    throw error;
  }
}
