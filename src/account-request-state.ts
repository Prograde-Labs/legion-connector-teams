import { resolveProvisionedUserDefaults, type ProvisionedUserDefaults } from './provision-defaults.js';

export interface AccountRequester {
  appId: string;
  tenantId: string;
  externalId: string;
  conversationId: string;
}

export interface AccountRequest {
  id: string;
  requester: AccountRequester;
  name: string;
  note?: string;
  createdAt: string;
  resolvedAt?: string;
  status: 'pending' | 'reserved' | 'creating' | 'created' | 'blocked' | 'approved' | 'declined' | 'already-paired';
  creation?: { id: string; name: string; settings: ProvisionedUserDefaults };
  declineReason?: string;
}

const retentionMs = 7 * 24 * 60 * 60 * 1000;

export function accountRequesterKey({ tenantId, externalId }: AccountRequester): string {
  return JSON.stringify([tenantId, externalId]);
}

export function reservedParticipantId(requestId: string): string {
  return `teams-request-${requestId}`;
}

export function isOpenAccountRequest(request: AccountRequest): boolean {
  return request.status === 'pending' || request.status === 'reserved' || request.status === 'creating' ||
    request.status === 'created' || request.status === 'blocked';
}

export function isExpiredAccountRequest(request: AccountRequest, now: number): boolean {
  if (isOpenAccountRequest(request) && request.status !== 'pending') return false;
  return now - Date.parse(request.resolvedAt ?? request.createdAt) >= retentionMs;
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function nonBlank(value: unknown): value is string {
  return typeof value === 'string' && value.trim() !== '';
}

function isTimestamp(value: unknown): value is string {
  return typeof value === 'string' &&
    /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d+)?Z$/.test(value) &&
    Number.isFinite(Date.parse(value));
}

export function isAccountRequester(value: unknown): value is AccountRequester {
  return isRecord(value) && nonBlank(value.appId) && nonBlank(value.tenantId) &&
    nonBlank(value.externalId) && nonBlank(value.conversationId);
}

function isCreation(value: unknown, requestId: string): boolean {
  if (!isRecord(value) || value.id !== reservedParticipantId(requestId) || !nonBlank(value.name)) return false;
  try {
    return resolveProvisionedUserDefaults(value.settings) !== undefined;
  } catch {
    return false;
  }
}

function isAccountRequest(value: unknown, id: string): value is AccountRequest {
  if (!isRecord(value) || !nonBlank(id) || value.id !== id ||
      !isAccountRequester(value.requester) || !nonBlank(value.name) ||
      !isTimestamp(value.createdAt) || (value.note !== undefined && typeof value.note !== 'string')) {
    return false;
  }
  if (value.declineReason !== undefined &&
      (value.status !== 'declined' || typeof value.declineReason !== 'string')) return false;

  switch (value.status) {
    case 'pending':
      return value.resolvedAt === undefined && value.creation === undefined;
    case 'reserved':
    case 'creating':
    case 'created':
    case 'blocked':
      return value.resolvedAt === undefined && isCreation(value.creation, id);
    case 'approved':
      return isTimestamp(value.resolvedAt) && isCreation(value.creation, id);
    case 'declined':
      return isTimestamp(value.resolvedAt) && value.creation === undefined;
    case 'already-paired':
      return isTimestamp(value.resolvedAt) && (value.creation === undefined || isCreation(value.creation, id));
    default:
      return false;
  }
}

export function normalizeAccountRequests(value: unknown): Record<string, AccountRequest> {
  if (!isRecord(value)) return {};
  const requests: Array<[string, AccountRequest]> = [];
  for (const [id, entry] of Object.entries(value)) {
    if (isAccountRequest(entry, id)) requests.push([id, entry]);
  }
  return Object.fromEntries(requests);
}
