import { randomUUID } from 'node:crypto';
import type { ConnectorContext } from '@legion-collective/core';
import {
  accountRequesterKey, isAccountRequester, isAccountReviewDelivery, isExpiredAccountRequest, isOpenAccountRequest,
  isReviewableAccountRequest,
  reservedParticipantId, type AccountRequest, type AccountRequester, type AccountReviewDelivery,
} from './account-request-state.js';
import type { CollectiveLike, DirectoryParticipant } from './directory.js';
import { resolveProvisionedUserDefaults, type ProvisionedUserDefaults } from './provision-defaults.js';
import { SerialQueue } from './serialize.js';
import type { StateStore, TeamsState } from './state.js';

export type AccountReviewDecision =
  | { action: 'approve'; name: string; settings: ProvisionedUserDefaults }
  | { action: 'decline'; reason?: string };

interface AccountRequestsOptions {
  state: TeamsState;
  store: Pick<StateStore, 'save'>;
  collective: CollectiveLike;
  ctx: ConnectorContext;
  now?: () => number;
}

type Creation = NonNullable<AccountRequest['creation']>;
type FinalStatus = 'approved' | 'declined' | 'already-paired';
type DecisionResult = { request: AccountRequest; changed: boolean };
type Approval = Extract<AccountReviewDecision, { action: 'approve' }>;

function isDefiniteCreateFailure(error: string | undefined, reviewerId: string, { settings }: Creation): boolean {
  if (!error) return false;
  // ConnectorContext flattens AuthEngine and tool errors to the same result shape.
  // Only recognize messages produced before create_user calls collective.add.
  if (error === 'hidden' || error === 'requires_approval' ||
      error === `Participant not found: ${reviewerId}` || error === 'Tool not found: create_user' ||
      error === 'argument scope unavailable: workspaceRoot missing' ||
      /^argument scope violation: create_user(?:\.|$)/.test(error)) return true;

  const root = settings.workspaceRoot?.trim();
  if (root && (error === `workspaceRoot is not a directory: ${root}` ||
      error === `workspaceRoot does not exist: ${root}`)) return true;
  if (settings.contacts?.some((id) => error === `Unknown participant id in contacts: ${id.trim()}`)) return true;

  // validateToolsMap returns these diagnostic forms before any storage work.
  return settings.tools !== undefined && (
    error.startsWith('scope.') || error === 'scope argument names must be non-empty' ||
    /^unknown constraint ".+" for /.test(error) || /^unknown argument ".+" for tool /.test(error)
  );
}

export class AccountRequests {
  private readonly queue = new SerialQueue();
  private readonly now: () => number;

  constructor(private readonly options: AccountRequestsOptions) {
    this.now = options.now ?? Date.now;
  }

  submit(requester: AccountRequester, input: { name: string; note?: string }): Promise<AccountRequest> {
    if (!isAccountRequester(requester)) return Promise.reject(new Error('Invalid account requester'));
    return this.withRequestLock(requester, async () => {
      const existing = this.findRequest(requester, true);
      if (existing) return existing;
      if (typeof input.name !== 'string' || !input.name.trim()) throw new Error('Account request name is required');
      if (input.note !== undefined && typeof input.note !== 'string') throw new Error('Invalid account request note');
      return this.persist({
        id: randomUUID(),
        requester: { ...requester },
        name: input.name,
        ...(input.note === undefined ? {} : { note: input.note }),
        createdAt: new Date(this.now()).toISOString(),
        status: 'pending',
      });
    });
  }

  lookup(requester: AccountRequester): AccountRequest | undefined {
    return this.findRequest(requester);
  }

  async deliverReview(
    requestId: string, send: (request: AccountRequest) => Promise<AccountReviewDelivery>,
  ): Promise<AccountRequest> {
    const request = this.get(requestId);
    if (!request) throw new Error('Account request was not found or has expired');
    return this.withRequestLock(request.requester, async () => {
      const current = this.get(requestId);
      if (!current || this.isExpired(current, this.now())) {
        throw new Error('Account request was not found or has expired');
      }
      if (!isReviewableAccountRequest(current)) throw new Error('Account request is no longer reviewable');
      this.assertNoConflictingRequests(current);
      if (current.reviewDelivery) return current;

      const delivery = await send(current);
      if (!isAccountReviewDelivery(delivery, current.requester)) {
        throw new Error('Invalid Teams review delivery receipt');
      }
      const recorded = await this.persist({ ...current, reviewDelivery: Object.freeze({ ...delivery }) });
      if (!this.get(requestId)) throw new Error('Account request expired during review delivery');
      return recorded;
    });
  }

  async decide(requestId: string, reviewerId: string, decision: AccountReviewDecision): Promise<DecisionResult> {
    const request = this.get(requestId);
    if (!request) throw new Error('Account request was not found or has expired');
    return this.withRequestLock(request.requester, async () => {
      const current = this.get(requestId);
      if (!current || this.isExpired(current, this.now())) {
        throw new Error('Account request was not found or has expired');
      }
      if (!isOpenAccountRequest(current)) return { request: current, changed: false };
      this.assertNoConflictingRequests(current);
      if (current.status === 'blocked') throw this.collisionError(current);
      if (decision.action === 'decline') {
        if (current.status !== 'pending') throw new Error('Cannot decline after account creation has started');
        return this.finish({
          ...current,
          ...(decision.reason === undefined ? {} : { declineReason: decision.reason }),
        }, 'declined');
      }
      return this.approve(current, reviewerId, decision);
    });
  }

  private get(id: string): AccountRequest | undefined {
    const { accountRequests } = this.options.state;
    return Object.hasOwn(accountRequests, id) ? accountRequests[id] : undefined;
  }

  private isExpired(request: AccountRequest, now: number): boolean {
    return isExpiredAccountRequest(request, now, this.options.collective);
  }

  private findRequest(requester: AccountRequester, openOnly = false): AccountRequest | undefined {
    const key = accountRequesterKey(requester);
    const now = this.now();
    let latestFinal: AccountRequest | undefined;
    for (const request of Object.values(this.options.state.accountRequests)) {
      if (accountRequesterKey(request.requester) !== key || this.isExpired(request, now)) continue;
      if (isOpenAccountRequest(request)) return request;
      if (!openOnly && (!latestFinal || Date.parse(request.resolvedAt!) >= Date.parse(latestFinal.resolvedAt!))) {
        latestFinal = request;
      }
    }
    return latestFinal;
  }

  private assertNoConflictingRequests(request: AccountRequest): void {
    const key = accountRequesterKey(request.requester);
    const now = this.now();
    const conflict = Object.values(this.options.state.accountRequests).some((other) =>
      other.id !== request.id && isOpenAccountRequest(other) && !this.isExpired(other, now) &&
      accountRequesterKey(other.requester) === key,
    );
    if (conflict) throw new Error(`Conflicting open account requests for ${request.id}; ask an operator to resolve them`);
  }

  private async withRequestLock<T>(requester: AccountRequester, work: () => Promise<T>): Promise<T> {
    let result!: T;
    await this.queue.run(accountRequesterKey(requester), async () => { result = await work(); });
    return result;
  }

  private async persist(request: AccountRequest): Promise<AccountRequest> {
    // Different requester locks can run concurrently, but state saves replace the same map.
    await this.queue.run('accountRequests', async () => {
      const { state, store } = this.options;
      const now = this.now();
      const accountRequests = { ...state.accountRequests, [request.id]: request };
      for (const [id, entry] of Object.entries(accountRequests)) {
        if (this.isExpired(entry, now)) delete accountRequests[id];
      }
      // Stage the replacement so a failed save leaves the prior map visible.
      await store.save({ ...state, accountRequests });
      state.accountRequests = accountRequests;
    });
    return request;
  }

  private owner(request: AccountRequest): DirectoryParticipant | undefined {
    return this.options.collective.findByIdentity('teams', request.requester.externalId);
  }

  private async finish(request: AccountRequest, status: FinalStatus): Promise<DecisionResult> {
    const final = await this.persist({ ...request, status, resolvedAt: new Date(this.now()).toISOString() });
    if (status === 'already-paired') {
      const reserved = request.creation ? `; reserved participant ${request.creation.id}` : '';
      console.warn(`[teams] Account request ${request.id}: Teams identity already paired elsewhere${reserved}`);
    }
    return { request: final, changed: true };
  }

  private async approve(request: AccountRequest, reviewerId: string, decision: Approval): Promise<DecisionResult> {
    const owner = this.owner(request);
    if (owner && owner.id !== request.creation?.id) return this.finish(request, 'already-paired');

    if (request.status === 'pending') {
      request = await this.persist({ ...request, status: 'reserved', creation: this.reserve(request, decision) });
    }
    const creation = request.creation!;
    if (request.status === 'reserved') {
      // A restart at reserved proves create_user was never dispatched for this ID.
      if (this.options.collective.get(creation.id)) return this.blockCollision(request);
      if (this.owner(request)) return this.finish(request, 'already-paired');
      request = await this.persist({ ...request, status: 'creating' });
      if (this.options.collective.get(creation.id)) return this.blockCollision(request);
      if (this.owner(request)) return this.finish(request, 'already-paired');
      await this.create(request, reviewerId, creation, true);
    } else if (request.status === 'creating') {
      const target = this.options.collective.get(creation.id);
      if (target) {
        this.checkTarget(request, creation, target);
        if (owner?.id === creation.id) return this.finish(request, 'approved');
        // The reservation does not prove that this connector created the target.
        throw new Error(
          `Creation of ${creation.id} is uncertain; ask an operator to verify the participant and manually pair ` +
          `the Teams identity for account request ${request.id} before retrying`,
        );
      }
      await this.create(request, reviewerId, creation, false);
    }
    if (request.status === 'creating') request = await this.persist({ ...request, status: 'created' });
    return this.pair(request, reviewerId, creation);
  }

  private async blockCollision(request: AccountRequest): Promise<never> {
    await this.persist({ ...request, status: 'blocked' });
    throw this.collisionError(request);
  }

  private collisionError(request: AccountRequest): Error {
    return new Error(`Reserved participant ${reservedParticipantId(request.id)} is in use; ask an operator to resolve it`);
  }

  private reserve(request: AccountRequest, decision: Approval): Creation {
    const id = reservedParticipantId(request.id);
    if (this.options.collective.get(id)) throw this.collisionError(request);
    if (typeof decision.name !== 'string' || !decision.name.trim()) throw new Error('Approved name is required');
    const settings = resolveProvisionedUserDefaults(decision.settings);
    if (settings === undefined) throw new Error('Approved settings are required');
    return { id, name: decision.name, settings: structuredClone(settings) };
  }

  private checkTarget(request: AccountRequest, creation: Creation, target: DirectoryParticipant | undefined): void {
    if (!target || target.type !== 'user' || (target.status ?? 'active') !== 'active' ||
        target.name !== creation.name || target.identities?.some(
          (identity) => identity.connector !== 'teams' || identity.externalId !== request.requester.externalId,
        )) {
      throw new Error(`Unexpected reserved participant ${creation.id}; ask an operator to resolve account request ${request.id}`);
    }
  }

  private async create(request: AccountRequest, reviewerId: string, creation: Creation, starting: boolean): Promise<void> {
    const { result } = await this.options.ctx.callTool(reviewerId, 'create_user', {
      id: creation.id, name: creation.name, ...creation.settings,
    }, { conversationId: '' });
    if (result.status === 'success') return;
    if (starting && result.status === 'error' && result.error === `Participant already exists: ${creation.id}`) {
      return this.blockCollision(request);
    }
    // A denial on retry says nothing about whether an earlier call wrote the participant.
    if (starting && result.status === 'error' && isDefiniteCreateFailure(result.error, reviewerId, creation) &&
        !this.options.collective.get(creation.id)) {
      const { creation: _creation, ...pending } = request;
      await this.persist({ ...pending, status: 'pending' });
    }
    throw new Error(`create_user failed: ${result.error ?? result.message ?? result.status}`);
  }

  private async pair(request: AccountRequest, reviewerId: string, creation: Creation): Promise<DecisionResult> {
    const owner = this.owner(request);
    if (owner && owner.id !== creation.id) return this.finish(request, 'already-paired');
    this.checkTarget(request, creation, this.options.collective.get(creation.id));
    if (owner) return this.finish(request, 'approved');

    const { result } = await this.options.ctx.callTool(reviewerId, 'pair', {
      participantId: creation.id, connector: 'teams', externalId: request.requester.externalId,
    }, { conversationId: '' });
    if (result.status === 'success') return this.finish(request, 'approved');

    const newOwner = this.owner(request);
    if (newOwner && newOwner.id !== creation.id) return this.finish(request, 'already-paired');
    throw new Error(`pair failed: ${result.error ?? result.message ?? result.status}`);
  }
}
