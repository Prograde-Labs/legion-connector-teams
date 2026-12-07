import { randomUUID } from 'node:crypto';
import type { ConnectorContext } from '@legion-collective/core';
import {
  accountRequesterKey, isAccountRequester, isExpiredAccountRequest, isOpenAccountRequest,
  reservedParticipantId, type AccountRequest, type AccountRequester,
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

  async decide(requestId: string, reviewerId: string, decision: AccountReviewDecision): Promise<DecisionResult> {
    const request = this.get(requestId);
    if (!request) throw new Error('Account request was not found or has expired');
    return this.withRequestLock(request.requester, async () => {
      const current = this.get(requestId);
      if (!current || isExpiredAccountRequest(current, this.now())) {
        throw new Error('Account request was not found or has expired');
      }
      if (!isOpenAccountRequest(current)) return { request: current, changed: false };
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

  private findRequest(requester: AccountRequester, openOnly = false): AccountRequest | undefined {
    const key = accountRequesterKey(requester);
    const now = this.now();
    let latestFinal: AccountRequest | undefined;
    for (const request of Object.values(this.options.state.accountRequests)) {
      if (accountRequesterKey(request.requester) !== key || isExpiredAccountRequest(request, now)) continue;
      if (isOpenAccountRequest(request)) return request;
      if (!openOnly && (!latestFinal || Date.parse(request.resolvedAt!) >= Date.parse(latestFinal.resolvedAt!))) {
        latestFinal = request;
      }
    }
    return latestFinal;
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
        if (isExpiredAccountRequest(entry, now)) delete accountRequests[id];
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

    const starting = request.status === 'pending';
    const creation = starting ? this.reserve(request, decision) : request.creation!;
    if (starting) {
      request = await this.persist({ ...request, status: 'creating', creation });
      if (this.owner(request)) return this.finish(request, 'already-paired');
    }
    if (request.status === 'creating') {
      const target = this.options.collective.get(creation.id);
      if (target) {
        if (starting) throw new Error(`Reserved participant ${creation.id} is in use; ask an operator to resolve it`);
        this.checkTarget(request, creation, target);
      } else {
        await this.create(request, reviewerId, creation);
      }
      request = await this.persist({ ...request, status: 'created' });
    }
    return this.pair(request, reviewerId, creation);
  }

  private reserve(request: AccountRequest, decision: Approval): Creation {
    const id = reservedParticipantId(request.id);
    if (this.options.collective.get(id)) {
      throw new Error(`Reserved participant ${id} is in use; ask an operator to resolve it`);
    }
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

  private async create(request: AccountRequest, reviewerId: string, creation: Creation): Promise<void> {
    const { result } = await this.options.ctx.callTool(reviewerId, 'create_user', {
      id: creation.id, name: creation.name, ...creation.settings,
    }, { conversationId: '' });
    if (result.status === 'success') return;
    if ((result.status === 'error' || result.status === 'rejected') && !this.options.collective.get(creation.id)) {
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
