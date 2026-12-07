import type { ConnectorContext, ToolResult } from '@legion-collective/core';
import { describe, expect, it, vi } from 'vitest';
import { AccountRequests, type AccountReviewDecision } from './account-requests.js';
import type { DirectoryParticipant } from './directory.js';
import { emptyState, type TeamsState } from './state.js';

const requester = { appId: 'app', tenantId: 'tenant', externalId: 'aad', conversationId: 'dm' };
const approve: AccountReviewDecision = {
  action: 'approve', name: 'Taylor A', settings: { contacts: [], tools: {} },
};
const week = 7 * 24 * 60 * 60 * 1000;

function fixture() {
  const participants = new Map<string, DirectoryParticipant>();
  const collective = {
    list: () => [...participants.values()],
    get: (id: string) => participants.get(id),
    findByIdentity: (connector: string, externalId: string) =>
      [...participants.values()].find((participant) => participant.identities?.some(
        (identity) => identity.connector === connector && identity.externalId === externalId,
      )),
  };
  const snapshots: TeamsState[] = [];
  const store = { save: vi.fn(async (state: TeamsState) => { snapshots.push(structuredClone(state)); }) };
  const create = vi.fn(async ({ id, name }: { id: string; name: string }): Promise<ToolResult> => {
    if (participants.has(id)) return { status: 'error', error: 'Duplicate participant' };
    participants.set(id, { id, name, type: 'user', status: 'active' });
    return { status: 'success', data: { id } };
  });
  type PairArgs = {
    participantId: string; connector: string; externalId: string;
  };
  const pair = vi.fn(async (args: PairArgs): Promise<ToolResult> => {
    const { participantId, connector, externalId } = args;
    const participant = participants.get(participantId);
    const owner = collective.findByIdentity(connector, externalId);
    if (!participant || (owner && owner.id !== participantId)) {
      return { status: 'error', error: 'Cannot attach identity' };
    }
    participants.set(participantId, {
      ...participant,
      identities: [...(participant.identities ?? []), { connector, externalId }],
    });
    return { status: 'success', data: args };
  });
  const callTool = vi.fn<ConnectorContext['callTool']>(async (_caller, tool, args) => {
    if (tool === 'create_user') return { result: await create(args as { id: string; name: string }), conversationId: '' };
    if (tool === 'pair') return { result: await pair(args as PairArgs), conversationId: '' };
    throw new Error(`Unexpected tool ${tool}`);
  });
  const ctx = { callTool } as unknown as ConnectorContext;
  let time = Date.parse('2026-12-01T00:00:00.000Z');
  const build = (state: TeamsState) => new AccountRequests({
    state, store, collective, ctx, now: () => time,
  });
  const restart = () => build(structuredClone(snapshots.at(-1)!));
  const advance = (ms: number) => { time += ms; };
  return {
    service: build(emptyState()), restart, snapshots, store, participants, collective,
    callTool, create, pair, advance,
  };
}

describe('AccountRequests', () => {
  it('deduplicates concurrent submission across bots, retaining the original DM', async () => {
    const { service, store, restart } = fixture();
    const otherBot = { ...requester, appId: 'other-app', conversationId: 'other-dm' };
    const [first, duplicate] = await Promise.all([
      service.submit(requester, { name: 'Taylor', note: 'Ops' }),
      service.submit(otherBot, { name: 'Other' }),
    ]);

    expect(first).toMatchObject({ requester, name: 'Taylor', note: 'Ops', status: 'pending' });
    expect(duplicate).toEqual(first);
    expect(store.save).toHaveBeenCalledTimes(1);
    expect(restart().lookup(otherBot)).toEqual(first);
  });

  it('keeps the same sender in another tenant separate', async () => {
    const { service } = fixture();
    const otherTenant = { ...requester, tenantId: 'other-tenant' };
    const first = await service.submit(requester, { name: 'Taylor' });
    const other = await service.submit(otherTenant, { name: 'Taylor' });
    expect(other.id).not.toBe(first.id);
    expect(service.lookup(requester)).toEqual(first);
    expect(service.lookup(otherTenant)).toEqual(other);
  });

  it('serializes concurrent approval and decline, authorizes tools as the reviewer and uses edited settings', async () => {
    const { service, callTool, collective, snapshots } = fixture();
    const request = await service.submit(requester, { name: 'Taylor' });
    const id = `teams-request-${request.id}`;

    const [first, second] = await Promise.all([
      service.decide(request.id, 'approver', approve),
      service.decide(request.id, 'decliner', { action: 'decline' }),
    ]);
    expect(first).toMatchObject({ request: { status: 'approved' }, changed: true });
    expect(second).toEqual({ request: first.request, changed: false });
    expect(callTool.mock.calls).toEqual([
      ['approver', 'create_user', { id, name: 'Taylor A', contacts: [], tools: {} }, { conversationId: '' }],
      ['approver', 'pair', { participantId: id, connector: 'teams', externalId: 'aad' }, { conversationId: '' }],
    ]);
    expect(collective.findByIdentity('teams', 'aad')?.id).toBe(id);
    expect(snapshots.map((state) => state.accountRequests[request.id].status)).toEqual([
      'pending', 'creating', 'created', 'approved',
    ]);
  });

  it('declines without calling core tools and replays the saved result', async () => {
    const { service, callTool, restart } = fixture();
    const request = await service.submit(requester, { name: 'Taylor' });
    const decision = await service.decide(request.id, 'reviewer', { action: 'decline', reason: 'Wait' });
    expect(decision).toMatchObject({ request: { status: 'declined', declineReason: 'Wait' }, changed: true });
    expect(restart().lookup(requester)).toEqual(decision.request);
    await expect(restart().decide(request.id, 'reviewer', approve)).resolves.toEqual({
      request: decision.request, changed: false,
    });
    expect(callTool).not.toHaveBeenCalled();
  });

  it('does not create a participant when saving the reservation fails', async () => {
    const { service, store, callTool, restart } = fixture();
    const request = await service.submit(requester, { name: 'Taylor' });
    store.save.mockRejectedValueOnce(new Error('Cannot save'));
    await expect(service.decide(request.id, 'reviewer', approve)).rejects.toThrow('Cannot save');
    expect(callTool).not.toHaveBeenCalled();
    expect(service.lookup(requester)).toEqual(request);
    expect(restart().lookup(requester)).toEqual(request);
  });

  it('does not publish a failed transition in a concurrent save for another identity', async () => {
    const { service, store, callTool, restart } = fixture();
    const request = await service.submit(requester, { name: 'Taylor' });
    const other = { ...requester, externalId: 'other' };
    store.save.mockImplementationOnce(async () => {
      expect(service.lookup(requester)).toEqual(request);
      throw new Error('Cannot save');
    });
    const failedDecision = service.decide(request.id, 'reviewer', approve);
    const otherSubmission = service.submit(other, { name: 'Other' });
    await expect(failedDecision).rejects.toThrow('Cannot save');
    const otherRequest = await otherSubmission;
    expect(restart().lookup(other)).toEqual(otherRequest);
    expect(restart().lookup(requester)).toEqual(request);
    expect(callTool).not.toHaveBeenCalled();
  });

  it('does not pair before the successful creation is durable in connector state', async () => {
    const { service, store, create, pair, restart } = fixture();
    const request = await service.submit(requester, { name: 'Taylor' });
    store.save.mockImplementationOnce(store.save.getMockImplementation()!);
    store.save.mockRejectedValueOnce(new Error('Cannot save creation'));
    await expect(service.decide(request.id, 'reviewer', approve)).rejects.toThrow('Cannot save creation');
    expect(pair).not.toHaveBeenCalled();
    expect(service.lookup(requester)?.status).toBe('creating');
    await expect(restart().decide(request.id, 'reviewer', approve)).resolves.toMatchObject({
      request: { status: 'approved' }, changed: true,
    });
    expect(create).toHaveBeenCalledTimes(1);
    expect(pair).toHaveBeenCalledTimes(1);
  });

  it('reopens the pending request after a definite creation denial without a participant', async () => {
    const { service, create, pair, restart } = fixture();
    const request = await service.submit(requester, { name: 'Taylor' });
    create.mockResolvedValueOnce({ status: 'error', error: 'Out of scope' });
    await expect(service.decide(request.id, 'reviewer', approve)).rejects.toThrow(/out of scope/i);
    const recovered = restart();
    expect(recovered.lookup(requester)).toEqual(request);
    expect(pair).not.toHaveBeenCalled();
    await expect(recovered.decide(request.id, 'next-reviewer', {
      action: 'approve', name: 'Corrected', settings: {},
    })).resolves.toMatchObject({ request: { status: 'approved', creation: { name: 'Corrected' } } });
  });

  it('reconciles a participant written before the creation call threw', async () => {
    const { service, restart, create, pair } = fixture();
    const request = await service.submit(requester, { name: 'Taylor' });
    const write = create.getMockImplementation()!;
    create.mockImplementationOnce(async (args) => {
      await write(args);
      throw new Error('Interrupted after writing');
    });
    await expect(service.decide(request.id, 'reviewer', approve)).rejects.toThrow('Interrupted after writing');
    const recovered = restart();
    expect(recovered.lookup(requester)?.status).toBe('creating');
    await expect(recovered.decide(request.id, 'reviewer', approve)).resolves.toMatchObject({
      request: { status: 'approved' }, changed: true,
    });
    expect(create).toHaveBeenCalledTimes(1);
    expect(pair).toHaveBeenCalledTimes(1);
  });

  it('does not adopt a mismatched participant at the reserved ID on recovery', async () => {
    const { service, restart, create, pair, participants } = fixture();
    const request = await service.submit(requester, { name: 'Taylor' });
    const id = `teams-request-${request.id}`;
    create.mockRejectedValueOnce(new Error('Interrupted'));
    await expect(service.decide(request.id, 'reviewer', approve)).rejects.toThrow('Interrupted');
    participants.set(id, {
      id, name: 'Taylor A', type: 'user', status: 'active',
      identities: [{ connector: 'matrix', externalId: 'different' }],
    });

    await expect(restart().decide(request.id, 'reviewer', approve)).rejects.toThrow(/operator/i);
    expect(restart().lookup(requester)?.status).toBe('creating');
    expect(create).toHaveBeenCalledTimes(1);
    expect(pair).not.toHaveBeenCalled();
  });

  it('does not create over a pre-existing participant with the generated reservation ID', async () => {
    const { service, participants, callTool } = fixture();
    const request = await service.submit(requester, { name: 'Taylor' });
    const id = `teams-request-${request.id}`;
    participants.set(id, { id, name: 'Taylor A', type: 'user', status: 'active' });
    await expect(service.decide(request.id, 'reviewer', approve)).rejects.toThrow(/operator/i);
    expect(service.lookup(requester)).toEqual(request);
    expect(callTool).not.toHaveBeenCalled();
  });

  it('leaves an uncertain creation reserved when no participant can be reconciled', async () => {
    const { service, restart, create } = fixture();
    const request = await service.submit(requester, { name: 'Taylor' });
    create.mockResolvedValueOnce({ status: 'pending_approval', approvalId: 'approval' });
    await expect(service.decide(request.id, 'reviewer', approve)).rejects.toThrow(/create_user/i);
    const recovered = restart();
    expect(recovered.lookup(requester)?.status).toBe('creating');
    await expect(recovered.decide(request.id, 'reviewer', { action: 'decline' })).rejects.toThrow(/decline/i);
    await expect(recovered.decide(request.id, 'reviewer', {
      action: 'approve', name: 'Ignored on retry', settings: {},
    })).resolves.toMatchObject({ request: { status: 'approved', creation: { name: 'Taylor A' } } });
    expect(create.mock.calls[1]).toEqual(create.mock.calls[0]);
  });

  it('resumes only pairing after a partial creation, even after seven days', async () => {
    const { service, restart, create, pair, advance } = fixture();
    const request = await service.submit(requester, { name: 'Taylor' });
    pair.mockResolvedValueOnce({ status: 'error', error: 'Scope' });
    await expect(service.decide(request.id, 'reviewer', approve)).rejects.toThrow(/pair/i);
    advance(week + 1);
    const recovered = restart();
    expect(recovered.lookup(requester)?.status).toBe('created');
    await expect(recovered.submit(requester, { name: 'Duplicate' })).resolves.toMatchObject({ id: request.id });
    await expect(recovered.decide(request.id, 'reviewer', { action: 'decline' })).rejects.toThrow(/decline/i);
    await expect(recovered.decide(request.id, 'reviewer', {
      action: 'approve', name: 'Ignored on retry', settings: {},
    })).resolves.toMatchObject({
      request: { status: 'approved', creation: { name: 'Taylor A', settings: { contacts: [], tools: {} } } },
      changed: true,
    });
    expect(create).toHaveBeenCalledTimes(1);
    expect(pair).toHaveBeenCalledTimes(2);
  });

  it('reconciles the existing reserved owner if saving the approved outcome failed', async () => {
    const { service, restart, pair, store, create } = fixture();
    const request = await service.submit(requester, { name: 'Taylor' });
    const write = pair.getMockImplementation()!;
    pair.mockImplementationOnce(async (args) => {
      const result = await write(args);
      store.save.mockRejectedValueOnce(new Error('Cannot save outcome'));
      return result;
    });
    await expect(service.decide(request.id, 'reviewer', approve)).rejects.toThrow('Cannot save outcome');
    expect(service.lookup(requester)?.status).toBe('created');
    await expect(restart().decide(request.id, 'reviewer', approve)).resolves.toMatchObject({
      request: { status: 'approved' }, changed: true,
    });
    expect(create).toHaveBeenCalledTimes(1);
    expect(pair).toHaveBeenCalledTimes(1);
  });

  it('expires pending requests by submission time and finals by resolution time, pruning on a later write', async () => {
    const { service, advance, snapshots, callTool } = fixture();
    const pending = await service.submit(requester, { name: 'Pending' });
    const other = { ...requester, externalId: 'other' };
    const final = await service.submit(other, { name: 'Declined' });
    advance(week - 1);
    await service.decide(final.id, 'reviewer', { action: 'decline' });
    advance(1);
    expect(service.lookup(requester)).toBeUndefined();
    expect(service.lookup(other)?.status).toBe('declined');
    await expect(service.decide(pending.id, 'reviewer', approve)).rejects.toThrow(/expired/i);
    advance(week);
    expect(service.lookup(other)).toBeUndefined();
    await expect(service.decide(final.id, 'reviewer', approve)).rejects.toThrow(/expired/i);
    const next = await service.submit(requester, { name: 'Next' });
    expect(next.id).not.toBe(pending.id);
    expect(Object.keys(snapshots.at(-1)!.accountRequests)).toEqual([next.id]);
    expect(callTool).not.toHaveBeenCalled();
  });

  it('does not create or replace an account if another path already paired the identity', async () => {
    const { service, participants, callTool, collective } = fixture();
    const warn = vi.spyOn(console, 'warn').mockImplementation(() => {});
    try {
      const request = await service.submit(requester, { name: 'Taylor' });
      const owner = { id: 'original', identities: [{ connector: 'teams', externalId: 'aad' }] };
      participants.set(owner.id, owner);
      await expect(service.decide(request.id, 'reviewer', approve)).resolves.toMatchObject({
        request: { status: 'already-paired' }, changed: true,
      });
      expect(callTool).not.toHaveBeenCalled();
      expect(collective.findByIdentity('teams', 'aad')).toEqual(owner);
      expect(warn).toHaveBeenCalledWith(expect.stringContaining(request.id));
    } finally {
      warn.mockRestore();
    }
  });

  it('records another owner appearing during pairing and logs the partial target', async () => {
    const { service, participants, pair, collective } = fixture();
    const warn = vi.spyOn(console, 'warn').mockImplementation(() => {});
    try {
      const request = await service.submit(requester, { name: 'Taylor' });
      const owner = { id: 'original', identities: [{ connector: 'teams', externalId: 'aad' }] };
      const link = pair.getMockImplementation()!;
      pair.mockImplementationOnce(async (args) => {
        participants.set(owner.id, owner);
        return link(args);
      });
      await expect(service.decide(request.id, 'reviewer', approve)).resolves.toMatchObject({
        request: { status: 'already-paired' }, changed: true,
      });
      expect(collective.findByIdentity('teams', 'aad')).toEqual(owner);
      expect(warn).toHaveBeenCalledWith(expect.stringContaining(`teams-request-${request.id}`));
    } finally {
      warn.mockRestore();
    }
  });

  it('checks identity ownership again after persisting the reservation', async () => {
    const { service, store, participants, callTool } = fixture();
    const warn = vi.spyOn(console, 'warn').mockImplementation(() => {});
    try {
      const request = await service.submit(requester, { name: 'Taylor' });
      const save = store.save.getMockImplementation()!;
      store.save.mockImplementationOnce(async (state) => {
        await save(state);
        participants.set('original', { id: 'original', identities: [{ connector: 'teams', externalId: 'aad' }] });
      });
      await expect(service.decide(request.id, 'reviewer', approve)).resolves.toMatchObject({
        request: { status: 'already-paired' }, changed: true,
      });
      expect(callTool).not.toHaveBeenCalled();
    } finally {
      warn.mockRestore();
    }
  });
});
