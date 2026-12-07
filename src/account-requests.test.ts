import type { ConnectorContext, ToolResult } from '@legion-collective/core';
import { describe, expect, it, vi } from 'vitest';
import { normalizeAccountRequests, type AccountReviewDelivery } from './account-request-state.js';
import { AccountRequests, type AccountReviewDecision } from './account-requests.js';
import type { DirectoryParticipant } from './directory.js';
import { emptyState, type TeamsState } from './state.js';

const requester = { appId: 'app', tenantId: 'tenant', externalId: 'aad', conversationId: 'dm' };
const delivery: AccountReviewDelivery = {
  appId: 'app', tenantId: 'tenant', conversationType: 'personal', conversationId: 'review-dm', activityId: 'card',
};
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
  const linkIdentity = async (args: PairArgs): Promise<ToolResult> => {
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
  };
  const pair = vi.fn(linkIdentity);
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
  const restart = (state = snapshots.at(-1)!) => build(structuredClone(state));
  const advance = (ms: number) => { time += ms; };
  return {
    service: build(emptyState()), restart, snapshots, store, participants, collective,
    callTool, create, pair, advance,
    manuallyPair: (participantId: string) => linkIdentity({ participantId, connector: 'teams', externalId: 'aad' }),
  };
}

describe('AccountRequests', () => {
  it('records one review receipt across concurrent sends and reuses it after reload', async () => {
    const { service, snapshots, restart } = fixture();
    const request = await service.submit(requester, { name: 'Taylor' });
    const send = vi.fn(async () => ({ ...delivery }));
    const [first, second] = await Promise.all([
      service.deliverReview(request.id, send),
      service.deliverReview(request.id, send),
    ]);
    expect(first).toEqual({ ...request, reviewDelivery: delivery });
    expect(second).toEqual(first);
    const stored = snapshots.at(-1)!;
    const reloaded = restart({ ...stored, accountRequests: normalizeAccountRequests(stored.accountRequests) });
    await expect(reloaded.deliverReview(request.id, send)).resolves.toEqual(first);
    expect(send).toHaveBeenCalledTimes(1);
  });

  it('retries a failed delivery with the same request ID', async () => {
    const { service } = fixture();
    const request = await service.submit(requester, { name: 'Taylor' });
    const send = vi.fn(async () => delivery).mockRejectedValueOnce(new Error('not installed'));
    await expect(service.deliverReview(request.id, send)).rejects.toThrow('not installed');
    expect(service.lookup(requester)).toEqual(request);
    await expect(service.deliverReview(request.id, send)).resolves.toEqual({ ...request, reviewDelivery: delivery });
    await service.deliverReview(request.id, send);
    expect(send).toHaveBeenCalledTimes(2);
  });

  it('does not expose an unsaved receipt and records a replacement on retry', async () => {
    const { service, store, restart } = fixture();
    const request = await service.submit(requester, { name: 'Taylor' });
    const replacement = { ...delivery, activityId: 'replacement' };
    const send = vi.fn(async () => replacement).mockResolvedValueOnce(delivery);
    store.save.mockRejectedValueOnce(new Error('Cannot save receipt'));
    await expect(service.deliverReview(request.id, send)).rejects.toThrow('Cannot save receipt');
    expect(service.lookup(requester)).toEqual(request);
    expect(restart().lookup(requester)).toEqual(request);
    await expect(service.deliverReview(request.id, send)).resolves.toEqual({ ...request, reviewDelivery: replacement });
  });

  it('does not send for a request closed by a preceding decision or expired before delivery', async () => {
    const { service, advance } = fixture();
    const request = await service.submit(requester, { name: 'Taylor' });
    const send = vi.fn(async () => delivery);
    const decision = service.decide(request.id, 'reviewer', { action: 'decline' });
    await expect(service.deliverReview(request.id, send)).rejects.toThrow(/no longer reviewable/i);
    await decision;
    const next = await service.submit(requester, { name: 'Taylor' });
    advance(week);
    await expect(service.deliverReview(next.id, send)).rejects.toThrow(/expired/i);
    expect(send).not.toHaveBeenCalled();
  });

  it('rejects delivery when another open request exists for the same Teams identity', async () => {
    const { service, snapshots, restart } = fixture();
    const request = await service.submit(requester, { name: 'Taylor' });
    const snapshot = snapshots.at(-1)!;
    snapshot.accountRequests.duplicate = {
      ...request, id: 'duplicate', requester: { ...requester, appId: 'another-bot' },
    };
    const send = vi.fn(async () => delivery);
    await expect(restart().deliverReview(request.id, send)).rejects.toThrow(/conflicting open account requests/i);
    expect(send).not.toHaveBeenCalled();
  });

  it('recovers the request without trusting malformed or misbound stored receipts', async () => {
    const { service } = fixture();
    const request = await service.submit(requester, { name: 'Taylor' });
    const channel = {
      ...delivery, conversationType: 'channel', conversationId: '19:channel@thread.tacv2',
      channelId: '19:channel@thread.tacv2', threadId: '19:channel@thread.tacv2;messageid=card',
    };
    expect(normalizeAccountRequests({ [request.id]: { ...request, reviewDelivery: channel } })[request.id])
      .toEqual({ ...request, reviewDelivery: channel });
    for (const invalid of [
      null, { ...delivery, appId: 'another-bot' }, { ...delivery, tenantId: 'another-tenant' },
      { ...delivery, activityId: ' ' }, { ...delivery, conversationId: ' ' },
      { ...delivery, conversationType: 'unknown' }, { ...delivery, channelId: channel.channelId },
      { ...channel, threadId: '19:channel@thread.tacv2;messageid=other-card' },
      { ...channel, channelId: 'another-channel' }, { ...channel, threadId: undefined },
    ]) {
      const loaded = normalizeAccountRequests({ [request.id]: { ...request, reviewDelivery: invalid } });
      expect(loaded[request.id]).toEqual(request);
      expect(loaded[request.id]).not.toHaveProperty('reviewDelivery');
    }
  });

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
      'pending', 'reserved', 'creating', 'created', 'approved',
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
    const { service, store, create, pair, restart, manuallyPair } = fixture();
    const request = await service.submit(requester, { name: 'Taylor' });
    const write = create.getMockImplementation()!;
    create.mockImplementationOnce(async (args) => {
      const result = await write(args);
      store.save.mockRejectedValueOnce(new Error('Cannot save creation'));
      return result;
    });
    await expect(service.decide(request.id, 'reviewer', approve)).rejects.toThrow('Cannot save creation');
    expect(pair).not.toHaveBeenCalled();
    expect(service.lookup(requester)?.status).toBe('creating');
    const recovered = restart();
    await expect(recovered.decide(request.id, 'reviewer', approve)).rejects.toThrow(/operator.*manually pair/i);
    expect(recovered.lookup(requester)?.status).toBe('creating');
    expect(await manuallyPair(`teams-request-${request.id}`)).toMatchObject({ status: 'success' });
    await expect(recovered.decide(request.id, 'reviewer', approve)).resolves.toMatchObject({
      request: { status: 'approved' }, changed: true,
    });
    expect(create).toHaveBeenCalledTimes(1);
    expect(pair).not.toHaveBeenCalled();
  });

  it.each([
    'argument scope violation: create_user.id does not match pattern',
    'requires_approval',
    'hidden',
    'Unknown participant id in contacts: missing',
    'workspaceRoot is not a directory: not-a-dir',
    'scope.participantId.pattern is not a valid regular expression',
  ])('reopens the pending request after a definite creation denial: %s', async (error) => {
    const { service, create, pair, restart } = fixture();
    const request = await service.submit(requester, { name: 'Taylor' });
    create.mockResolvedValueOnce({ status: 'error', error });
    await expect(service.decide(request.id, 'reviewer', {
      ...approve, settings: {
        contacts: ['missing'], workspaceRoot: 'not-a-dir',
        tools: { pair: { policy: 'auto', scope: { participantId: { pattern: '[' } } } },
      },
    })).rejects.toThrow(error);
    const recovered = restart();
    expect(recovered.lookup(requester)).toEqual(request);
    expect(pair).not.toHaveBeenCalled();
    await expect(recovered.decide(request.id, 'next-reviewer', {
      action: 'approve', name: 'Corrected', settings: {},
    })).resolves.toMatchObject({ request: { status: 'approved', creation: { name: 'Corrected' } } });
  });

  it('keeps a reservation when core returns an error after a write that is only visible after restart', async () => {
    const { service, restart, create, pair, participants, manuallyPair } = fixture();
    const request = await service.submit(requester, { name: 'Taylor' });
    const id = `teams-request-${request.id}`;
    const coreDisk = new Map<string, DirectoryParticipant>();
    create.mockImplementationOnce(async (args) => {
      coreDisk.set(id, { ...args, type: 'user', status: 'active' });
      return { status: 'error', error: 'EIO while writing participant' };
    });
    await expect(service.decide(request.id, 'reviewer', approve)).rejects.toThrow('EIO while writing participant');
    expect(participants.has(id)).toBe(false);
    participants.set(id, coreDisk.get(id)!);
    const recovered = restart();
    expect(recovered.lookup(requester)?.status).toBe('creating');
    await expect(recovered.decide(request.id, 'reviewer', approve)).rejects.toThrow(/operator.*manually pair/i);
    expect(await manuallyPair(id)).toMatchObject({ status: 'success' });
    await expect(recovered.decide(request.id, 'reviewer', approve)).resolves.toMatchObject({
      request: { status: 'approved' }, changed: true,
    });
    expect(create).toHaveBeenCalledTimes(1);
    expect(pair).not.toHaveBeenCalled();
  });

  it('keeps the reservation after an unknown rejection and a later definite denial', async () => {
    const { service, restart, create } = fixture();
    const request = await service.submit(requester, { name: 'Taylor' });
    create.mockResolvedValueOnce({ status: 'rejected', message: 'Unexpected downstream rejection' });
    await expect(service.decide(request.id, 'reviewer', approve)).rejects.toThrow('Unexpected downstream rejection');
    const recovered = restart();
    create.mockResolvedValueOnce({ status: 'error', error: 'hidden' });
    await expect(recovered.decide(request.id, 'reviewer', approve)).rejects.toThrow('hidden');
    expect(recovered.lookup(requester)?.status).toBe('creating');
  });

  it('reconciles a manually linked participant written before the creation call threw', async () => {
    const { service, restart, create, pair, manuallyPair } = fixture();
    const request = await service.submit(requester, { name: 'Taylor' });
    const write = create.getMockImplementation()!;
    create.mockImplementationOnce(async (args) => {
      await write(args);
      throw new Error('Interrupted after writing');
    });
    await expect(service.decide(request.id, 'reviewer', approve)).rejects.toThrow('Interrupted after writing');
    const recovered = restart();
    expect(recovered.lookup(requester)?.status).toBe('creating');
    await expect(recovered.decide(request.id, 'reviewer', approve)).rejects.toThrow(/operator.*manually pair/i);
    expect(await manuallyPair(`teams-request-${request.id}`)).toMatchObject({ status: 'success' });
    await expect(recovered.decide(request.id, 'reviewer', approve)).resolves.toMatchObject({
      request: { status: 'approved' }, changed: true,
    });
    expect(create).toHaveBeenCalledTimes(1);
    expect(pair).not.toHaveBeenCalled();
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

  it('never adopts a matching participant observed during reservation, including after restart', async () => {
    const { service, restart, store, participants, callTool, advance } = fixture();
    const request = await service.submit(requester, { name: 'Taylor' });
    const id = `teams-request-${request.id}`;
    const save = store.save.getMockImplementation()!;
    const otherParticipant = { id, name: 'Taylor A', type: 'user', status: 'active' };
    store.save.mockImplementationOnce(async (state) => {
      await save(state);
      participants.set(id, otherParticipant);
    });
    await expect(service.decide(request.id, 'reviewer', approve)).rejects.toThrow(/operator/i);
    advance(week + 1);
    const recovered = restart();
    expect(recovered.lookup(requester)).toMatchObject({ id: request.id, status: 'blocked' });
    await expect(recovered.decide(request.id, 'reviewer', approve)).rejects.toThrow(/operator/i);
    await expect(recovered.decide(request.id, 'reviewer', { action: 'decline' })).rejects.toThrow(/operator/i);
    expect(participants.get(id)).toEqual(otherParticipant);
    expect(callTool).not.toHaveBeenCalled();
  });

  it('does not adopt a pre-dispatch collision even if saving the block failed', async () => {
    const { service, restart, store, participants, callTool } = fixture();
    const request = await service.submit(requester, { name: 'Taylor' });
    const id = `teams-request-${request.id}`;
    const save = store.save.getMockImplementation()!;
    store.save.mockImplementationOnce(async (state) => {
      await save(state);
      participants.set(id, { id, name: 'Taylor A', type: 'user', status: 'active' });
      store.save.mockRejectedValueOnce(new Error('Cannot save block'));
    });
    await expect(service.decide(request.id, 'reviewer', approve)).rejects.toThrow('Cannot save block');
    const recovered = restart();
    expect(recovered.lookup(requester)?.status).toBe('reserved');
    await expect(recovered.decide(request.id, 'reviewer', approve)).rejects.toThrow(/operator/i);
    expect(restart().lookup(requester)?.status).toBe('blocked');
    expect(callTool).not.toHaveBeenCalled();
  });

  it.each(['interruption', 'failed block save'])(
    'does not adopt a matching collision during the creating save after %s',
    async (failure) => {
      const { service, restart, store, participants, callTool } = fixture();
      const request = await service.submit(requester, { name: 'Taylor' });
      const id = `teams-request-${request.id}`;
      const target = { id, name: 'Taylor A', type: 'user', status: 'active' };
      const save = store.save.getMockImplementation()!;
      store.save.mockImplementationOnce(save);
      store.save.mockImplementationOnce(async (state) => {
        expect(state.accountRequests[request.id].status).toBe('creating');
        await save(state);
        participants.set(id, target);
        if (failure === 'interruption') throw new Error('Interrupted after commit');
        store.save.mockRejectedValueOnce(new Error('Cannot save block'));
      });
      await expect(service.decide(request.id, 'reviewer', approve)).rejects.toThrow(
        failure === 'interruption' ? 'Interrupted after commit' : 'Cannot save block',
      );
      const recovered = restart();
      expect(recovered.lookup(requester)?.status).toBe('creating');
      await expect(recovered.decide(request.id, 'reviewer', approve)).rejects.toThrow(/operator.*manually pair/i);
      expect(recovered.lookup(requester)?.status).toBe('creating');
      expect(participants.get(id)).toEqual(target);
      expect(callTool).not.toHaveBeenCalled();
    },
  );

  it('never adopts a matching participant when the first create call reports an ID collision', async () => {
    const { service, restart, create, pair, participants } = fixture();
    const request = await service.submit(requester, { name: 'Taylor' });
    const id = `teams-request-${request.id}`;
    create.mockImplementationOnce(async (args) => {
      participants.set(id, { ...args, type: 'user', status: 'active' });
      return { status: 'error', error: `Participant already exists: ${id}` };
    });
    await expect(service.decide(request.id, 'reviewer', approve)).rejects.toThrow(/operator/i);
    await expect(restart().decide(request.id, 'reviewer', approve)).rejects.toThrow(/operator/i);
    expect(create).toHaveBeenCalledTimes(1);
    expect(pair).not.toHaveBeenCalled();
  });

  it('blocks both IDs when a loaded identity has two open partial requests', async () => {
    const { service, restart, snapshots, participants, callTool } = fixture();
    const first = await service.submit(requester, { name: 'First' });
    const secondId = 'hidden-id';
    const state = structuredClone(snapshots.at(-1)!);
    for (const [id, status] of [[first.id, 'created'], [secondId, 'creating']] as const) {
      const target = `teams-request-${id}`;
      state.accountRequests[id] = {
        ...first, id, status, creation: { id: target, name: 'Taylor A', settings: {} },
        ...(id === secondId ? { requester: { ...requester, appId: 'other-app', conversationId: 'other-dm' } } : {}),
      };
      participants.set(target, { id: target, name: 'Taylor A', type: 'user', status: 'active' });
    }
    const recovered = restart(state);
    expect(recovered.lookup(requester)?.id).toBe(first.id);
    await expect(recovered.decide(secondId, 'reviewer', approve)).rejects.toThrow(/conflict.*operator/i);
    await expect(recovered.decide(first.id, 'reviewer', approve)).rejects.toThrow(/conflict.*operator/i);
    await recovered.submit({ ...requester, externalId: 'other' }, { name: 'Other' });
    expect(snapshots.at(-1)!.accountRequests).toMatchObject(state.accountRequests);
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

  it('retains the partial target after a competing link until the orphan is removed', async () => {
    const { service, participants, pair, collective, snapshots, restart, advance } = fixture();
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
      const targetId = `teams-request-${request.id}`;
      expect(warn).toHaveBeenCalledWith(expect.stringContaining(targetId));
      participants.get(targetId)!.status = 'retired';

      advance(week + 1);
      const recovered = restart();
      await recovered.submit({ ...requester, externalId: 'other' }, { name: 'Other' });
      expect(snapshots.at(-1)!.accountRequests[request.id]).toMatchObject({
        status: 'already-paired', creation: { id: targetId },
      });
      expect(recovered.lookup(requester)?.id).toBe(request.id);
      expect(participants.delete(targetId)).toBe(true);
      await recovered.submit({ ...requester, externalId: 'next' }, { name: 'Next' });
      expect(snapshots.at(-1)!.accountRequests[request.id]).toBeUndefined();
      expect(recovered.lookup(requester)).toBeUndefined();
      expect(collective.findByIdentity('teams', 'aad')).toEqual(owner);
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
