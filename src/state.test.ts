import { chmod, mkdir, mkdtemp, readdir, readFile, stat, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { describe, expect, it, vi } from 'vitest';
import { emptyState, StateStore } from './state.js';

const isRoot = typeof process.getuid === 'function' && process.getuid() === 0;

async function backups(dir: string): Promise<string[]> {
  return (await readdir(dir)).filter((name) => name.startsWith('state.json.bak-'));
}

describe('StateStore', () => {
  it('returns empty v3 state when the file is missing', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'teams-state-'));
    await expect(new StateStore(dir).load()).resolves.toEqual(emptyState());
  });

  it('round-trips v3 state', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'teams-state-'));
    const store = new StateStore(dir);
    const state = emptyState();
    state.conversations['app:alice'] = {
      conversationId: 'conv-1',
      conversationType: 'personal',
      externalId: 'aad-1',
      updatedAt: '2026-11-21T00:00:00.000Z',
    };
    state.conversations['app:group:19:g@thread.v2'] = {
      conversationId: '19:g@thread.v2',
      conversationType: 'groupChat',
      externalId: '19:g@thread.v2',
      name: 'Engineering',
      updatedAt: '2026-11-21T00:00:00.000Z',
    };
    state.legionConversationTargets['thread-1'] = 'app:group:19:g@thread.v2';
    await store.save(state);
    await expect(store.load()).resolves.toEqual(state);
  });

  it('round-trips v3 message records', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'teams-state-'));
    const store = new StateStore(dir);
    const state = emptyState();
    state.messages['app:act-1'] = {
      appId: 'app',
      conversationId: 'conv-1',
      activityId: 'act-1',
      direction: 'inbound',
      legionMessageId: 'msg-1',
      createdAt: '2026-11-24T00:00:00.000Z',
    };
    state.legionMessages['msg-1'] = 'app:act-1';

    await store.save(state);
    await expect(store.load()).resolves.toEqual(state);
  });

  it('loads legacy v3 without losing any existing maps', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'teams-state-'));
    const legacy = {
      version: 3,
      conversations: { 'app:alice': {
        conversationId: 'dm', conversationType: 'personal', updatedAt: '2026-12-01T00:00:00.000Z',
      } },
      pendingPairs: { CODE: {
        appId: 'app', connector: 'teams', externalId: 'alice', expiresAt: '2026-12-02T00:00:00.000Z',
      } },
      legionConversations: { 'app:alice': 'thread' },
      legionConversationTargets: { thread: 'app:alice' },
      messages: { 'app:act': {
        appId: 'app', conversationId: 'dm', activityId: 'act', direction: 'inbound',
        legionMessageId: 'msg', createdAt: '2026-12-01T00:00:00.000Z',
      } },
      legionMessages: { msg: 'app:act' },
    };
    await writeFile(join(dir, 'state.json'), JSON.stringify(legacy));
    await expect(new StateStore(dir).load()).resolves.toEqual({ ...legacy, accountRequests: {} });
  });

  it('loads valid account requests and drops malformed entries independently', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'teams-state-'));
    const store = new StateStore(dir);
    const pending = {
      id: 'pending',
      requester: { appId: 'app', tenantId: 'tenant', externalId: 'alex', conversationId: 'dm' },
      name: 'Alex',
      note: 'Ops',
      status: 'pending',
      createdAt: '2026-12-01T00:00:00.000Z',
    };
    const created = {
      ...pending,
      id: 'created',
      status: 'created',
      creation: { id: 'teams-request-created', name: 'Alex A', settings: { contacts: [] } },
    };
    const blocked = {
      ...created,
      id: 'blocked',
      status: 'blocked',
      creation: { ...created.creation, id: 'teams-request-blocked' },
    };
    const reserved = {
      ...created,
      id: 'reserved',
      status: 'reserved',
      creation: { ...created.creation, id: 'teams-request-reserved' },
    };
    const state = {
      ...emptyState(),
      legionConversations: { 'app:alex': 'thread' },
      accountRequests: {
        pending,
        created,
        blocked,
        reserved,
        nullEntry: null,
        wrongKey: pending,
        badRoute: { ...pending, id: 'badRoute', requester: { externalId: 'alex' } },
        badStatus: { ...pending, id: 'badStatus', status: 'approved-soon' },
        badDate: { ...pending, id: 'badDate', createdAt: 'tomorrow' },
        noCreation: { ...pending, id: 'noCreation', status: 'creating' },
        badTarget: { ...created, id: 'badTarget' },
        badSettings: { ...created, id: 'badSettings', creation: {
          id: 'teams-request-badSettings', name: 'Alex A', settings: { contacts: 'all' },
        } },
        incompleteFinal: { ...pending, id: 'incompleteFinal', status: 'declined' },
      },
    };
    await writeFile(join(dir, 'state.json'), JSON.stringify(state));
    await expect(store.load()).resolves.toEqual({ ...state, accountRequests: { pending, created, blocked, reserved } });
  });

  it('preserves existing maps when the account request map is malformed', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'teams-state-'));
    const state = { ...emptyState(), legionMessages: { msg: 'app:act' }, accountRequests: [] };
    await writeFile(join(dir, 'state.json'), JSON.stringify(state));
    await expect(new StateStore(dir).load()).resolves.toEqual({ ...state, accountRequests: {} });
  });

  it('writes the file with mode 0600', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'teams-state-'));
    const store = new StateStore(dir);
    await store.save(emptyState());
    const mode = (await stat(join(dir, 'state.json'))).mode & 0o777;
    expect(mode).toBe(0o600);
  });

  it('cleans up the temporary file after a failed rename and reports the rename error', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'teams-state-'));
    await mkdir(join(dir, 'state.json'));
    await expect(new StateStore(dir).save(emptyState())).rejects.toMatchObject({ code: 'EISDIR' });
    expect(await readdir(dir)).toEqual(['state.json']);
  });

  it('serializes overlapping saves', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'teams-state-'));
    const store = new StateStore(dir);
    const first = emptyState();
    first.legionConversations['a'] = 'legion-a';
    const second = emptyState();
    second.legionConversations['b'] = 'legion-b';

    await expect(Promise.all([store.save(first), store.save(second)])).resolves.toHaveLength(2);

    await expect(store.load()).resolves.toEqual(second);
  });

  it('migrates v1 conversations and pending pairs', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'teams-state-'));
    await writeFile(join(dir, 'state.json'), JSON.stringify({
      version: 1,
      conversations: {
        'app:alice': {
          conversationId: 'conv-1',
          tenantId: 'tenant-1',
          serviceUrl: 'https://smba.trafficmanager.net/teams/',
          aadObjectId: 'aad-1',
          displayName: 'Alice',
          updatedAt: '2026-11-21T00:00:00.000Z',
        },
      },
      pendingPairs: {
        ABC234: {
          appId: 'app',
          aadObjectId: 'aad-2',
          expiresAt: '2026-11-22T00:00:00.000Z',
        },
      },
      legionConversations: { 'app:alice': 'thread-1' },
    }));
    await expect(new StateStore(dir).load()).resolves.toEqual({
      version: 3,
      conversations: {
        'app:alice': {
          conversationId: 'conv-1',
          conversationType: 'personal',
          externalId: 'aad-1',
          tenantId: 'tenant-1',
          serviceUrl: 'https://smba.trafficmanager.net/teams/',
          displayName: 'Alice',
          updatedAt: '2026-11-21T00:00:00.000Z',
        },
      },
      pendingPairs: {
        ABC234: {
          appId: 'app',
          connector: 'teams',
          externalId: 'aad-2',
          expiresAt: '2026-11-22T00:00:00.000Z',
        },
      },
      legionConversations: { 'app:alice': 'thread-1' },
      legionConversationTargets: {},
      messages: {},
      legionMessages: {},
      accountRequests: {},
    });
  });

  it('skips null and non-object entries during v1 migration', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'teams-state-'));
    await writeFile(join(dir, 'state.json'), JSON.stringify({
      version: 1,
      conversations: {
        'app:alice': {
          conversationId: 'conv-1',
          aadObjectId: 'aad-1',
          updatedAt: '2026-11-21T00:00:00.000Z',
        },
        'app:null': null,
        'app:array': [],
        'app:string': 'not-a-record',
      },
      pendingPairs: {
        GOOD01: {
          appId: 'app',
          aadObjectId: 'aad-2',
          expiresAt: '2026-11-22T00:00:00.000Z',
        },
        NULL01: null,
        STR001: 'not-a-record',
        ARR001: [],
      },
      legionConversations: {},
    }));
    await expect(new StateStore(dir).load()).resolves.toEqual({
      version: 3,
      conversations: {
        'app:alice': {
          conversationId: 'conv-1',
          conversationType: 'personal',
          externalId: 'aad-1',
          updatedAt: '2026-11-21T00:00:00.000Z',
        },
      },
      pendingPairs: {
        GOOD01: {
          appId: 'app',
          connector: 'teams',
          externalId: 'aad-2',
          expiresAt: '2026-11-22T00:00:00.000Z',
        },
      },
      legionConversations: {},
      legionConversationTargets: {},
      messages: {},
      legionMessages: {},
      accountRequests: {},
    });
  });

  it('defaults a missing target map on load', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'teams-state-'));
    await writeFile(join(dir, 'state.json'), JSON.stringify({
      version: 2,
      conversations: {},
      pendingPairs: {},
      legionConversations: {},
    }));
    await expect(new StateStore(dir).load()).resolves.toEqual(emptyState());
  });

  it('migrates v2 state to v3 with empty message maps', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'teams-state-'));
    await writeFile(
      join(dir, 'state.json'),
      JSON.stringify({
        version: 2,
        conversations: {
          'app:alice': {
            conversationId: 'conv-1',
            conversationType: 'personal',
            externalId: 'aad-1',
            updatedAt: '2026-11-21T00:00:00.000Z',
          },
        },
        pendingPairs: {},
        legionConversations: { 'app:alice': 'thread-1' },
        legionConversationTargets: { 'thread-1': 'app:alice' },
      }),
    );

    await expect(new StateStore(dir).load()).resolves.toEqual({
      version: 3,
      conversations: {
        'app:alice': {
          conversationId: 'conv-1',
          conversationType: 'personal',
          externalId: 'aad-1',
          updatedAt: '2026-11-21T00:00:00.000Z',
        },
      },
      pendingPairs: {},
      legionConversations: { 'app:alice': 'thread-1' },
      legionConversationTargets: { 'thread-1': 'app:alice' },
      messages: {},
      legionMessages: {},
      accountRequests: {},
    });
  });

  it('backs up corrupt state and starts fresh', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'teams-state-'));
    await writeFile(join(dir, 'state.json'), '{not json');
    const store = new StateStore(dir);
    const warn = vi.spyOn(console, 'warn').mockImplementation(() => {});
    try {
      await expect(store.load()).resolves.toEqual(emptyState());
      const [saved] = await backups(dir);
      expect(warn).toHaveBeenCalledWith(`[teams] Corrupt state backed up to ${join(dir, saved)}`);
      expect(JSON.stringify(warn.mock.calls)).not.toContain('{not json');
    } finally { warn.mockRestore(); }
    const raw = await readFile(join(dir, 'state.json'), 'utf8').catch(() => null);
    expect(raw).toBeNull();
    const saved = await backups(dir);
    expect(saved).toHaveLength(1);
    await expect(readFile(join(dir, saved[0]), 'utf8')).resolves.toBe('{not json');
  });

  it.each([
    [
      'non-object map',
      '{"version":2,"conversations":[],"pendingPairs":{},"legionConversations":{},"legionConversationTargets":{}}',
    ],
    [
      'unsupported version',
      '{"version":3,"conversations":{},"pendingPairs":{},"legionConversations":{}}',
    ],
  ])('backs up valid JSON with malformed shape: %s', async (_label, contents) => {
    const dir = await mkdtemp(join(tmpdir(), 'teams-state-'));
    await writeFile(join(dir, 'state.json'), contents);
    const store = new StateStore(dir);
    await expect(store.load()).resolves.toEqual(emptyState());
    const raw = await readFile(join(dir, 'state.json'), 'utf8').catch(() => null);
    expect(raw).toBeNull();
    const saved = await backups(dir);
    expect(saved).toHaveLength(1);
    await expect(readFile(join(dir, saved[0]), 'utf8')).resolves.toBe(contents);
  });

  it('propagates read errors other than ENOENT', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'teams-state-'));
    await mkdir(join(dir, 'state.json'));
    await expect(new StateStore(dir).load()).rejects.toMatchObject({ code: 'EISDIR' });
  });

  it.skipIf(isRoot)('propagates backup failures', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'teams-state-'));
    await writeFile(join(dir, 'state.json'), '{not json');
    await chmod(dir, 0o500);
    try {
      await expect(new StateStore(dir).load()).rejects.toMatchObject({ code: 'EACCES' });
    } finally {
      await chmod(dir, 0o700);
    }
  });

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
});
