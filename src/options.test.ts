import { describe, expect, it } from 'vitest';
import { resolveOptions } from './options.js';

describe('resolveOptions account requests', () => {
  it('leaves account requests disabled when omitted', () => {
    expect(resolveOptions({}).accountRequests).toBeUndefined();
  });

  it('trims the review destination under the default pairing policy', () => {
    expect(resolveOptions({
      accountRequests: { reviewDestinationParticipantId: '  teams-onboarding  ' },
    }).accountRequests).toEqual({ reviewDestinationParticipantId: 'teams-onboarding' });
  });

  it.each(['auto-provision', 'reject', 'fallback'] as const)('leaves the feature inactive under %s', (unknownUserPolicy) => {
    expect(resolveOptions({
      unknownUserPolicy,
      accountRequests: { reviewDestinationParticipantId: 'teams-onboarding' },
    }).accountRequests).toBeUndefined();
  });

  it.each([
    null, [], 'teams-onboarding', new Map(), {},
    { reviewDestinationParticipantId: '  ' },
    { reviewDestinationParticipantId: 42 },
    { reviewDestinationParticipantId: 'teams-onboarding', fallback: 'other' },
  ])('rejects invalid account request configuration %j', (accountRequests) => {
    expect(() => resolveOptions({ accountRequests: accountRequests as never })).toThrow(/accountRequests/);
  });

  it('validates the configuration even under an incompatible policy', () => {
    expect(() => resolveOptions({
      unknownUserPolicy: 'reject',
      accountRequests: { reviewDestinationParticipantId: '' },
    })).toThrow(/accountRequests\.reviewDestinationParticipantId/);
  });
});

describe('resolveOptions provisioned user defaults', () => {
  it('leaves the template undefined when omitted', () => {
    expect(resolveOptions({}).provisionedUserDefaults).toBeUndefined();
  });

  it('preserves explicit contact restrictions and scoped tool policies', () => {
    const provisionedUserDefaults = {
      contacts: [],
      tools: { communicate: { policy: 'auto' as const, scope: { to: { enum: ['helpdesk'] } } } },
    };
    expect(resolveOptions({ provisionedUserDefaults }).provisionedUserDefaults)
      .toEqual(provisionedUserDefaults);
  });

  it('keeps own tool entries even when a tool name matches an object property', () => {
    const tools = Object.create(null, {
      communicate: { value: 'requires_approval', enumerable: true },
      ['__proto__']: { value: 'auto', enumerable: true },
    });
    const resolved = resolveOptions({ provisionedUserDefaults: { tools } }).provisionedUserDefaults?.tools;
    expect(resolved).toEqual({ communicate: 'requires_approval', ['__proto__']: 'auto' });
    expect(Object.getPrototypeOf(resolved)).toBe(Object.prototype);
  });

  it('rejects an unsupported provisioning field', () => {
    expect(() => resolveOptions({
      provisionedUserDefaults: { operator: true } as never,
    })).toThrow(/provisionedUserDefaults\.operator/);
  });

  it.each([
    [null, /provisionedUserDefaults/],
    [[], /provisionedUserDefaults/],
    ['template', /provisionedUserDefaults/],
    [{ groups: 'staff' }, /provisionedUserDefaults\.groups/],
    [{ contacts: [''] }, /provisionedUserDefaults\.contacts/],
    [{ contactGroups: [42] }, /provisionedUserDefaults\.contactGroups/],
    [{ workspaceRoot: '  ' }, /provisionedUserDefaults\.workspaceRoot/],
    [{ tools: [] }, /provisionedUserDefaults\.tools/],
    [{ tools: { communicate: 'deny' } }, /provisionedUserDefaults\.tools\.communicate/],
    [{ tools: { communicate: { policy: 'deny' } } }, /provisionedUserDefaults\.tools\.communicate/],
    [{ tools: { communicate: { policy: 'auto', scope: [] } } }, /provisionedUserDefaults\.tools\.communicate/],
  ])('rejects malformed defaults %j', (provisionedUserDefaults, message) => {
    expect(() => resolveOptions({ provisionedUserDefaults: provisionedUserDefaults as never }))
      .toThrow(message);
  });

  class Policy {
    policy = 'auto';
  }

  it.each([
    ['a Map template', new Map(), /provisionedUserDefaults/],
    ['a Date template', new Date(0), /provisionedUserDefaults/],
    ['a class instance template', new (class {})(), /provisionedUserDefaults/],
    ['a Map of tools', { tools: new Map() }, /provisionedUserDefaults\.tools/],
    ['a class instance policy', { tools: { communicate: new Policy() } }, /provisionedUserDefaults\.tools\.communicate/],
    ['a Date scope', { tools: { communicate: { policy: 'auto', scope: new Date(0) } } }, /provisionedUserDefaults\.tools\.communicate\.scope/],
  ])('rejects %s', (_name, provisionedUserDefaults, message) => {
    expect(() => resolveOptions({ provisionedUserDefaults: provisionedUserDefaults as never }))
      .toThrow(message);
  });
});

describe('resolveOptions group chat options', () => {
  it('defaults group chats on with the default attribution template', () => {
    const options = resolveOptions({ stateDir: '/tmp/x' });
    expect(options.groupChats).toBe(true);
    expect(options.groupSenderPrefix).toBe('[{name}]: {message}');
  });

  it('accepts a null attribution template', () => {
    expect(resolveOptions({ stateDir: '/tmp/x', groupSenderPrefix: null }).groupSenderPrefix).toBeNull();
  });

  it('accepts a custom attribution template', () => {
    expect(resolveOptions({ stateDir: '/tmp/x', groupSenderPrefix: '{message} — {name}' }).groupSenderPrefix)
      .toBe('{message} — {name}');
  });

  it('rejects a template without a message placeholder', () => {
    expect(() => resolveOptions({ stateDir: '/tmp/x', groupSenderPrefix: '{name}' }))
      .toThrow(/\{message\}/);
  });

  it('rejects an empty attribution template', () => {
    expect(() => resolveOptions({ stateDir: '/tmp/x', groupSenderPrefix: '' }))
      .toThrow(/\{message\}/);
  });

  it('can disable group chats', () => {
    expect(resolveOptions({ stateDir: '/tmp/x', groupChats: false }).groupChats).toBe(false);
  });
});

describe('resolveOptions outbound thread learning', () => {
  it('defaults learnOutboundThread on', () => {
    expect(resolveOptions({ stateDir: '/tmp/x' }).learnOutboundThread).toBe(true);
  });

  it('can disable learnOutboundThread', () => {
    expect(resolveOptions({ stateDir: '/tmp/x', learnOutboundThread: false }).learnOutboundThread)
      .toBe(false);
  });
});

describe('resolveOptions tools', () => {
  it('enables all tools by default', () => {
    const options = resolveOptions({ stateDir: '/tmp/x' });
    expect([...options.tools].sort()).toEqual(['cards', 'list', 'reactions']);
    expect(options.maxMessageRecords).toBe(2000);
    expect(options.maxCardBytes).toBe(28000);
  });

  it('accepts a subset', () => {
    expect([...resolveOptions({ stateDir: '/tmp/x', tools: ['cards'] }).tools]).toEqual(['cards']);
  });

  it('accepts false to disable every tool', () => {
    expect(resolveOptions({ stateDir: '/tmp/x', tools: false }).tools.size).toBe(0);
  });

  it('rejects an unknown tool name', () => {
    expect(() => resolveOptions({ stateDir: '/tmp/x', tools: ['nope' as never] })).toThrow(
      /unknown Teams tool/,
    );
  });

  it('rejects non-positive message and card limits', () => {
    expect(() => resolveOptions({ stateDir: '/tmp/x', maxMessageRecords: 0 })).toThrow(
      /maxMessageRecords/,
    );
    expect(() => resolveOptions({ stateDir: '/tmp/x', maxCardBytes: 0 })).toThrow(/maxCardBytes/);
  });
});

describe('resolveOptions compaction', () => {
  it('defaults to unset', () => {
    expect(resolveOptions({ stateDir: '/tmp/x' }).compaction).toBeUndefined();
  });

  it('accepts an agent and instruction', () => {
    expect(resolveOptions({
      stateDir: '/tmp/x',
      compaction: { agentId: 'summarizer', instruction: 'Be brief.' },
    }).compaction).toEqual({ agentId: 'summarizer', instruction: 'Be brief.' });
  });

  it('accepts an agent without an instruction', () => {
    expect(resolveOptions({
      stateDir: '/tmp/x',
      compaction: { agentId: 'summarizer' },
    }).compaction).toEqual({ agentId: 'summarizer' });
  });

  it.each([
    [{ agentId: '' }, /agentId/],
    [{ agentId: '   ' }, /agentId/],
    [{ agentId: 'summarizer', instruction: 42 }, /instruction/],
  ])('rejects invalid compaction %j', (compaction, message) => {
    expect(() => resolveOptions({ stateDir: '/tmp/x', compaction: compaction as never }))
      .toThrow(message);
  });

  it('rejects a non-object compaction value', () => {
    expect(() => resolveOptions({ stateDir: '/tmp/x', compaction: 'summarizer' as never }))
      .toThrow(/compaction/);
  });
});

describe('resolveOptions stream resilience', () => {
  it('defaults pacing, close timeout and retry window', () => {
    const options = resolveOptions({ stateDir: '/tmp/x' });
    expect(options.segmentPacingMs).toBe(1000);
    expect(options.streamCloseTimeoutMs).toBe(10000);
    expect(options.streamRetryWindowMs).toBe(60000);
  });

  it('accepts zero pacing to disable it', () => {
    expect(resolveOptions({ stateDir: '/tmp/x', segmentPacingMs: 0 }).segmentPacingMs).toBe(0);
  });

  it('accepts overrides', () => {
    const options = resolveOptions({
      stateDir: '/tmp/x',
      segmentPacingMs: 250,
      streamCloseTimeoutMs: 5000,
      streamRetryWindowMs: 30000,
    });
    expect(options.segmentPacingMs).toBe(250);
    expect(options.streamCloseTimeoutMs).toBe(5000);
    expect(options.streamRetryWindowMs).toBe(30000);
  });

  it('rejects negative or non-integer values', () => {
    expect(() => resolveOptions({ stateDir: '/tmp/x', segmentPacingMs: -1 }))
      .toThrow(/segmentPacingMs/);
    expect(() => resolveOptions({ stateDir: '/tmp/x', segmentPacingMs: 1.5 }))
      .toThrow(/segmentPacingMs/);
    expect(() => resolveOptions({ stateDir: '/tmp/x', streamCloseTimeoutMs: 0 }))
      .toThrow(/streamCloseTimeoutMs/);
    expect(() => resolveOptions({ stateDir: '/tmp/x', streamRetryWindowMs: -5 }))
      .toThrow(/streamRetryWindowMs/);
  });
});

describe('resolveOptions channels', () => {
  it('enables channels by default with the default reply hint', () => {
    const options = resolveOptions({ stateDir: '/tmp/x' });
    expect(options.channels).toBe(true);
    expect(options.channelReplyHint).toBe('Reply with @{bot} to continue this thread.');
  });

  it('accepts a custom reply hint', () => {
    expect(resolveOptions({ stateDir: '/tmp/x', channelReplyHint: 'Ping @{bot} to continue.' }).channelReplyHint)
      .toBe('Ping @{bot} to continue.');
  });

  it('accepts null to disable the reply hint', () => {
    expect(resolveOptions({ stateDir: '/tmp/x', channelReplyHint: null }).channelReplyHint).toBeNull();
  });

  it('can disable channels', () => {
    expect(resolveOptions({ stateDir: '/tmp/x', channels: false }).channels).toBe(false);
  });

  it('rejects a blank or non-string reply hint', () => {
    expect(() => resolveOptions({ stateDir: '/tmp/x', channelReplyHint: '   ' }))
      .toThrow(/channelReplyHint/);
    expect(() => resolveOptions({ stateDir: '/tmp/x', channelReplyHint: 42 as never }))
      .toThrow(/channelReplyHint/);
  });

  it('rejects a non-boolean channels value', () => {
    expect(() => resolveOptions({ stateDir: '/tmp/x', channels: 'yes' as never }))
      .toThrow(/channels/);
  });
});
