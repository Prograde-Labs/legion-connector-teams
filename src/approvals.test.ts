import { describe, expect, it, vi } from 'vitest';
import { handleApprovalAction, sendApprovalCards, sendResumed } from './approvals.js';
import type { CollectiveLike } from './directory.js';
import type { ConnectorContext } from '@legion-collective/core';

describe('approvals', () => {
  it('sends one card per approval request', async () => {
    const send = vi.fn(async () => undefined);
    await sendApprovalCards(
      [
        { approvalId: 'ap-1', requesterId: 'assistant', tool: 'communicate', args: {} },
        { approvalId: 'ap-2', requesterId: 'researcher', tool: 'communicate', args: {} },
      ],
      send,
    );
    expect(send).toHaveBeenCalledTimes(2);
  });

  it('sends resumed replies and successor approval cards', async () => {
    const send = vi.fn(async (_activity: unknown) => undefined);
    await sendResumed(
      [
        { conversationId: 'c1', response: 'written and verified' },
        {
          conversationId: 'c1',
          approvalRequests: [
            { approvalId: 'ap-2', requesterId: 'assistant', tool: 'file_write', args: {} },
          ],
        },
      ],
      send,
      false,
    );
    expect(send).toHaveBeenCalledTimes(2);
    expect(JSON.stringify(send.mock.calls[0][0])).toContain('written and verified');
  });

  it('calls approval_response as the clicking user', async () => {
    const callTool = vi.fn(async () => ({ result: { status: 'success' }, conversationId: 'c' }));
    const ctx = { callTool } as unknown as ConnectorContext;
    const result = await handleApprovalAction({
      ctx, userId: 'alice', decision: 'approve', approvalId: 'ap-1',
    });
    expect(callTool).toHaveBeenCalledWith('alice', 'approval_response', {
      decisions: [{ approvalId: 'ap-1', decision: 'approve' }],
    });
    expect(result.status).toBe('success');
  });

  it('resumes with mention expansion for eligible conversations', async () => {
    const collective = {
      list: () => [{
        id: 'bob', name: 'Bob', status: 'active',
        identities: [{ connector: 'teams', externalId: 'aad-bob' }],
      }],
      get: () => undefined,
      findByIdentity: () => undefined,
    } as unknown as CollectiveLike;
    const send = vi.fn(async (_activity: unknown) => undefined);
    await sendResumed(
      [{ conversationId: 'c1', response: 'Hi @bob' }],
      send,
      false,
      { collective, conversationType: 'groupChat' },
    );
    expect(send.mock.calls[0][0]).toMatchObject({
      text: 'Hi <at>Bob</at>',
      entities: [{
        type: 'mention',
        text: '<at>Bob</at>',
        mentioned: { id: 'aad-bob', name: 'Bob', role: 'user' },
      }],
    });
  });

  it('keeps resumed mention tokens literal in personal chats', async () => {
    const collective = {
      list: () => [{
        id: 'bob', name: 'Bob', status: 'active',
        identities: [{ connector: 'teams', externalId: 'aad-bob' }],
      }],
      get: () => undefined,
      findByIdentity: () => undefined,
    } as unknown as CollectiveLike;
    const send = vi.fn(async (_activity: unknown) => undefined);
    await sendResumed(
      [{ conversationId: 'c1', response: 'Hi @bob' }],
      send,
      false,
      { collective, conversationType: 'personal' },
    );
    expect(send.mock.calls[0][0]).toMatchObject({ text: 'Hi @bob' });
    expect((send.mock.calls[0][0] as { entities?: unknown }).entities).toBeUndefined();
  });
});
