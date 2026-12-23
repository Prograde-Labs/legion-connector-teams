import type { ConnectorContext, ToolResult } from '@legion-collective/core';
import { MessageActivityInput } from '@microsoft/teams.api';
import { approvalCard, type ApprovalRequest } from './render.js';
import {
  addMentionEntities,
  prepareText,
  type MentionContext,
} from './mentions.js';

export function isAwaitingApproval(result: ToolResult): boolean {
  return result.status === 'pending_approval' ||
    (result.status === 'error' && /requires_approval|\bapproval\b/i.test(result.error ?? ''));
}

export async function sendApprovalCards(
  approvals: ApprovalRequest[],
  send: (activity: MessageActivityInput) => Promise<unknown>,
): Promise<void> {
  for (const approval of approvals) {
    await send(new MessageActivityInput().addCard('adaptive', approvalCard(approval)));
  }
}

export interface ResumedItem {
  conversationId?: string;
  response?: string;
  approvalRequests?: ApprovalRequest[];
}

/**
 * Send replies produced by resuming an approved turn, plus any successor
 * approval cards the resumed agent raised.
 */
export async function sendResumed(
  resumed: ResumedItem[],
  send: (activity: MessageActivityInput) => Promise<unknown>,
  aiLabel: boolean,
  mentions?: MentionContext,
): Promise<void> {
  for (const item of resumed) {
    if (item.response) {
      const prepared = mentions
        ? prepareText(item.response, mentions.collective, mentions.conversationType)
        : { text: item.response, mentions: [] };
      const activity = new MessageActivityInput(prepared.text);
      if (aiLabel) activity.addAiGenerated();
      addMentionEntities(activity, prepared.mentions);
      await send(activity);
    }
    if (item.approvalRequests?.length) await sendApprovalCards(item.approvalRequests, send);
  }
}

export async function handleApprovalAction(args: {
  ctx: ConnectorContext;
  userId: string;
  decision: 'approve' | 'reject';
  approvalId: string;
  message?: string;
}): Promise<ToolResult> {
  const { result } = await args.ctx.callTool(args.userId, 'approval_response', {
    decisions: [
      {
        approvalId: args.approvalId,
        decision: args.decision,
        ...(args.message === undefined ? {} : { message: args.message }),
      },
    ],
  });
  return result;
}
