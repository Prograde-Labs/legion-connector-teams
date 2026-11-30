// src/communicate.ts
import type { ConnectorContext, StreamChunk, ToolResult } from '@legion-collective/core';
import { MessageActivityInput } from '@microsoft/teams.api';
import type { ResolvedOptions } from './options.js';
import { approvalCard, sendText, toolCard, type ApprovalRequest } from './render.js';

const MAX_TOOL_CARD_ARGS = 500;

export interface TeamsStreamer {
  emit(activity: MessageActivityInput | string): void;
  update(text: string): void;
  clearText?(): void;
  close(): Promise<{ id?: string } | undefined>;
}

export interface CommunicateDeps {
  ctx: ConnectorContext;
  userId: string;
  botOwnerId: string;
  text: string;
  conversationId?: string;
  options: ResolvedOptions;
  stream?: TeamsStreamer;
  send: (activity: MessageActivityInput) => Promise<unknown>;
  /** Stop the caller's periodic typing indicator before the final message. */
  stopTyping?: () => void;
}

const hasText = (text: string | undefined): text is string =>
  typeof text === 'string' && text.trim().length > 0;

export async function runCommunicate(deps: CommunicateDeps): Promise<{
  result: ToolResult;
  conversationId: string | undefined;
  storedMessageId?: string;
  outboundActivityId?: string;
}> {
  let outboundActivityId: string | undefined;
  let current = '';
  const segments: string[] = [];

  const { gen, conversationId } = await deps.ctx.streamTool(deps.userId, 'communicate', {
    to: deps.botOwnerId,
    message: deps.text,
    detail: deps.options.maxDetail,
    conversationId: deps.conversationId,
  });

  let final: ToolResult | undefined;
  let sawError = false;
  let errorText = '';
  let errorSent = false;
  const reply = (text: string) => sendText(deps.send, deps.options.aiLabel, text);
  const tools = new Map<number, { name: string; args: string; displayedArgs?: string; activityId?: string }>();

  const flushSegment = async (): Promise<void> => {
    // Without a streamer, keep the full text for the final fallback send.
    if (!deps.stream) return;
    const text = current;
    current = '';
    if (!hasText(text)) {
      if (text) deps.stream.clearText?.();
      return;
    }
    segments.push(text);
    // Minimal detail still segments so the final response can be selected,
    // but it never streams or closes a message.
    if (deps.options.maxDetail === 'minimal') return;
    try {
      const sent = await deps.stream.close();
      outboundActivityId = sent?.id ?? outboundActivityId;
    } catch {
      // SDK errors may include credentials or the stream payload. Do not log them.
      console.error('Teams stream close failed');
      // The SDK keeps the failed cycle's text; discard it so the next segment
      // does not re-emit this segment's text.
      deps.stream.clearText?.();
      await reply(text);
    }
  };

  async function sendCard(card: MessageActivityInput): Promise<{ id?: string } | undefined> {
    try {
      return await deps.send(card) as { id?: string } | undefined;
    } catch {
      // SDK errors may include credentials or the card payload. Do not log them.
      console.error(card.id ? 'Teams card update failed' : 'Teams card send failed');
      return undefined;
    }
  }

  async function refreshToolCards(): Promise<void> {
    for (const tool of tools.values()) {
      if (tool.displayedArgs === tool.args) continue;
      const card = new MessageActivityInput().addCard('adaptive', toolCard(tool.name, tool.args));
      // Sending with a known ID updates the existing Teams activity.
      if (tool.activityId) card.id = tool.activityId;
      const sent = await sendCard(card);
      tool.activityId = sent?.id ?? tool.activityId;
      tool.displayedArgs = tool.args;
    }
  }

  for await (const chunk of gen as AsyncGenerator<StreamChunk>) {
    switch (chunk.type) {
      case 'iteration_start':
        await flushSegment();
        await refreshToolCards();
        tools.clear();
        if (deps.options.maxDetail !== 'minimal') deps.stream?.update('Thinking…');
        break;
      case 'text_delta':
        current += chunk.delta;
        if (deps.options.maxDetail !== 'minimal') deps.stream?.emit(chunk.delta);
        break;
      case 'message_snapshot':
        current = chunk.content;
        if (deps.options.maxDetail !== 'minimal' && deps.stream) {
          deps.stream.clearText?.();
          if (current) deps.stream.emit(current);
        }
        break;
      case 'tool_call_start':
        await flushSegment();
        if (deps.options.maxDetail === 'minimal') break;
        if (deps.options.toolDisplay === 'status') {
          deps.stream?.update(`Calling ${chunk.name}…`);
        } else if (deps.options.toolDisplay === 'cards') {
          await refreshToolCards();
          const sent = await sendCard(
            new MessageActivityInput().addCard('adaptive', toolCard(chunk.name, '(args pending)')),
          );
          tools.set(chunk.index, { name: chunk.name, args: '', displayedArgs: '', activityId: sent?.id });
        }
        break;
      case 'tool_call_args_delta': {
        const tool = tools.get(chunk.index);
        if (tool) tool.args += chunk.delta.slice(0, MAX_TOOL_CARD_ARGS - tool.args.length);
        break;
      }
      case 'call_timeout':
        deps.stopTyping?.();
        await flushSegment();
        await reply(`Timed out after ${chunk.timeoutMs} ms.`);
        break;
      case 'stream:done':
        final = chunk.result;
        deps.stopTyping?.();
        await flushSegment();
        await refreshToolCards();
        if (deps.options.maxDetail !== 'minimal' && final.status === 'pending_approval') {
          deps.stream?.update('Awaiting approval…');
        }
        break;
      case 'stream:error':
        sawError = true;
        errorText = chunk.error || 'unknown error';
        if (!errorSent) {
          errorSent = true;
          deps.stopTyping?.();
          await flushSegment();
          await reply(`Error: ${errorText}`);
        }
        break;
      default:
        break;
    }
  }
  await refreshToolCards();

  if (sawError) {
    final ??= { status: 'error', error: errorText };
  }

  deps.stopTyping?.();
  await flushSegment();

  const data = final?.data as {
    conversationId?: unknown;
    response?: unknown;
    approvalRequests?: ApprovalRequest[];
    storedMessageId?: unknown;
  } | undefined;
  const storedMessageId =
    typeof data?.storedMessageId === 'string' ? data.storedMessageId : undefined;
  const finalResponse = typeof data?.response === 'string' ? data.response : undefined;

  if (deps.options.maxDetail === 'minimal') {
    const text = hasText(finalResponse) ? finalResponse : segments[segments.length - 1] ?? current;
    if (hasText(text)) await reply(text);
  } else if (!deps.stream) {
    const text = hasText(current) ? current : finalResponse;
    if (hasText(text)) await reply(text);
  } else if (hasText(finalResponse) && finalResponse !== segments[segments.length - 1]) {
    await reply(finalResponse);
  }

  if (final?.status === 'pending_approval') {
    for (const approval of data?.approvalRequests ?? []) {
      await sendCard(new MessageActivityInput().addCard('adaptive', approvalCard(approval)));
    }
  } else if (final?.status === 'error' && !errorSent) {
    await reply(`Error: ${final.error ?? 'unknown error'}`);
  } else if (final?.status === 'rejected') {
    await reply(final.message ?? 'Rejected.');
  }

  return {
    result: final ?? { status: 'success' },
    conversationId: typeof data?.conversationId === 'string'
      ? data.conversationId
      : final?.status === 'error' ? undefined : conversationId,
    ...(storedMessageId === undefined ? {} : { storedMessageId }),
    ...(outboundActivityId === undefined ? {} : { outboundActivityId }),
  };
}
