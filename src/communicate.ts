// src/communicate.ts
import type { ConnectorContext, StreamChunk, ToolResult } from '@legion-collective/core';
import { MessageActivityInput } from '@microsoft/teams.api';
import { describeError } from './errors.js';
import {
  addMentionEntities,
  prepareText,
  type MentionContext,
  type PreparedText,
} from './mentions.js';
import type { ResolvedOptions } from './options.js';
import { approvalCard, toolCard, type ApprovalRequest } from './render.js';

const MAX_TOOL_CARD_ARGS = 500;
const MAX_BACKOFF_MS = 5000;

export interface TeamsStreamer {
  emit(activity: MessageActivityInput | string): void;
  update(text: string): void;
  clearText?(): void;
  close(): Promise<{ id?: string } | undefined>;
}

/** Identity used when a Teams delivery fails; none of these are secrets. */
export interface CommunicateLogContext {
  botAppId?: string;
  teamsConversationId?: string;
  inboundActivityId?: string;
  /** Bot credentials, used only to redact error messages. */
  clientSecret?: string;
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
  /** Teams identity for failure logs. */
  logContext?: CommunicateLogContext;
  /** Appended only to the final text of a normal turn. */
  finalTextSuffix?: string;
  /** Optional outbound mention context; omitted keeps literal behavior. */
  mentions?: MentionContext;
}

const hasText = (text: string | undefined): text is string =>
  typeof text === 'string' && text.trim().length > 0;

/** A stream close that produced no activity is a failure, not an empty message. */
class StreamCloseFailure extends Error {
  readonly retryable = false;

  constructor(message: string) {
    super(message);
    this.name = 'StreamCloseFailure';
  }
}

/** The SDK's close can wait 30s when it never received a message id. */
class StreamCloseTimeout extends StreamCloseFailure {
  constructor(ms: number) {
    super(`stream close exceeded ${ms} ms`);
    this.name = 'StreamCloseTimeout';
  }
}

const sleep = (ms: number): Promise<void> =>
  new Promise((resolve) => setTimeout(resolve, ms));

function errorResponse(error: unknown): { status?: number; headers?: unknown } | undefined {
  if (typeof error !== 'object' || error === null) return undefined;
  const response = (error as { response?: unknown }).response;
  if (typeof response !== 'object' || response === null) return undefined;
  return response as { status?: number; headers?: unknown };
}

function headerValue(headers: unknown, name: string): string | undefined {
  if (typeof headers !== 'object' || headers === null) return undefined;
  const get = (headers as { get?: unknown }).get;
  if (typeof get === 'function') {
    const value = (get as (key: string) => unknown).call(headers, name);
    if (value !== undefined && value !== null) return String(value);
  }
  const record = headers as Record<string, unknown>;
  const direct = record[name];
  if (direct !== undefined && direct !== null) return String(direct);
  // Plain objects may carry differently-cased header names.
  const lower = name.toLowerCase();
  for (const [key, value] of Object.entries(record)) {
    if (key.toLowerCase() === lower && value !== undefined && value !== null) return String(value);
  }
  return undefined;
}

/** Teams returns Retry-After in seconds (or a date) and x-ms-retry-after-ms. */
function retryAfterMs(error: unknown): number | undefined {
  const headers = errorResponse(error)?.headers;
  const explicitMs = headerValue(headers, 'x-ms-retry-after-ms');
  if (explicitMs !== undefined) {
    const ms = Number(explicitMs);
    if (Number.isFinite(ms)) return Math.max(0, ms);
  }
  const retryAfter = headerValue(headers, 'retry-after');
  if (retryAfter === undefined) return undefined;
  const seconds = Number(retryAfter);
  if (Number.isFinite(seconds)) return Math.max(0, seconds * 1000);
  const date = Date.parse(retryAfter);
  if (Number.isFinite(date)) return Math.max(0, date - Date.now());
  return undefined;
}

function isRetryable(error: unknown): boolean {
  if ((error as { retryable?: boolean } | null)?.retryable === false) return false;
  const response = errorResponse(error);
  if (response === undefined) {
    // Axios transport errors carry a code; plain programming errors do not.
    return (error as { isAxiosError?: unknown } | null)?.isAxiosError === true ||
      typeof (error as { code?: unknown } | null)?.code === 'string';
  }
  const status = response.status;
  return status === undefined || status === 412 || status === 429 ||
    status === 502 || status === 503 || status === 504;
}

const backoffMs = (attempt: number): number =>
  Math.min(500 * 2 ** attempt, MAX_BACKOFF_MS);

export async function runCommunicate(deps: CommunicateDeps): Promise<{
  result: ToolResult;
  conversationId: string | undefined;
  storedMessageId?: string;
  outboundActivityId?: string;
}> {
  let outboundActivityId: string | undefined;
  let current = '';
  const segments: string[] = [];
  let final: ToolResult | undefined;

  const suffix = deps.finalTextSuffix?.trim();
  let hintDelivered = false;

  const { gen, conversationId } = await deps.ctx.streamTool(deps.userId, 'communicate', {
    to: deps.botOwnerId,
    message: deps.text,
    detail: deps.options.maxDetail,
    conversationId: deps.conversationId,
  });

  let sawError = false;
  let errorText = '';
  let errorSent = false;
  let failures = 0;
  let lastSendAt = 0;
  let streaming = Boolean(deps.stream);
  let lastDelivered: string | undefined;
  const tools = new Map<number, { name: string; args: string; displayedArgs?: string; activityId?: string }>();
  // Raw prefix of `current` already sent to the Teams stream in this segment.
  // Once a possible mention token (`@` or `\`) starts, the rest of the raw
  // segment is held back until flushSegment can resolve and replay it as
  // prepared markup. Teams rejects streamed chunks that are not monotonic
  // extensions of what was already streamed, so a raw mention token must never
  // reach Teams before it is resolved.
  let streamRawEmitted = 0;
  let streamHeld = false;

  const resetStreamEmission = (): void => {
    streamRawEmitted = 0;
    streamHeld = false;
  };

  const clearStreamText = (): void => {
    try {
      deps.stream?.clearText?.();
    } catch {
      // Clearing is best effort; a custom streamer must not abort the turn.
    }
  };

  const logFailure = (stage: string, error: unknown): void => {
    failures += 1;
    const context = deps.logContext;
    console.error(
      `[teams] ${stage} failed` +
      ` bot=${context?.botAppId ?? '-'}` +
      ` conversation=${context?.teamsConversationId ?? '-'}` +
      ` legionConversation=${deps.conversationId ?? '-'}` +
      ` inbound=${context?.inboundActivityId ?? '-'}` +
      ` error=${describeError(error, context?.clientSecret ? [context.clientSecret] : [])}`,
    );
  };

  /** Space our own sends so segmentation does not burst a conversation. */
  const pace = async (): Promise<void> => {
    const interval = deps.options.segmentPacingMs;
    if (interval <= 0) return;
    const wait = lastSendAt + interval - Date.now();
    if (wait > 0) await sleep(wait);
    lastSendAt = Date.now();
  };

  const sendWithRetry = async (activity: MessageActivityInput): Promise<unknown> => {
    const deadline = Date.now() + deps.options.streamRetryWindowMs;
    for (let attempt = 0; ; attempt += 1) {
      await pace();
      try {
        return await deps.send(activity);
      } catch (error) {
        if (!isRetryable(error) || Date.now() >= deadline) throw error;
        const delay = retryAfterMs(error) ?? backoffMs(attempt);
        await sleep(Math.max(0, Math.min(delay, deadline - Date.now())));
      }
    }
  };

  const prepareAgentText = (text: string): PreparedText =>
    deps.mentions
      ? prepareText(text, deps.mentions.collective, deps.mentions.conversationType)
      : { text, mentions: [] };

  const addSuffix = (prepared: PreparedText, suffixText: string): PreparedText => ({
    text: `${prepared.text}\n\n${suffixText}`,
    mentions: prepared.mentions,
  });

  const withSuffix = (prepared: PreparedText): PreparedText => {
    // Error turns never carry the channel hint.
    if (!suffix || final?.status === 'error') return prepared;
    hintDelivered = true;
    return addSuffix(prepared, suffix);
  };

  const sendPrepared = async (prepared: PreparedText): Promise<{ ok: boolean; id?: string }> => {
    const activity = new MessageActivityInput(prepared.text);
    if (deps.options.aiLabel) activity.addAiGenerated();
    addMentionEntities(activity, prepared.mentions);
    try {
      const sent = await sendWithRetry(activity);
      return { ok: true, id: (sent as { id?: string } | undefined)?.id };
    } catch (error) {
      logFailure('text send', error);
      return { ok: false };
    }
  };

  /** Send system text without mention resolution. */
  const reply = (text: string): Promise<{ ok: boolean; id?: string }> =>
    sendPrepared({ text, mentions: [] });

  /** Send agent-authored text, applying mention resolution and the channel hint. */
  const replyAgent = (text: string): Promise<{ ok: boolean; id?: string }> =>
    sendPrepared(withSuffix(prepareAgentText(text)));

  const closeOnce = async (): Promise<{ id?: string } | undefined> => {
    const stream = deps.stream!;
    const timeoutMs = deps.options.streamCloseTimeoutMs;
    await pace();
    let timer: ReturnType<typeof setTimeout> | undefined;
    const timeout = new Promise<never>((_, reject) => {
      timer = setTimeout(() => reject(new StreamCloseTimeout(timeoutMs)), timeoutMs);
    });
    const closing = Promise.resolve().then(() => stream.close());
    // The close may settle after we gave up; keep its rejection handled.
    closing.catch(() => undefined);
    try {
      return await Promise.race([closing, timeout]);
    } finally {
      if (timer !== undefined) clearTimeout(timer);
    }
  };

  const closeWithRetry = async (): Promise<{ id?: string } | undefined> => {
    const deadline = Date.now() + deps.options.streamRetryWindowMs;
    for (let attempt = 0; ; attempt += 1) {
      try {
        const sent = await closeOnce();
        if (sent) return sent;
        throw new StreamCloseFailure('stream close returned no activity');
      } catch (error) {
        if (error instanceof StreamCloseTimeout) {
          // Discard buffered text so a late SDK finalize cannot duplicate it.
          clearStreamText();
        }
        if (!isRetryable(error) || Date.now() >= deadline) throw error;
        const delay = retryAfterMs(error) ?? backoffMs(attempt);
        await sleep(Math.max(0, Math.min(delay, deadline - Date.now())));
      }
    }
  };

  /** Emit raw text up to the first possible mention/escape token; hold the rest. */
  const emitStreamPrefix = (): void => {
    if (!streaming || deps.options.maxDetail === 'minimal' || !deps.stream || streamHeld) return;
    const tail = current.slice(streamRawEmitted);
    const tokenIndex = tail.search(/[@\\]/);
    if (tokenIndex === -1) {
      if (tail) deps.stream.emit(tail);
      streamRawEmitted = current.length;
      return;
    }
    const prefix = tail.slice(0, tokenIndex);
    if (prefix) deps.stream.emit(prefix);
    streamRawEmitted += tokenIndex;
    streamHeld = true;
  };

  const flushSegment = async (rawText?: string, appendedSuffix?: string): Promise<void> => {
    // Without a streamer, keep the full text for the final fallback send.
    if (!deps.stream) return;
    const text = current;
    current = '';
    if (!hasText(text)) {
      if (text && streaming) clearStreamText();
      resetStreamEmission();
      return;
    }
    segments.push(text);
    // The delivered message may include the hint, but equality checks compare
    // against the raw text so a matching final response is not re-sent.
    const delivered = rawText ?? text;
    // Minimal detail still segments so the final response can be selected,
    // but it never streams or closes a message.
    if (deps.options.maxDetail === 'minimal') {
      resetStreamEmission();
      return;
    }
    const preparedForAgent = prepareAgentText(text);
    const prepared = appendedSuffix ? addSuffix(preparedForAgent, appendedSuffix) : preparedForAgent;
    // After a failed close the SDK stream may still be settling; use plain
    // sends for the rest of the turn so a stale close cannot take new text.
    if (!streaming) {
      resetStreamEmission();
      const sent = await sendPrepared(prepared);
      if (sent.ok) {
        lastDelivered = delivered;
        outboundActivityId = sent.id ?? outboundActivityId;
      }
      return;
    }
    try {
      // The emitted raw prefix contains no @ or \, so it is unchanged by
      // mention preparation; emit only the prepared remainder. This keeps
      // every streamed chunk a monotonic extension of the previous one.
      const remaining = prepared.text.slice(streamRawEmitted);
      if (remaining) deps.stream?.emit(remaining);
      if (prepared.mentions.length > 0) {
        // An empty message carries entities without adding duplicate text.
        const entityActivity = new MessageActivityInput();
        addMentionEntities(entityActivity, prepared.mentions);
        deps.stream?.emit(entityActivity);
      }
      const sent = await closeWithRetry();
      lastDelivered = delivered;
      outboundActivityId = sent?.id ?? outboundActivityId;
    } catch (error) {
      streaming = false;
      logFailure('stream close', error);
      // The SDK keeps the failed cycle's text; discard it so the next segment
      // does not re-emit this segment's text.
      clearStreamText();
      const sent = await sendPrepared(prepared);
      if (sent.ok) {
        lastDelivered = delivered;
        outboundActivityId = sent.id ?? outboundActivityId;
      }
    } finally {
      resetStreamEmission();
    }
  };

  async function sendCard(card: MessageActivityInput): Promise<{ id?: string } | undefined> {
    try {
      return await sendWithRetry(card) as { id?: string } | undefined;
    } catch (error) {
      logFailure(card.id ? 'card update' : 'card send', error);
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
        if (streaming && deps.options.maxDetail !== 'minimal') deps.stream?.update('Thinking…');
        break;
      case 'text_delta':
        current += chunk.delta;
        emitStreamPrefix();
        break;
      case 'message_snapshot':
        current = chunk.content;
        if (streaming && deps.options.maxDetail !== 'minimal' && deps.stream) {
          clearStreamText();
          resetStreamEmission();
          if (current) emitStreamPrefix();
        }
        break;
      case 'tool_call_start':
        await flushSegment();
        if (deps.options.maxDetail === 'minimal') break;
        if (deps.options.toolDisplay === 'status') {
          if (streaming) deps.stream?.update(`Calling ${chunk.name}…`);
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
      case 'stream:done': {
        final = chunk.result;
        deps.stopTyping?.();
        const doneData = chunk.result.data as { response?: unknown } | undefined;
        const doneResponse = typeof doneData?.response === 'string' ? doneData.response : undefined;
        // The pending segment is not delivered yet, so compare the final
        // response against it (not against the previously flushed segment).
        const pendingText = hasText(current) ? current : lastDelivered;
        const willSendFinalResponse =
          deps.options.maxDetail !== 'minimal' &&
          Boolean(deps.stream) &&
          hasText(doneResponse) &&
          doneResponse !== pendingText;
        const appendToSegment =
          Boolean(suffix) &&
          !sawError &&
          final.status !== 'error' &&
          deps.options.maxDetail !== 'minimal' &&
          Boolean(deps.stream) &&
          !willSendFinalResponse &&
          hasText(current);
        const rawCurrent = current;
        let appendedSuffix: string | undefined;
        if (appendToSegment) {
          appendedSuffix = suffix;
          hintDelivered = true;
        }
        await flushSegment(appendToSegment ? rawCurrent : undefined, appendedSuffix);
        await refreshToolCards();
        if (streaming && deps.options.maxDetail !== 'minimal' && final.status === 'pending_approval') {
          deps.stream?.update('Awaiting approval…');
        }
        break;
      }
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
    if (hasText(text)) {
      const sent = await replyAgent(text);
      if (sent.ok) {
        lastDelivered = text;
        outboundActivityId = sent.id ?? outboundActivityId;
      }
    }
  } else if (!deps.stream) {
    const text = hasText(current) ? current : finalResponse;
    if (hasText(text)) {
      const sent = await replyAgent(text);
      if (sent.ok) {
        lastDelivered = text;
        outboundActivityId = sent.id ?? outboundActivityId;
      }
    }
  } else if (hasText(finalResponse) && finalResponse !== lastDelivered) {
    const sent = await replyAgent(finalResponse);
    if (sent.ok) {
      lastDelivered = finalResponse;
      outboundActivityId = sent.id ?? outboundActivityId;
    }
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

  if (
    suffix &&
    !hintDelivered &&
    !sawError &&
    final?.status !== 'error' &&
    final?.status !== 'pending_approval' &&
    final?.status !== 'rejected' &&
    lastDelivered
  ) {
    // The final response echoed text that was already delivered (for example,
    // a segment flushed at an iteration boundary). Update that activity in
    // place so the hint is part of the one answer instead of a separate
    // message containing only the hint.
    if (outboundActivityId) {
      const prepared = addSuffix(prepareAgentText(lastDelivered), suffix);
      const activity = new MessageActivityInput(prepared.text);
      activity.id = outboundActivityId;
      if (deps.options.aiLabel) activity.addAiGenerated();
      addMentionEntities(activity, prepared.mentions);
      try {
        await sendWithRetry(activity);
        hintDelivered = true;
      } catch (error) {
        logFailure('text update', error);
      }
    }
  }

  if (failures > 0) {
    console.error(`[teams] delivery failures=${failures} legionMessageId=${storedMessageId ?? '-'}`);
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
