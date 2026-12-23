// src/outbound.ts
import type { DeliveryOutcome } from '@legion-collective/core';
import type { CollectiveLike } from './directory.js';
import { MessageActivityInput } from '@microsoft/teams.api';
import type { ResolvedOptions } from './options.js';
import type { ApprovalRequest } from './render.js';
import { addMentionEntities, prepareChunks } from './mentions.js';
import { describeError } from './errors.js';
import { sendApprovalCards } from './approvals.js';
import { recordMessage } from './tool-state.js';
import type { ConversationRecord, StateStore, TeamsState } from './state.js';

export interface OutboundApp {
  send(conversationId: string, activity: MessageActivityInput): Promise<{ id?: string }>;
  api: {
    conversations: {
      create(params: Record<string, unknown>): Promise<{ id: string }>;
    };
  };
}

export interface OutboundDeps {
  collective: CollectiveLike;
  state: TeamsState;
  stateStore: StateStore;
  apps: { getByAppId(appId: string): OutboundApp | undefined; ownerOf(appId: string): string | undefined };
  options: ResolvedOptions;
}

export async function deliverMessage(
  deps: OutboundDeps,
  message: {
    id?: string;
    senderId: string;
    recipientId: string;
    conversationId: string;
    replyTo?: string;
    content: string;
    approvalRequests?: ApprovalRequest[];
  },
): Promise<DeliveryOutcome> {
  const sender = deps.collective.get(message.senderId);
  const botOwner = sender?.identities?.some((i) => i.connector === 'teams-bot')
    ? sender
    : message.replyTo
      ? deps.collective.get(message.replyTo)
      : undefined;
  const botIdentity = botOwner?.identities?.find((i) => i.connector === 'teams-bot');
  if (!botIdentity || !botOwner || deps.apps.ownerOf(botIdentity.externalId) !== botOwner.id) {
    return {
      status: 'not-reachable',
      reason: `sender '${message.senderId}' has no live Teams bot`,
    };
  }

  const app = deps.apps.getByAppId(botIdentity.externalId);
  if (!app) {
    return {
      status: 'not-reachable',
      reason: `Teams app '${botIdentity.externalId}' is not running`,
    };
  }

  const appId = botIdentity.externalId;
  const recipient = deps.collective.get(message.recipientId);
  let record: ConversationRecord | undefined;
  let recordKey: string | undefined;

  const mappedKey = deps.state.legionConversationTargets[message.conversationId];
  if (
    mappedKey &&
    (mappedKey === `${appId}:${message.recipientId}` ||
      mappedKey.startsWith(`${appId}:${message.recipientId}:`))
  ) {
    record = deps.state.conversations[mappedKey];
    // A channel record created before channels were disabled must not send.
    if (record && record.conversationType === 'channel' && !deps.options.channels) {
      record = undefined;
    } else if (record) {
      recordKey = mappedKey;
    }
  }

  if (!record) {
    const channelIdentity = deps.options.channels
      ? recipient?.identities?.find((i) => i.connector === 'teams-channel')
      : undefined;
    const groupIdentity = recipient?.identities?.find((i) => i.connector === 'teams-group');
    if (channelIdentity) {
      const key = `${appId}:${message.recipientId}:${channelIdentity.externalId}`;
      record = deps.state.conversations[key] ?? {
        conversationId: channelIdentity.externalId,
        conversationType: 'channel',
        externalId: channelIdentity.externalId,
        channelId: channelIdentity.externalId,
        updatedAt: new Date().toISOString(),
      };
      deps.state.conversations[key] = record;
      recordKey = key;
    } else if (groupIdentity) {
      const key = `${appId}:${message.recipientId}:${groupIdentity.externalId}`;
      record = deps.state.conversations[key] ?? {
        conversationId: groupIdentity.externalId,
        conversationType: 'groupChat',
        externalId: groupIdentity.externalId,
        updatedAt: new Date().toISOString(),
      };
      deps.state.conversations[key] = record;
      recordKey = key;
    } else {
      const key = `${appId}:${message.recipientId}`;
      record = deps.state.conversations[key];
      recordKey = key;

      if (!record) {
        const userIdentity = recipient?.identities?.find((i) => i.connector === 'teams');
        if (userIdentity) {
          let conversation: { id: string };
          try {
            conversation = await app.api.conversations.create({
              members: [{ id: userIdentity.externalId }],
              tenantId: deps.options.tenantId,
              channelData: { tenant: { id: deps.options.tenantId } },
            });
          } catch (error) {
            const reason = describeError(error);
            console.error('Teams conversation creation failed', reason);
            return {
              status: 'failed',
              reason: `Teams conversation creation failed: ${reason}`,
            };
          }
          record = {
            conversationId: conversation.id,
            conversationType: 'personal',
            externalId: userIdentity.externalId,
            tenantId: deps.options.tenantId,
            updatedAt: new Date().toISOString(),
          };
          deps.state.conversations[key] = record;
        } else {
          for (const [candidateKey, candidate] of Object.entries(deps.state.conversations)) {
            if (
              candidateKey.startsWith(`${key}:`) &&
              (candidate.conversationType ?? 'personal') === 'personal' &&
              (!record || candidate.updatedAt > record.updatedAt)
            ) {
              record = candidate;
              recordKey = candidateKey;
            }
          }
        }
      }
    }
  }

  if (!record || !recordKey) {
    return {
      status: 'not-reachable',
      reason: `no Teams conversation for '${message.recipientId}'`,
    };
  }

  let firstChunk = true;
  for (const chunk of prepareChunks(
    message.content,
    deps.options.maxMessageChars,
    deps.collective,
    record.conversationType,
  )) {
    const activity = new MessageActivityInput(chunk.text);
    if (deps.options.aiLabel) activity.addAiGenerated();
    addMentionEntities(activity, chunk.mentions);
    try {
      const sent = await app.send(record.conversationId, activity);
      const activityId = sent?.id;
      if (activityId) {
        recordMessage(
          deps.state,
          {
            appId,
            conversationId: record.conversationId,
            activityId,
            direction: 'outbound',
            ...(firstChunk && message.id !== undefined ? { legionMessageId: message.id } : {}),
            legionConversationId: message.conversationId,
          },
          deps.options.maxMessageRecords,
        );
      }
      firstChunk = false;
    } catch (error) {
      const reason = describeError(error);
      console.error('Teams message delivery failed', reason);
      return { status: 'failed', reason: `Teams message delivery failed: ${reason}` };
    }
  }

  if (message.approvalRequests?.length) {
    try {
      await sendApprovalCards(message.approvalRequests, (activity) =>
        app.send(record!.conversationId, activity),
      );
    } catch (error) {
      console.error('Teams approval card delivery failed', describeError(error));
    }
  }

  deps.state.legionConversationTargets[message.conversationId] = recordKey;
  if (deps.options.learnOutboundThread) {
    deps.state.legionConversations[recordKey] = message.conversationId;
  }
  try {
    await deps.stateStore.save(deps.state);
  } catch (error) {
    console.error('Teams state save failed after delivery', describeError(error));
  }

  return { status: 'delivered' };
}
