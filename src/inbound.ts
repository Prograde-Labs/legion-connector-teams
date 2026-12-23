// src/inbound.ts
import type { ConnectorContext } from '@legion-collective/core';
import type { AccountRequester } from './account-request-state.js';
import type { CollectiveLike } from './directory.js';
import { MessageActivityInput, TypingActivityInput, stripMentionsText, type IMessageActivity } from '@microsoft/teams.api';
import { applyGroupPrefix } from './attribution.js';
import { handleCommand } from './commands.js';
import { isAwaitingApproval } from './approvals.js';
import { runCommunicate, type TeamsStreamer } from './communicate.js';
import type { BotEntry } from './directory.js';
import { describeError } from './errors.js';
import {
  channelDisplayName,
  findTeamsActor,
  hash6,
  provisionedChannelId,
  provisionedGroupId,
  provisionedUserId,
  readTeamsId,
  resolveChannelIdentity,
  resolveGroupIdentity,
  resolveIdentity,
  type ResolvedGroup,
} from './identity.js';
import type { ResolvedOptions } from './options.js';
import { provisionUser } from './provision.js';
import { resolveReplyHint } from './reply-hint.js';
import { sendText } from './render.js';
import { unsupportedChatText } from './supported-types.js';
import type { ConversationType, StateStore, TeamsState } from './state.js';
import { lookupMessageByActivityId, recordMessage } from './tool-state.js';
import type { IAdaptiveCard } from '@microsoft/teams.cards';

export interface TeamsActivity {
  id?: string;
  from?: { id?: string; name?: string; aadObjectId?: string };
  recipient?: { id?: string };
  conversation?: { id?: string; name?: string; conversationType?: string };
  channelData?: {
    tenant?: { id?: string };
    channel?: { id?: string; name?: string; type?: string };
    team?: { id?: string; name?: string };
    replyChain?: { id?: string };
  };
  serviceUrl?: string;
  replyToId?: string;
  text?: string;
  entities?: Array<{
    type?: string;
    text?: string;
    mentioned?: { id?: string; name?: string };
  }>;
  value?: { action?: { data?: Record<string, unknown> } };
}

export interface TeamsContextLike {
  activity: TeamsActivity;
  send: (activity: MessageActivityInput | TypingActivityInput | string) => Promise<unknown>;
  stream?: TeamsStreamer;
}

export function isBotTenant(bot: BotEntry, activity: TeamsActivity): boolean {
  return activity.channelData?.tenant?.id === bot.credentials.tenantId;
}

export const tenantMismatchText = 'This bot is not available in your tenant.';

export function hasBotMention(activity: TeamsActivity): boolean {
  const recipientId = activity.recipient?.id?.trim();
  if (!recipientId) return false;
  return (activity.entities ?? []).some(
    (entity) => entity.type === 'mention' && entity.mentioned?.id?.trim() === recipientId,
  );
}

export function threadConversationId(activity: TeamsActivity): string | undefined {
  const conversationId = activity.conversation?.id?.trim();
  if (!conversationId) return undefined;
  if (/;messageid=/i.test(conversationId)) return conversationId;
  const root = activity.channelData?.replyChain?.id?.trim();
  // A bare channel id is not a thread. Treat it as missing rather than
  // reusing the key reserved for proactive top-level channel delivery.
  return root ? `${conversationId};messageid=${root}` : undefined;
}

/** Private and shared channels are not supported; a missing type is standard. */
export function hasUnsupportedChannelType(activity: TeamsActivity): boolean {
  const type = activity.channelData?.channel?.type;
  return type === 'private' || type === 'shared';
}

function threadRootMessageId(activity: TeamsActivity, threadId: string): string | undefined {
  const root = activity.channelData?.replyChain?.id?.trim();
  if (root) return root;
  return /;messageid=([^;]+)/i.exec(threadId)?.[1];
}

export interface InboundDeps {
  bot: BotEntry;
  ctx: ConnectorContext;
  collective: CollectiveLike;
  state: TeamsState;
  stateStore: StateStore;
  options: ResolvedOptions;
  /** Render the opt-in account request form for an eligible unregistered DM. */
  accountRequestPrompt?: (
    requester: AccountRequester, suggestedName: string, code: string,
  ) => IAdaptiveCard;
}

function upsertPersonalConversation(
  state: TeamsState,
  key: string,
  externalId: string,
  displayName: string | undefined,
  activity: TeamsActivity,
): void {
  state.conversations[key] = {
    conversationId: activity.conversation?.id ?? '',
    conversationType: 'personal',
    externalId,
    tenantId: activity.channelData?.tenant?.id,
    serviceUrl: activity.serviceUrl,
    displayName,
    updatedAt: new Date().toISOString(),
  };
}

function upsertGroupConversation(
  state: TeamsState,
  key: string,
  group: ResolvedGroup,
  activity: TeamsActivity,
): void {
  state.conversations[key] = {
    conversationId: group.conversationId,
    conversationType: 'groupChat',
    externalId: group.conversationId,
    name: group.name,
    tenantId: activity.channelData?.tenant?.id,
    serviceUrl: activity.serviceUrl,
    updatedAt: new Date().toISOString(),
  };
}

function upsertChannelConversation(
  state: TeamsState,
  key: string,
  channelId: string,
  threadId: string,
  activity: TeamsActivity,
): void {
  state.conversations[key] = {
    conversationId: threadId,
    conversationType: 'channel',
    externalId: channelId,
    channelId,
    channelName: activity.channelData?.channel?.name,
    channelType: activity.channelData?.channel?.type,
    teamId: activity.channelData?.team?.id,
    teamName: activity.channelData?.team?.name,
    rootMessageId: activity.channelData?.replyChain?.id,
    tenantId: activity.channelData?.tenant?.id,
    serviceUrl: activity.serviceUrl,
    updatedAt: new Date().toISOString(),
  };
}

function stripBotMention(activity: TeamsActivity): string {
  if (!activity.recipient?.id) return activity.text?.trim() ?? '';
  return stripMentionsText(activity as unknown as IMessageActivity, {
    accountId: activity.recipient.id,
  })?.trim() ?? '';
}

async function autoProvision(
  deps: InboundDeps,
  aadObjectId: string,
  displayName: string | undefined,
  reply: (text: string) => Promise<void>,
): Promise<void> {
  const name = displayName ?? 'Teams user';
  const id = provisionedUserId(name, aadObjectId);
  const existing = deps.collective.get(id);

  if (existing && (existing.type !== 'user' || existing.status === 'retired' || existing.identities?.some(
    (identity) => identity.connector === 'teams' && identity.externalId !== aadObjectId,
  ))) {
    await reply(`Participant ${id} is already in use; ask an administrator to pair you.`);
    return;
  }

  let provisioned;
  try {
    provisioned = await provisionUser(deps.ctx, deps.options, { id, name }, existing);
  } catch (error) {
    await reply(`Provisioning failed: ${error instanceof Error ? error.message : String(error)}`);
    return;
  }
  if (provisioned && isAwaitingApproval(provisioned.result)) {
    await reply('Provisioning approval is pending.');
    return;
  }
  if (provisioned && provisioned.result.status !== 'success') {
    await reply(`Provisioning failed: ${provisioned.result.error ?? provisioned.result.status}`);
    return;
  }

  let paired;
  try {
    paired = await deps.ctx.callTool(
      deps.options.pairingParticipantId ?? deps.options.provisionerId,
      'pair',
      { participantId: id, connector: 'teams', externalId: aadObjectId },
    );
  } catch (error) {
    await reply(`Pairing failed: ${error instanceof Error ? error.message : String(error)}`);
    return;
  }
  if (isAwaitingApproval(paired.result)) {
    await reply('Pairing approval is pending.');
    return;
  }
  if (paired.result.status !== 'success') {
    await reply(`Pairing failed: ${paired.result.error ?? paired.result.status}`);
    return;
  }

  await reply(`Welcome, ${name}. You are now paired as ${id}.`);
}

async function autoProvisionGroup(
  deps: InboundDeps,
  conversationId: string,
  conversationName: string | undefined,
  reply: (text: string) => Promise<void>,
): Promise<void> {
  const id = provisionedGroupId(conversationName, conversationId);
  const name = conversationName?.trim() || `Teams group ${hash6(conversationId)}`;
  const existing = deps.collective.get(id);

  if (existing && (existing.type !== 'user' || existing.status === 'retired' || existing.identities?.some(
    (identity) => identity.connector === 'teams-group' && identity.externalId !== conversationId,
  ))) {
    await reply(`Participant ${id} is already in use; ask an administrator to pair this group.`);
    return;
  }

  let provisioned;
  try {
    provisioned = await provisionUser(deps.ctx, deps.options, { id, name }, existing);
  } catch (error) {
    await reply(`Provisioning failed: ${error instanceof Error ? error.message : String(error)}`);
    return;
  }
  if (provisioned && isAwaitingApproval(provisioned.result)) {
    await reply('Provisioning approval is pending.');
    return;
  }
  if (provisioned && provisioned.result.status !== 'success') {
    await reply(`Provisioning failed: ${provisioned.result.error ?? provisioned.result.status}`);
    return;
  }

  let paired;
  try {
    paired = await deps.ctx.callTool(
      deps.options.pairingParticipantId ?? deps.options.provisionerId,
      'pair',
      { participantId: id, connector: 'teams-group', externalId: conversationId },
    );
  } catch (error) {
    await reply(`Pairing failed: ${error instanceof Error ? error.message : String(error)}`);
    return;
  }
  if (isAwaitingApproval(paired.result)) {
    await reply('Pairing approval is pending.');
    return;
  }
  if (paired.result.status !== 'success') {
    await reply(`Pairing failed: ${paired.result.error ?? paired.result.status}`);
    return;
  }

  await reply(`Welcome, ${name}. This group is now paired as ${id}.`);
}

async function autoProvisionChannel(
  deps: InboundDeps,
  channelId: string,
  channelName: string | undefined,
  teamName: string | undefined,
  reply: (text: string) => Promise<void>,
): Promise<void> {
  const id = provisionedChannelId(channelName, channelId);
  const name = channelDisplayName(channelName, teamName, channelId);
  const existing = deps.collective.get(id);

  if (existing && (existing.type !== 'user' || existing.status === 'retired' || existing.identities?.some(
    (identity) => identity.connector === 'teams-channel' && identity.externalId !== channelId,
  ))) {
    await reply(`Participant ${id} is already in use; ask an administrator to pair this channel.`);
    return;
  }

  let provisioned;
  try {
    provisioned = await provisionUser(deps.ctx, deps.options, { id, name }, existing);
  } catch (error) {
    await reply(`Provisioning failed: ${error instanceof Error ? error.message : String(error)}`);
    return;
  }
  if (provisioned && isAwaitingApproval(provisioned.result)) {
    await reply('Provisioning approval is pending.');
    return;
  }
  if (provisioned && provisioned.result.status !== 'success') {
    await reply(`Provisioning failed: ${provisioned.result.error ?? provisioned.result.status}`);
    return;
  }

  let paired;
  try {
    paired = await deps.ctx.callTool(
      deps.options.pairingParticipantId ?? deps.options.provisionerId,
      'pair',
      { participantId: id, connector: 'teams-channel', externalId: channelId },
    );
  } catch (error) {
    await reply(`Pairing failed: ${error instanceof Error ? error.message : String(error)}`);
    return;
  }
  if (isAwaitingApproval(paired.result)) {
    await reply('Pairing approval is pending.');
    return;
  }
  if (paired.result.status !== 'success') {
    await reply(`Pairing failed: ${paired.result.error ?? paired.result.status}`);
    return;
  }

  await reply(`Welcome, ${name}. This channel is now paired as ${id}.`);
}

function startTyping(context: TeamsContextLike, intervalMs: number): () => void {
  if (intervalMs <= 0) return () => undefined;
  const tick = () => context.send(new TypingActivityInput()).catch(() => undefined);
  tick();
  const interval = setInterval(tick, intervalMs);
  let stopped = false;
  return () => {
    if (stopped) return;
    stopped = true;
    clearInterval(interval);
  };
}

async function runTurn(args: {
  deps: InboundDeps;
  context: TeamsContextLike;
  participantId: string;
  key: string;
  text: string;
  finalTextSuffix?: string;
  recordConversationId?: string;
  conversationType?: ConversationType;
}): Promise<void> {
  const {
    deps, context, participantId, key, text, finalTextSuffix, recordConversationId,
    conversationType,
  } = args;
  const stopTyping = startTyping(context, deps.options.typingIntervalMs);

  try {
    const turn = await runCommunicate({
      ctx: deps.ctx,
      userId: participantId,
      botOwnerId: deps.bot.participantId,
      text,
      conversationId: deps.state.legionConversations[key],
      options: deps.options,
      finalTextSuffix,
      mentions: {
        collective: deps.collective,
        conversationType,
      },
      stream: context.stream,
      send: (activity) => context.send(activity),
      stopTyping,
      logContext: {
        botAppId: deps.bot.appId,
        teamsConversationId: context.activity.conversation?.id,
        inboundActivityId: context.activity.id,
        clientSecret: deps.bot.credentials.clientSecret,
      },
    });

    const { conversationId, storedMessageId, outboundActivityId } = turn;
    let changed = false;
    if (conversationId !== undefined) {
      deps.state.legionConversations[key] = conversationId;
      deps.state.legionConversationTargets[conversationId] = key;
      changed = true;
    }

    const teamsConversationId = recordConversationId ?? context.activity.conversation?.id;
    const inboundActivityId = context.activity.id;
    if (teamsConversationId && inboundActivityId && storedMessageId) {
      recordMessage(
        deps.state,
        {
          appId: deps.bot.appId,
          conversationId: teamsConversationId,
          activityId: inboundActivityId,
          direction: 'inbound',
          legionMessageId: storedMessageId,
          ...(conversationId === undefined ? {} : { legionConversationId: conversationId }),
        },
        deps.options.maxMessageRecords,
      );
      changed = true;
    }
    if (teamsConversationId && outboundActivityId) {
      recordMessage(
        deps.state,
        {
          appId: deps.bot.appId,
          conversationId: teamsConversationId,
          activityId: outboundActivityId,
          direction: 'outbound',
          ...(conversationId === undefined ? {} : { legionConversationId: conversationId }),
        },
        deps.options.maxMessageRecords,
      );
      changed = true;
    }
    if (changed) await deps.stateStore.save(deps.state);
  } finally {
    stopTyping();
  }
}

export async function handleInbound(
  deps: InboundDeps,
  context: TeamsContextLike,
): Promise<void> {
  const activity = context.activity;
  const reply = (text: string) => sendText((message) => context.send(message), deps.options.aiLabel, text);
  const sendCard = async (card: IAdaptiveCard) => {
    const activity = new MessageActivityInput().addCard('adaptive', card);
    if (deps.options.aiLabel) activity.addAiGenerated();
    await context.send(activity);
  };
  const conversationType = activity.conversation?.conversationType;
  const isGroup = conversationType === 'groupChat';
  const isChannel = conversationType === 'channel';

  if (
    conversationType !== 'personal' &&
    !(isGroup && deps.options.groupChats) &&
    !(isChannel && deps.options.channels)
  ) {
    await reply(unsupportedChatText(deps.options));
    return;
  }
  if (!isBotTenant(deps.bot, activity)) {
    await reply(tenantMismatchText);
    return;
  }
  const aadObjectId = readTeamsId(activity.from);
  if (!aadObjectId) {
    await reply('Unable to read your Teams identity.');
    return;
  }

  if (isChannel) {
    if (!hasBotMention(activity)) return;

    if (hasUnsupportedChannelType(activity)) {
      await reply('Only standard channels are supported.');
      return;
    }

    const channelId = activity.channelData?.channel?.id?.trim();
    const threadId = threadConversationId(activity);
    if (!channelId || !threadId) {
      await reply('Unable to read the channel conversation.');
      return;
    }

    const outcome = resolveChannelIdentity({
      collective: deps.collective,
      state: deps.state,
      appId: deps.bot.appId,
      channelId,
      channelName: activity.channelData?.channel?.name,
      teamName: activity.channelData?.team?.name,
      options: deps.options,
    });

    switch (outcome.kind) {
      case 'pairing':
        await deps.stateStore.save(deps.state);
        await reply(
          `This channel isn't registered with Legion yet. Ask someone with the \`pair\` tool to run ` +
          `\`/pair ${outcome.code}\` (or \`/pair ${outcome.code} <participant-id>\`). ` +
          `Channel ID: ${channelId}.`,
        );
        return;

      case 'reject':
        await reply(
          `This channel isn't registered with Legion yet. Channel ID: ${channelId}. ` +
          'Ask an administrator to register it.',
        );
        return;

      case 'auto-provision':
        await autoProvisionChannel(
          deps,
          channelId,
          activity.channelData?.channel?.name,
          activity.channelData?.team?.name,
          reply,
        );
        await deps.stateStore.save(deps.state);
        return;

      case 'resolved':
      case 'fallback': {
        const participant = outcome.channel;
        const key = `${deps.bot.appId}:${participant.participantId}:${threadId}`;
        upsertChannelConversation(deps.state, key, channelId, threadId, activity);
        // A proactive top-level post records its activity id with the Legion
        // conversation it came from. The first reply in the new thread can
        // continue that conversation even though the thread key is new.
        if (deps.options.learnOutboundThread && deps.state.legionConversations[key] === undefined) {
          const rootId = threadRootMessageId(activity, threadId);
          const root = rootId
            ? lookupMessageByActivityId(deps.state, rootId, deps.bot.appId)
            : undefined;
          const originating = root?.legionConversationId;
          if (originating) {
            deps.state.legionConversations[key] = originating;
            deps.state.legionConversationTargets[originating] = key;
          }
        }
        await deps.stateStore.save(deps.state);
        deps.ctx.registry.setActive(participant.participantId, 'teams');

        const text = stripBotMention(activity);
        if (text.startsWith('/')) {
          const sender = findTeamsActor(deps.collective, aadObjectId);
          const stopTyping = startTyping(context, deps.options.typingIntervalMs);
          try {
            const handled = await handleCommand({
              appId: deps.bot.appId,
              participantId: participant.participantId,
              senderParticipantId: sender?.id,
              aadObjectId,
              senderName: activity.from?.name,
              conversationKey: key,
              conversationId: threadId,
              channelId,
              channelName: activity.channelData?.channel?.name,
              teamId: activity.channelData?.team?.id,
              teamName: activity.channelData?.team?.name,
              isFallback: outcome.kind === 'fallback',
              isChannel: true,
              text,
              state: deps.state,
              collective: deps.collective,
              ctx: deps.ctx,
              options: deps.options,
              send: reply,
              sendCard,
              stopTyping,
            });
            if (handled) {
              await deps.stateStore.save(deps.state);
              return;
            }
          } finally {
            stopTyping();
          }
        }

        const message = text
          ? applyGroupPrefix(deps.options.groupSenderPrefix, activity.from?.name ?? 'Unknown', text)
          : '';
        await runTurn({
          deps,
          context,
          participantId: participant.participantId,
          key,
          text: message,
          finalTextSuffix: resolveReplyHint(deps.options.channelReplyHint, deps.bot.name),
          recordConversationId: threadId,
          conversationType: 'channel',
        });
        return;
      }
    }
  }

  if (isGroup) {
    const conversationId = activity.conversation?.id?.trim();
    if (!conversationId) {
      await reply('Unable to read the group conversation.');
      return;
    }

    const outcome = resolveGroupIdentity({
      collective: deps.collective,
      state: deps.state,
      appId: deps.bot.appId,
      conversationId,
      name: activity.conversation?.name,
      options: deps.options,
    });

    switch (outcome.kind) {
      case 'pairing':
        await deps.stateStore.save(deps.state);
        await reply(
          `This group isn't registered with Legion yet. Ask someone with the \`pair\` tool to run ` +
          `\`/pair ${outcome.code}\` (or \`/pair ${outcome.code} <participant-id>\`). ` +
          `Group ID: ${conversationId}.`,
        );
        return;

      case 'reject':
        await reply(
          `This group isn't registered with Legion yet. Group ID: ${conversationId}. ` +
          'Ask an administrator to register it.',
        );
        return;

      case 'auto-provision':
        await autoProvisionGroup(deps, conversationId, outcome.name, reply);
        await deps.stateStore.save(deps.state);
        return;

      case 'resolved':
      case 'fallback': {
        const group = outcome.group;
        const key = `${deps.bot.appId}:${group.participantId}:${conversationId}`;
        upsertGroupConversation(deps.state, key, group, activity);
        await deps.stateStore.save(deps.state);
        deps.ctx.registry.setActive(group.participantId, 'teams');

        const text = stripBotMention(activity);
        if (text.startsWith('/')) {
          const sender = findTeamsActor(deps.collective, aadObjectId);
          const stopTyping = startTyping(context, deps.options.typingIntervalMs);
          try {
            const handled = await handleCommand({
              appId: deps.bot.appId,
              participantId: group.participantId,
              senderParticipantId: sender?.id,
              aadObjectId,
              senderName: activity.from?.name,
              conversationKey: key,
              conversationId,
              isFallback: outcome.kind === 'fallback',
              isGroup: true,
              text,
              state: deps.state,
              collective: deps.collective,
              ctx: deps.ctx,
              options: deps.options,
              send: reply,
              sendCard,
              stopTyping,
            });
            if (handled) {
              await deps.stateStore.save(deps.state);
              return;
            }
          } finally {
            stopTyping();
          }
        }

        const message = text
          ? applyGroupPrefix(deps.options.groupSenderPrefix, activity.from?.name ?? 'Unknown', text)
          : '';
        await runTurn({
          deps,
          context,
          participantId: group.participantId,
          key,
          text: message,
          conversationType: 'groupChat',
        });
        return;
      }
    }
  }

  const outcome = resolveIdentity({
    collective: deps.collective,
    state: deps.state,
    appId: deps.bot.appId,
    aadObjectId,
    displayName: activity.from?.name,
    options: deps.options,
  });

  switch (outcome.kind) {
    case 'pairing': {
      await deps.stateStore.save(deps.state);
      const text =
        `Not registered with Legion yet. Ask someone with the \`pair\` tool to run ` +
        `\`/pair ${outcome.code}\` (or \`/pair ${outcome.code} <participant-id>\`). ` +
        `Your Teams ID: ${outcome.aadObjectId}.`;
      const prompt = deps.accountRequestPrompt;
      const conversationId = activity.conversation?.id?.trim();
      const tenantId = activity.channelData?.tenant?.id?.trim();
      if (prompt && conversationId && tenantId) {
        try {
          const card = prompt(
            { appId: deps.bot.appId, tenantId, externalId: outcome.aadObjectId, conversationId },
            activity.from?.name?.trim() || 'Teams user',
            outcome.code,
          );
          await sendCard(card);
          return;
        } catch (error) {
          // The code-only text remains a usable fallback when the card cannot post.
          console.error('Teams account request prompt failed', describeError(error));
        }
      }
      await reply(text);
      return;
    }

    case 'reject':
      await reply(
        `Not registered with Legion yet. Your Teams ID: ${outcome.aadObjectId}. Ask an administrator to register you.`,
      );
      return;

    case 'auto-provision':
      await autoProvision(deps, outcome.aadObjectId, outcome.displayName, reply);
      await deps.stateStore.save(deps.state);
      return;

    case 'resolved':
    case 'fallback': {
      const user = outcome.user;
      const key = `${deps.bot.appId}:${user.participantId}` +
        (outcome.kind === 'fallback' ? `:${user.aadObjectId}` : '');
      upsertPersonalConversation(deps.state, key, user.aadObjectId, user.displayName, activity);
      await deps.stateStore.save(deps.state);
      deps.ctx.registry.setActive(user.participantId, 'teams');

      const text = activity.text?.trim();
      if (!text) {
        await reply('Empty message.');
        return;
      }

      if (text.startsWith('/')) {
        const stopTyping = startTyping(context, deps.options.typingIntervalMs);
        try {
          const handled = await handleCommand({
            appId: deps.bot.appId,
            participantId: user.participantId,
            senderParticipantId: user.participantId,
            aadObjectId: user.aadObjectId,
            senderName: user.displayName,
            conversationKey: key,
            isFallback: outcome.kind === 'fallback',
            text,
            state: deps.state,
            collective: deps.collective,
            ctx: deps.ctx,
            options: deps.options,
            send: reply,
            sendCard,
            stopTyping,
          });
          if (handled) {
            await deps.stateStore.save(deps.state);
            return;
          }
        } finally {
          stopTyping();
        }
      }

      await runTurn({
        deps,
        context,
        participantId: user.participantId,
        key,
        text,
        conversationType: 'personal',
      });
      return;
    }
  }
}
