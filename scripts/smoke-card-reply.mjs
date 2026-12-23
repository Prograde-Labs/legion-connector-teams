#!/usr/bin/env node
/**
 * Local smoke test for teams__send_card replyToMessageId.
 *
 * Runs the built connector tools against a fake Teams app and a temporary
 * state directory, so it needs no live Teams channel or bot credentials.
 * Build first with `npm run build`, then run:
 *
 *   node scripts/smoke-card-reply.mjs
 */
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { resolveOptions } from '../dist/options.js';
import { emptyState, StateStore } from '../dist/state.js';
import { recordMessage } from '../dist/tool-state.js';
import { sendCardTool, updateCardTool } from '../dist/tools.js';

const appId = 'app';
const channelId = '19:smoke-channel@thread.tacv2';
const groupId = '19:smoke-group@thread.v2';
const card = { type: 'AdaptiveCard', version: '1.4', body: [] };
const updatedCard = {
  type: 'AdaptiveCard',
  version: '1.4',
  body: [{ type: 'TextBlock', text: 'Updated reply' }],
};

const baseParticipants = [
  { id: 'assistant', identities: [{ connector: 'teams-bot', externalId: appId }] },
  { id: 'alice', identities: [{ connector: 'teams', externalId: 'aad-1' }] },
  { id: 'team-eng', identities: [{ connector: 'teams-group', externalId: groupId }] },
  { id: 'team-general', identities: [{ connector: 'teams-channel', externalId: channelId }] },
];

const results = [];
const cleanup = [];
let tempCounter = 0;

function check(name, ok, detail) {
  results.push({ name, ok: Boolean(ok), detail });
  console.log(`${ok ? 'PASS' : 'FAIL'}  ${name}${detail === undefined ? '' : ` — ${detail}`}`);
}

async function setup(args = {}) {
  const participants = args.participants ?? baseParticipants;
  const sent = [];
  const app = {
    initialize: async () => undefined,
    start: async () => undefined,
    stop: async () => undefined,
    send: async (conversationId, activity) => {
      sent.push({ conversationId, activity });
      return { id: `act-${sent.length}` };
    },
    api: {
      conversations: {
        create: async () => ({ id: 'conv-new' }),
        updateActivity: async () => undefined,
      },
      reactions: {
        add: async () => undefined,
        delete: async () => undefined,
      },
    },
    on: () => undefined,
  };
  const collective = {
    list: () => participants,
    get: (id) => participants.find((participant) => participant.id === id),
    findByIdentity: (connector, externalId) => participants.find((participant) =>
      participant.identities?.some((identity) =>
        identity.connector === connector && identity.externalId === externalId)),
  };
  const pool = {
    getByAppId: (appIdToFind) => (appIdToFind === appId ? app : undefined),
    ownerOf: (appIdToFind) => (appIdToFind === appId ? 'assistant' : undefined),
  };
  const stateDir = join(cleanup[0], `state-${++tempCounter}`);
  const store = new StateStore(stateDir);
  const state = { ...emptyState(), conversations: args.conversations ?? {} };
  const options = resolveOptions({
    stateDir,
    tenantId: 'tenant-1',
    ...(args.options ?? {}),
  });
  const deps = { collective, pool, state, store, options };
  const context = { participant: { id: 'assistant' } };
  return { deps, context, store, sent };
}

async function execute(tool, context, args) {
  return tool.execute(args, context);
}

async function main() {
  const root = await mkdtemp(join(tmpdir(), 'teams-card-reply-smoke-'));
  cleanup.push(root);
  console.log(`Smoke workspace: ${root}`);

  const happy = await setup();
  const sendCard = sendCardTool(happy.deps);
  const updateCard = updateCardTool(happy.deps);

  const top = await execute(sendCard, happy.context, {
    participantId: 'team-general',
    card,
  });
  const topData = top.data ?? {};
  check('top-level channel card posts to channel id',
    top.status === 'success' && topData.conversationId === channelId && topData.activityId === 'act-1',
    JSON.stringify(topData));

  const threadId = `${channelId};messageid=${topData.activityId}`;
  const reply = await execute(sendCard, happy.context, {
    replyToMessageId: topData.activityId,
    card,
  });
  const replyData = reply.data ?? {};
  check('reply to top-level channel card posts into its new thread',
    reply.status === 'success' &&
    replyData.conversationId === threadId &&
    replyData.activityId === 'act-2' &&
    happy.sent[1]?.conversationId === threadId,
    `${replyData.conversationId} activity ${replyData.activityId}`);
  check('reply is recorded as an outbound thread message',
    happy.deps.state.messages[`${appId}:act-2`]?.conversationId === threadId &&
    happy.deps.state.messages[`${appId}:act-2`]?.direction === 'outbound',
    JSON.stringify(happy.deps.state.messages[`${appId}:act-2`]));
  check('reply does not create or bind a Legion conversation',
    Object.keys(happy.deps.state.legionConversations).length === 0 &&
    Object.keys(happy.deps.state.legionConversationTargets).length === 0,
    JSON.stringify({
      legionConversations: happy.deps.state.legionConversations,
      legionConversationTargets: happy.deps.state.legionConversationTargets,
    }));

  const followUp = await execute(sendCard, happy.context, {
    replyToMessageId: 'act-2',
    card,
  });
  const followUpData = followUp.data ?? {};
  check('reply to a message already in a thread stays in that thread',
    followUp.status === 'success' &&
    followUpData.conversationId === threadId &&
    happy.sent[2]?.conversationId === threadId,
    JSON.stringify(followUpData));

  const updated = await execute(updateCard, happy.context, {
    messageId: 'act-2',
    card: updatedCard,
  });
  const updatedActivity = happy.sent[3]?.activity ?? {};
  check('reply can be updated with teams__update_card',
    updated.status === 'success' &&
    updated.data?.conversationId === threadId &&
    updated.data?.activityId === 'act-2' &&
    happy.sent[3]?.conversationId === threadId &&
    updatedActivity.id === 'act-2',
    JSON.stringify(updated.data ?? updated));

  recordMessage(
    happy.deps.state,
    {
      appId,
      conversationId: channelId,
      activityId: 'act-legion-top',
      direction: 'outbound',
      legionMessageId: 'legion-msg-top',
    },
    happy.deps.options.maxMessageRecords,
  );
  const byLegionId = await execute(sendCard, happy.context, {
    replyToMessageId: 'legion-msg-top',
    card,
  });
  check('reply accepts a recorded Legion message id for a top-level channel post',
    byLegionId.status === 'success' &&
    byLegionId.data?.conversationId === `${channelId};messageid=act-legion-top`,
    JSON.stringify(byLegionId.data ?? byLegionId));

  const persisted = await happy.store.load();
  check('thread reply state is persisted to disk',
    persisted.messages[`${appId}:act-2`]?.conversationId === threadId,
    persisted.messages[`${appId}:act-2`]?.conversationId);

  const conflicts = await setup();
  const conflictWithParticipant = await execute(sendCardTool(conflicts.deps), conflicts.context, {
    replyToMessageId: 'act-1',
    participantId: 'alice',
    card,
  });
  const conflictWithConversation = await execute(sendCardTool(conflicts.deps), conflicts.context, {
    replyToMessageId: 'act-1',
    conversationId: 'conv-1',
    card,
  });
  check('replyToMessageId is mutually exclusive with participantId and conversationId',
    conflictWithParticipant.status === 'error' &&
    conflictWithConversation.status === 'error' &&
    conflicts.sent.length === 0,
    `${conflictWithParticipant.error}; ${conflictWithConversation.error}`);

  const channelConversation = {
    [`${appId}:team-general:${channelId}`]: {
      conversationId: channelId,
      conversationType: 'channel',
      externalId: channelId,
      channelId,
      updatedAt: '2026-12-22T00:00:00.000Z',
    },
  };
  const channelSetup = async (options = {}, channelType) => setup({
    conversations: {
      [`${appId}:team-general:${channelId}`]: {
        ...channelConversation[`${appId}:team-general:${channelId}`],
        ...(channelType === undefined ? {} : { channelType }),
      },
    },
    options,
  });

  const unknown = await channelSetup();
  const unknownResult = await execute(sendCardTool(unknown.deps), unknown.context, {
    replyToMessageId: 'act-missing',
    card,
  });
  check('unknown reply target is rejected without sending',
    unknownResult.status === 'error' && unknownResult.error?.includes('not found') &&
    unknown.sent.length === 0,
    unknownResult.error);

  const inbound = await channelSetup();
  recordMessage(inbound.deps.state, {
    appId,
    conversationId: channelId,
    activityId: 'act-inbound',
    direction: 'inbound',
  }, 10);
  const inboundResult = await execute(sendCardTool(inbound.deps), inbound.context, {
    replyToMessageId: 'act-inbound',
    card,
  });
  check('inbound reply target is rejected without sending',
    inboundResult.status === 'error' && inboundResult.error?.includes('was not sent by') &&
    inbound.sent.length === 0,
    inboundResult.error);

  const otherBot = await channelSetup();
  recordMessage(otherBot.deps.state, {
    appId: 'other-bot',
    conversationId: channelId,
    activityId: 'act-other-bot',
    direction: 'outbound',
  }, 10);
  const otherBotResult = await execute(sendCardTool(otherBot.deps), otherBot.context, {
    replyToMessageId: 'act-other-bot',
    card,
  });
  check('another bot\'s reply target is rejected without sending',
    otherBotResult.status === 'error' && otherBotResult.error?.includes('another bot') &&
    otherBot.sent.length === 0,
    otherBotResult.error);

  const personal = await setup({
    conversations: {
      [`${appId}:alice`]: {
        conversationId: 'conv-personal',
        conversationType: 'personal',
        updatedAt: '2026-12-22T00:00:00.000Z',
      },
    },
  });
  recordMessage(personal.deps.state, {
    appId,
    conversationId: 'conv-personal',
    activityId: 'act-personal',
    direction: 'outbound',
  }, 10);
  const personalResult = await execute(sendCardTool(personal.deps), personal.context, {
    replyToMessageId: 'act-personal',
    card,
  });
  check('personal chat reply target is rejected with a clear error',
    personalResult.status === 'error' &&
    personalResult.error?.includes('personal') &&
    personalResult.error?.includes('standard channel') &&
    personal.sent.length === 0,
    personalResult.error);

  const group = await setup({
    conversations: {
      [`${appId}:team-eng:${groupId}`]: {
        conversationId: groupId,
        conversationType: 'groupChat',
        externalId: groupId,
        updatedAt: '2026-12-22T00:00:00.000Z',
      },
    },
  });
  recordMessage(group.deps.state, {
    appId,
    conversationId: groupId,
    activityId: 'act-group',
    direction: 'outbound',
  }, 10);
  const groupResult = await execute(sendCardTool(group.deps), group.context, {
    replyToMessageId: 'act-group',
    card,
  });
  check('group chat reply target is rejected with a clear error',
    groupResult.status === 'error' &&
    groupResult.error?.includes('groupChat') &&
    groupResult.error?.includes('standard channel') &&
    group.sent.length === 0,
    groupResult.error);

  const privateChannel = await channelSetup({}, 'private');
  recordMessage(privateChannel.deps.state, {
    appId,
    conversationId: channelId,
    activityId: 'act-private',
    direction: 'outbound',
  }, 10);
  const privateResult = await execute(sendCardTool(privateChannel.deps), privateChannel.context, {
    replyToMessageId: 'act-private',
    card,
  });
  check('non-standard channel reply target is rejected without sending',
    privateResult.status === 'error' && privateResult.error?.includes('not a standard channel') &&
    privateChannel.sent.length === 0,
    privateResult.error);

  const disabled = await channelSetup({ channels: false });
  recordMessage(disabled.deps.state, {
    appId,
    conversationId: channelId,
    activityId: 'act-disabled',
    direction: 'outbound',
  }, 10);
  const disabledResult = await execute(sendCardTool(disabled.deps), disabled.context, {
    replyToMessageId: 'act-disabled',
    card,
  });
  check('channels disabled rejects the reply without sending',
    disabledResult.status === 'error' && disabledResult.error?.includes('channels are disabled') &&
    disabled.sent.length === 0,
    disabledResult.error);

  const limited = await channelSetup({ maxCardBytes: 10 });
  recordMessage(limited.deps.state, {
    appId,
    conversationId: channelId,
    activityId: 'act-limited',
    direction: 'outbound',
  }, 10);
  const limitedResult = await execute(sendCardTool(limited.deps), limited.context, {
    replyToMessageId: 'act-limited',
    card,
  });
  check('card size limit still applies to thread replies',
    limitedResult.status === 'error' && limitedResult.error?.includes('max 10') &&
    limited.sent.length === 0,
    limitedResult.error);

  console.log(JSON.stringify({ results }, null, 2));
  if (results.some((result) => !result.ok)) process.exitCode = 1;
}

try {
  await main();
} finally {
  for (const dir of cleanup) await rm(dir, { recursive: true, force: true });
}
