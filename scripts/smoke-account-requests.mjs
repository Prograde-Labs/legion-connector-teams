#!/usr/bin/env node
/**
 * End-to-end smoke test for Teams account requests against a local Legion
 * instance running this connector with transport "http".
 *
 * The connector must be reachable without Teams service-token validation:
 *   DANGEROUSLY_ALLOW_UNAUTHENTICATED_REQUESTS=true
 * and the reviewer participant must have these tools granted:
 *   teams__review_account_request, create_user, pair
 *
 * Required environment:
 *   LEGION_TEAMS_SMOKE_WORKSPACE       Legion workspace directory
 *   LEGION_TEAMS_SMOKE_TENANT          Teams tenant id
 *   LEGION_TEAMS_SMOKE_CONVERSATION_ID Personal conversation id for the synthetic requester
 *   LEGION_TEAMS_SMOKE_REVIEWER_AAD    Reviewer's Teams aadObjectId
 *
 * Optional:
 *   LEGION_TEAMS_SMOKE_BASE            default http://127.0.0.1:3978
 *   LEGION_TEAMS_SMOKE_PARTICIPANT     bot participant id, default assistant
 *   LEGION_TEAMS_SMOKE_LOG             Legion log path; enables prompt-card verification
 *   SMOKE_DECISION                      approve (default) or decline
 *
 * The connector's configured provisionedUserDefaults are used for the review
 * form and for the post-approval participant assertions.
 */
import { existsSync, readFileSync } from 'node:fs';

const base = process.env.LEGION_TEAMS_SMOKE_BASE ?? 'http://127.0.0.1:3978';
const participant = process.env.LEGION_TEAMS_SMOKE_PARTICIPANT ?? 'assistant';
const endpoint = `${base}/teams/${participant}/api/messages`;
const workspace = process.env.LEGION_TEAMS_SMOKE_WORKSPACE;
const tenantOverride = process.env.LEGION_TEAMS_SMOKE_TENANT;
const conversationId = process.env.LEGION_TEAMS_SMOKE_CONVERSATION_ID;
const reviewerAad = process.env.LEGION_TEAMS_SMOKE_REVIEWER_AAD;
const logPath = process.env.LEGION_TEAMS_SMOKE_LOG;
const decision = process.env.SMOKE_DECISION ?? 'approve';

for (const [name, value] of Object.entries({
  LEGION_TEAMS_SMOKE_WORKSPACE: workspace,
  LEGION_TEAMS_SMOKE_CONVERSATION_ID: conversationId,
  LEGION_TEAMS_SMOKE_REVIEWER_AAD: reviewerAad,
})) {
  if (!value) {
    console.error(`Missing ${name}`);
    process.exit(2);
  }
}
if (decision !== 'approve' && decision !== 'decline') {
  console.error('SMOKE_DECISION must be approve or decline');
  process.exit(2);
}

const configPath = `${workspace}/.legion/config.json`;
const config = JSON.parse(readFileSync(configPath, 'utf8'));
const teams = config.connectors?.find((connector) => connector.name === 'teams');
if (!teams) {
  console.error(`No teams connector in ${configPath}`);
  process.exit(2);
}
const tenant = tenantOverride ?? teams.options?.tenantId;
if (!tenant) {
  console.error('Set LEGION_TEAMS_SMOKE_TENANT or teams.options.tenantId');
  process.exit(2);
}
if (teams.options?.transport !== 'http') {
  console.warn('teams.options.transport is not "http"; the smoke test posts to the HTTP inbound endpoint.');
}

const defaults = teams.options?.provisionedUserDefaults ?? {};
const workspaceRoot = defaults.workspaceRoot ?? `${workspace}/sandbox/smoke-requester`;
const teamsUserTools = {
  communicate: 'auto',
  approval_response: 'auto',
  list_conversations: 'auto',
  get_conversation: 'auto',
  query_usage: 'auto',
  compact_conversation: 'auto',
};
const tools = { ...teamsUserTools, ...(defaults.tools ?? {}) };

const statePath = `${workspace}/.legion/connectors/teams/state.json`;
const participantsDir = `${workspace}/.legion/collective/participants`;
let botAppId;
try {
  const bot = JSON.parse(readFileSync(`${participantsDir}/${participant}.json`, 'utf8'));
  botAppId = bot.identities?.find((identity) => identity.connector === 'teams-bot')?.externalId;
} catch {
  // The recipient id is optional for the local HTTP endpoint.
}
const stamp = Date.now();
const requesterId = `smoke-requester-${decision}-${stamp}`;
const requesterName = `Smoke Requester ${stamp}`;

const results = [];
function check(name, ok, detail) {
  results.push({ name, ok: Boolean(ok), detail });
  console.log(`${ok ? 'PASS' : 'FAIL'}  ${name}${detail === undefined ? '' : ` — ${detail}`}`);
}
function sleep(ms) { return new Promise((resolve) => setTimeout(resolve, ms)); }
function readState() {
  try { return JSON.parse(readFileSync(statePath, 'utf8')); } catch { return undefined; }
}
function readLog() {
  if (!logPath || !existsSync(logPath)) return '';
  return readFileSync(logPath, 'utf8');
}
function parseSends(text) {
  return text.split('\n')
    .filter((line) => line.startsWith('[teams-send]'))
    .map((line) => {
      try { return JSON.parse(line.slice(line.indexOf('{'))); } catch { return undefined; }
    })
    .filter(Boolean);
}
async function post(activity) {
  const response = await fetch(endpoint, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify(activity),
  });
  const text = await response.text();
  let body;
  try { body = JSON.parse(text); } catch { body = text; }
  return { status: response.status, body };
}
function activity(type, from, extra = {}) {
  return {
    type,
    id: `smoke-${type}-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
    timestamp: new Date().toISOString(),
    channelId: 'msteams',
    from,
    ...(botAppId === undefined ? {} : { recipient: { id: botAppId, name: 'Assistant' } }),
    conversation: { id: conversationId, conversationType: 'personal', tenantId: tenant },
    locale: 'en-US',
    serviceUrl: `https://smba.trafficmanager.net/amer/${tenant}/`,
    channelData: { tenant: { id: tenant } },
    ...extra,
  };
}

console.log(`Base: ${base}`);
console.log(`Workspace: ${workspace}`);
console.log(`Requester: ${requesterId}`);
console.log(`Decision: ${decision}`);

const inboundOffset = readLog().length;
const inbound = activity('message', { id: requesterId, name: requesterName, aadObjectId: requesterId }, {
  text: 'I would like a Legion account.',
});
const inboundResponse = await post(inbound);
check('inbound personal message accepted', inboundResponse.status >= 200 && inboundResponse.status < 300,
  `HTTP ${inboundResponse.status}`);

let promptActivityId;
if (logPath) {
  await sleep(1500);
  const prompt = parseSends(readLog().slice(inboundOffset))
    .find((send) => send.conversationId === conversationId &&
      Array.isArray(send.attachments) && send.attachments.includes('application/vnd.microsoft.card.adaptive'));
  promptActivityId = prompt?.resultId;
  check('account-request prompt card delivered', typeof promptActivityId === 'string',
    promptActivityId ?? 'no adaptive card send found');
} else {
  console.log('SKIP  prompt-card verification (set LEGION_TEAMS_SMOKE_LOG)');
}

const submitOffset = readLog().length;
const submit = activity('invoke', { id: requesterId, name: requesterName, aadObjectId: requesterId }, {
  name: 'adaptiveCard/action',
  ...(promptActivityId === undefined ? {} : { replyToId: promptActivityId }),
  value: {
    action: {
      type: 'Action.Execute',
      verb: 'account-request',
      data: {
        action: 'account-request',
        name: requesterName,
        note: 'Local account-request smoke test',
      },
    },
  },
});
const submitResponse = await post(submit);
check('submit invoke accepted', submitResponse.status >= 200 && submitResponse.status < 300,
  `HTTP ${submitResponse.status} ${JSON.stringify(submitResponse.body).slice(0, 160)}`);

let request;
for (let i = 0; i < 40; i += 1) {
  await sleep(250);
  const state = readState();
  request = Object.values(state?.accountRequests ?? {})
    .find((entry) => entry.requester?.externalId === requesterId);
  if (request?.reviewDelivery) break;
}
check('request persisted', request !== undefined, request?.id);
check('review card receipt recorded', request?.reviewDelivery !== undefined,
  request?.reviewDelivery ? `${request.reviewDelivery.conversationType} ${request.reviewDelivery.activityId}` : 'missing');
if (!request?.reviewDelivery) {
  console.log(JSON.stringify({ results, request }, null, 2));
  process.exit(1);
}

if (logPath) {
  const reviewSend = parseSends(readLog().slice(submitOffset))
    .find((send) => send.conversationId === request.reviewDelivery.conversationId &&
      send.resultId === request.reviewDelivery.activityId);
  check('review card sent to configured destination', reviewSend !== undefined,
    reviewSend ? `activity ${reviewSend.resultId}` : 'no matching send');
}

const decisionOffset = readLog().length;
const decisionData = decision === 'approve'
  ? {
    action: 'account-review',
    requestId: request.id,
    decision: 'approve',
    name: requesterName,
    groups: JSON.stringify(defaults.groups ?? []),
    contacts: JSON.stringify(defaults.contacts ?? []),
    contactGroups: JSON.stringify(defaults.contactGroups ?? []),
    workspaceRoot,
    tools: JSON.stringify(tools),
  }
  : {
    action: 'account-review',
    requestId: request.id,
    decision: 'decline',
    reason: 'Local account-request smoke decline',
  };
const reviewActivity = activity('invoke', {
  id: reviewerAad,
  name: 'Smoke Reviewer',
  aadObjectId: reviewerAad,
}, {
  name: 'adaptiveCard/action',
  replyToId: request.reviewDelivery.activityId,
  conversation: {
    id: request.reviewDelivery.conversationId,
    conversationType: request.reviewDelivery.conversationType,
    tenantId: tenant,
  },
  value: {
    action: {
      type: 'Action.Execute',
      verb: 'account-review',
      data: decisionData,
    },
  },
});
const reviewResponse = await post(reviewActivity);
check(`${decision} invoke accepted`, reviewResponse.status >= 200 && reviewResponse.status < 300,
  `HTTP ${reviewResponse.status} ${JSON.stringify(reviewResponse.body).slice(0, 160)}`);

for (let i = 0; i < 60; i += 1) {
  await sleep(250);
  const state = readState();
  request = Object.values(state?.accountRequests ?? {}).find((entry) => entry.id === request.id);
  if (request && ['approved', 'declined', 'blocked', 'created', 'already-paired'].includes(request.status)) break;
}
check(`request ${decision === 'approve' ? 'approved' : 'declined'}`,
  request?.status === (decision === 'approve' ? 'approved' : 'declined'), request?.status);

let createdParticipant;
if (decision === 'approve') {
  check('saved creation matches reservation', request?.creation?.id === `teams-request-${request?.id}`,
    request?.creation?.id);
  const participantPath = request?.creation?.id
    ? `${participantsDir}/${request.creation.id}.json`
    : undefined;
  createdParticipant = participantPath && existsSync(participantPath)
    ? JSON.parse(readFileSync(participantPath, 'utf8'))
    : undefined;
  check('reserved participant created', createdParticipant !== undefined, createdParticipant?.id);
  check('created participant linked to requester', createdParticipant?.identities?.some((identity) =>
    identity.connector === 'teams' && identity.externalId === requesterId),
    JSON.stringify(createdParticipant?.identities ?? []));
  check('configured defaults persisted',
    (defaults.groups === undefined || defaults.groups.every((group) => (createdParticipant?.groups ?? []).includes(group))) &&
    (defaults.workspaceRoot === undefined || createdParticipant?.workspaceRoot === defaults.workspaceRoot) &&
    Object.entries(defaults.tools ?? {}).every(([name, policy]) =>
      JSON.stringify(createdParticipant?.tools?.[name]) === JSON.stringify(policy)),
    JSON.stringify({
      groups: createdParticipant?.groups,
      workspaceRoot: createdParticipant?.workspaceRoot,
      tools: createdParticipant?.tools,
    }));
} else {
  check('no participant created for decline', request?.creation === undefined, request?.creation?.id);
}

if (logPath) {
  await sleep(1000);
  const notification = parseSends(readLog().slice(decisionOffset))
    .find((send) => send.conversationId === conversationId && send.resultId);
  check('requester notification sent', notification !== undefined,
    notification ? `activity ${notification.resultId}` : 'no send found');
}

console.log(JSON.stringify({
  base,
  requesterId,
  requestId: request?.id,
  status: request?.status,
  participantId: createdParticipant?.id,
  reviewActivityId: request?.reviewDelivery?.activityId,
  results,
}, null, 2));
if (results.some((result) => !result.ok)) process.exit(1);
