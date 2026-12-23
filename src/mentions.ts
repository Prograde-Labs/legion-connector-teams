import type { MessageActivityInput } from '@microsoft/teams.api';
import type { CollectiveLike } from './directory.js';
import { chunkMarkdown } from './render.js';
import type { ConversationType } from './state.js';

export interface MentionEntity {
  type: 'mention';
  text: string;
  mentioned: { id: string; name: string; role: 'user' };
}

export interface PreparedText {
  text: string;
  mentions: MentionEntity[];
}

export interface MentionContext {
  collective: CollectiveLike;
  conversationType?: ConversationType;
}

interface EligibleParticipant {
  id: string;
  label: string;
  externalId: string;
}

interface DisplayNameEntry {
  nameLower: string;
  nameLength: number;
  participants: EligibleParticipant[];
}

interface MentionLookup {
  byId: Map<string, EligibleParticipant>;
  names: DisplayNameEntry[];
}

type ScanAction =
  | { kind: 'escaped'; end: number }
  | { kind: 'mention'; end: number; participant: EligibleParticipant };

const TOKEN_CONTINUATION = /[\p{L}\p{N}_-]/u;
const EMAIL_LOCAL = /[\p{L}\p{N}._%+-]/u;
const PARTICIPANT_ID_TEXT = /^[A-Za-z0-9][A-Za-z0-9_-]*/;
const CARD_SCAN_SKIP = new Set(['actions', 'data', 'msteams']);

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function supportsMentions(conversationType: string | undefined): boolean {
  return conversationType === 'groupChat' || conversationType === 'channel';
}

function eligibleParticipants(collective: CollectiveLike): EligibleParticipant[] {
  const eligible: EligibleParticipant[] = [];
  for (const participant of collective.list()) {
    if ((participant.status ?? 'active') !== 'active') continue;
    const identity = participant.identities?.find(
      (item) => item.connector === 'teams' && item.externalId.trim() !== '',
    );
    const externalId = identity?.externalId.trim();
    if (!externalId) continue;
    const label = participant.name?.trim() || participant.id.trim();
    if (!label) continue;
    eligible.push({ id: participant.id, label, externalId });
  }
  return eligible;
}

function buildLookup(collective: CollectiveLike): MentionLookup {
  const eligible = eligibleParticipants(collective);
  const byId = new Map<string, EligibleParticipant>();
  const byName = new Map<string, EligibleParticipant[]>();
  for (const participant of eligible) {
    byId.set(participant.id, participant);
    const key = participant.label.toLowerCase();
    const list = byName.get(key) ?? [];
    list.push(participant);
    byName.set(key, list);
  }
  const names: DisplayNameEntry[] = [...byName.entries()]
    .map(([nameLower, participants]) => ({
      nameLower,
      nameLength: participants[0].label.length,
      participants,
    }))
    .sort((left, right) => right.nameLength - left.nameLength);
  return { byId, names };
}

function isContinuation(char: string | undefined): boolean {
  return char !== undefined && TOKEN_CONTINUATION.test(char);
}

function isEmailBoundary(text: string, index: number): boolean {
  return index === 0 || !EMAIL_LOCAL.test(text[index - 1]);
}

function findMentionEnd(
  text: string,
  atIndex: number,
  lookup: MentionLookup,
): { participant: EligibleParticipant; end: number } | undefined {
  const start = atIndex + 1;
  const idMatch = PARTICIPANT_ID_TEXT.exec(text.slice(start));
  if (idMatch) {
    const candidate = idMatch[0];
    const end = start + candidate.length;
    if (!isContinuation(text[end])) {
      const participant = lookup.byId.get(candidate);
      if (participant) return { participant, end };
    }
  }
  for (const entry of lookup.names) {
    const end = start + entry.nameLength;
    const candidate = text.slice(start, end);
    if (candidate.toLowerCase() !== entry.nameLower) continue;
    if (isContinuation(text[end])) continue;
    if (entry.participants.length !== 1) return undefined;
    return { participant: entry.participants[0], end };
  }
  return undefined;
}

function scanAt(text: string, index: number, lookup: MentionLookup): ScanAction | undefined {
  if (text[index] === '\\' && text[index + 1] === '@') {
    return { kind: 'escaped', end: index + 2 };
  }
  if (text[index] !== '@') return undefined;
  if (!isEmailBoundary(text, index)) return undefined;
  const resolved = findMentionEnd(text, index, lookup);
  if (!resolved) return undefined;
  return { kind: 'mention', end: resolved.end, participant: resolved.participant };
}

export function escapeMentionLabel(label: string): string {
  return label
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;');
}

export function buildMentionEntity(label: string, externalId: string): MentionEntity {
  return {
    type: 'mention',
    text: `<at>${escapeMentionLabel(label)}</at>`,
    mentioned: { id: externalId, name: label, role: 'user' },
  };
}

function mentionKey(entity: MentionEntity): string {
  return `${entity.text}\u0000${entity.mentioned.id}`;
}

function prepareWithLookup(
  text: string,
  lookup: MentionLookup,
  entities: Map<string, MentionEntity>,
): string {
  let output = '';
  let index = 0;
  while (index < text.length) {
    const action = scanAt(text, index, lookup);
    if (!action) {
      output += text[index];
      index += 1;
      continue;
    }
    if (action.kind === 'escaped') {
      output += '@';
      index = action.end;
      continue;
    }
    const entity = buildMentionEntity(action.participant.label, action.participant.externalId);
    output += entity.text;
    const key = mentionKey(entity);
    if (!entities.has(key)) entities.set(key, entity);
    index = action.end;
  }
  return output;
}

export function prepareText(
  text: string,
  collective: CollectiveLike,
  conversationType: ConversationType | undefined,
): PreparedText {
  if (!supportsMentions(conversationType)) return { text, mentions: [] };
  const lookup = buildLookup(collective);
  const entities = new Map<string, MentionEntity>();
  return {
    text: prepareWithLookup(text, lookup, entities),
    mentions: [...entities.values()],
  };
}

export function addMentionEntities(
  activity: MessageActivityInput,
  mentions: MentionEntity[],
): void {
  if (!mentions.length) return;
  const existing = new Set<string>();
  for (const entity of activity.entities ?? []) {
    if (entity.type === 'mention') {
      existing.add(`${entity.text ?? ''}\u0000${entity.mentioned.id}`);
    }
  }
  for (const mention of mentions) {
    const key = mentionKey(mention);
    if (existing.has(key)) continue;
    existing.add(key);
    activity.addEntity(mention);
  }
}

function prepareCardNode(
  value: unknown,
  lookup: MentionLookup,
  entities: Map<string, MentionEntity>,
): void {
  if (Array.isArray(value)) {
    for (const item of value) prepareCardNode(item, lookup, entities);
    return;
  }
  if (!isRecord(value)) return;
  if (value.type === 'TextBlock' && typeof value.text === 'string') {
    value.text = prepareWithLookup(value.text, lookup, entities);
  }
  if (value.type === 'FactSet' && Array.isArray(value.facts)) {
    for (const fact of value.facts) {
      if (!isRecord(fact)) continue;
      if (typeof fact.title === 'string') {
        fact.title = prepareWithLookup(fact.title, lookup, entities);
      }
      if (typeof fact.value === 'string') {
        fact.value = prepareWithLookup(fact.value, lookup, entities);
      }
    }
  }
  for (const [key, child] of Object.entries(value)) {
    if (CARD_SCAN_SKIP.has(key)) continue;
    if (Array.isArray(child) || isRecord(child)) prepareCardNode(child, lookup, entities);
  }
}

export function prepareCard(
  card: Record<string, unknown>,
  collective: CollectiveLike,
  conversationType: ConversationType | undefined,
): Record<string, unknown> {
  if (!supportsMentions(conversationType)) return card;
  const clone = structuredClone(card);
  const lookup = buildLookup(collective);
  const entities = new Map<string, MentionEntity>();
  prepareCardNode(clone, lookup, entities);
  if (entities.size > 0) {
    const msteams = isRecord(clone.msteams) ? clone.msteams : {};
    const existing = Array.isArray(msteams.entities) ? msteams.entities : [];
    clone.msteams = { ...msteams, entities: [...existing, ...entities.values()] };
  }
  return clone;
}

function atomicSpans(
  text: string,
  collective: CollectiveLike,
): Array<{ start: number; end: number }> {
  const lookup = buildLookup(collective);
  const spans: Array<{ start: number; end: number }> = [];
  let index = 0;
  while (index < text.length) {
    const action = scanAt(text, index, lookup);
    if (!action) {
      index += 1;
      continue;
    }
    spans.push({ start: index, end: action.end });
    index = action.end;
  }
  return spans;
}

function chunkTextAtomic(
  text: string,
  limit: number,
  spans: Array<{ start: number; end: number }>,
): string[] {
  const chunks: string[] = [];
  let offset = 0;
  while (offset < text.length) {
    const base = chunkMarkdown(text.slice(offset), limit)[0];
    if (!base) break;
    let cut = offset + base.length;
    const span = spans.find((item) => item.start < cut && cut < item.end);
    if (span) cut = span.start > offset ? span.start : span.end;
    chunks.push(text.slice(offset, cut));
    offset = cut;
  }
  return chunks;
}

export function prepareChunks(
  text: string,
  maxChars: number,
  collective: CollectiveLike,
  conversationType: ConversationType | undefined,
): PreparedText[] {
  const limit = Number.isFinite(maxChars) ? Math.max(1, Math.floor(maxChars)) : 1;
  if (!supportsMentions(conversationType)) {
    return chunkMarkdown(text, maxChars).map((chunk) => ({ text: chunk, mentions: [] }));
  }
  const spans = atomicSpans(text, collective);
  const chunks = spans.length === 0
    ? chunkMarkdown(text, maxChars)
    : chunkTextAtomic(text, limit, spans);
  return chunks.map((chunk) => prepareText(chunk, collective, conversationType));
}
