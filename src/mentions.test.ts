import { describe, expect, it } from 'vitest';
import { MessageActivityInput } from '@microsoft/teams.api';
import type { CollectiveLike, DirectoryParticipant } from './directory.js';
import { chunkMarkdown } from './render.js';
import {
  addMentionEntities,
  buildMentionEntity,
  escapeMentionLabel,
  prepareCard,
  prepareChunks,
  prepareText,
} from './mentions.js';

function collective(participants: DirectoryParticipant[]): CollectiveLike {
  return {
    list: () => participants,
    get: (id) => participants.find((participant) => participant.id === id),
    findByIdentity: () => undefined,
  };
}

const bob: DirectoryParticipant = {
  id: 'bob',
  name: 'Bob',
  status: 'active',
  identities: [{ connector: 'teams', externalId: 'aad-bob' }],
};
const alice: DirectoryParticipant = {
  id: 'alice',
  name: 'Alice',
  status: 'active',
  identities: [{ connector: 'teams', externalId: 'aad-alice' }],
};
const bobMention = {
  type: 'mention',
  text: '<at>Bob</at>',
  mentioned: { id: 'aad-bob', name: 'Bob', role: 'user' },
};

describe('prepareText', () => {
  it('resolves an exact participant id to a Teams mention entity', () => {
    expect(prepareText('Hi @bob!', collective([bob]), 'groupChat')).toEqual({
      text: 'Hi <at>Bob</at>!',
      mentions: [bobMention],
    });
  });

  it('resolves unique display names case-insensitively and prefers longer names', () => {
    const bobSmith: DirectoryParticipant = {
      id: 'bob-smith',
      name: 'Bob Smith',
      status: 'active',
      identities: [{ connector: 'teams', externalId: 'aad-bob-smith' }],
    };
    const robert: DirectoryParticipant = {
      id: 'robert',
      name: 'Robert',
      status: 'active',
      identities: [{ connector: 'teams', externalId: 'aad-robert' }],
    };
    expect(
      prepareText('@BOB SMITH and @robert', collective([bobSmith, robert]), 'channel'),
    ).toEqual({
      text: '<at>Bob Smith</at> and <at>Robert</at>',
      mentions: [
        {
          type: 'mention',
          text: '<at>Bob Smith</at>',
          mentioned: { id: 'aad-bob-smith', name: 'Bob Smith', role: 'user' },
        },
        {
          type: 'mention',
          text: '<at>Robert</at>',
          mentioned: { id: 'aad-robert', name: 'Robert', role: 'user' },
        },
      ],
    });
  });

  it('prefers an exact participant id when an id and display name collide', () => {
    const first: DirectoryParticipant = {
      id: 'alice',
      name: 'Alice',
      status: 'active',
      identities: [{ connector: 'teams', externalId: 'aad-id' }],
    };
    const second: DirectoryParticipant = {
      id: 'other',
      name: 'alice',
      status: 'active',
      identities: [{ connector: 'teams', externalId: 'aad-name' }],
    };
    expect(prepareText('@alice', collective([first, second]), 'groupChat')).toEqual({
      text: '<at>Alice</at>',
      mentions: [{
        type: 'mention',
        text: '<at>Alice</at>',
        mentioned: { id: 'aad-id', name: 'Alice', role: 'user' },
      }],
    });
  });

  it('leaves unknown, ambiguous, retired, and non-Teams tokens literal', () => {
    const alexA: DirectoryParticipant = {
      id: 'alex-a', name: 'Alex', status: 'active',
      identities: [{ connector: 'teams', externalId: 'aad-a' }],
    };
    const alexB: DirectoryParticipant = {
      id: 'alex-b', name: 'Alex', status: 'active',
      identities: [{ connector: 'teams', externalId: 'aad-b' }],
    };
    const retired: DirectoryParticipant = {
      id: 'old', name: 'Old', status: 'retired',
      identities: [{ connector: 'teams', externalId: 'aad-old' }],
    };
    const groupOnly: DirectoryParticipant = {
      id: 'team-eng', name: 'Engineering',
      identities: [{ connector: 'teams-group', externalId: '19:g' }],
    };
    const noTeams: DirectoryParticipant = { id: 'noteams', name: 'No Teams' };
    expect(
      prepareText(
        '@ghost @Alex @old @team-eng @noteams @bob',
        collective([alexA, alexB, retired, groupOnly, noTeams, bob]),
        'groupChat',
      ),
    ).toEqual({
      text: '@ghost @Alex @old @team-eng @noteams <at>Bob</at>',
      mentions: [bobMention],
    });
  });

  it('preserves email addresses and enforces token boundaries', () => {
    const bobby: DirectoryParticipant = {
      id: 'bobby', name: 'Bobby', status: 'active',
      identities: [{ connector: 'teams', externalId: 'aad-bobby' }],
    };
    expect(
      prepareText(
        'bob@example.com (@bob) @bobby. @bobby-suffix',
        collective([bob, bobby]),
        'groupChat',
      ),
    ).toEqual({
      text: 'bob@example.com (<at>Bob</at>) <at>Bobby</at>. @bobby-suffix',
      mentions: [
        bobMention,
        {
          type: 'mention',
          text: '<at>Bobby</at>',
          mentioned: { id: 'aad-bobby', name: 'Bobby', role: 'user' },
        },
      ],
    });
  });

  it('unescapes escaped @ without creating a mention and preserves other backslashes', () => {
    expect(prepareText('\\@bob and \\\\@bob and @bob', collective([bob]), 'groupChat')).toEqual({
      text: '@bob and \\@bob and <at>Bob</at>',
      mentions: [bobMention],
    });
  });

  it('escapes HTML metacharacters in mention labels and matches entity text', () => {
    const special: DirectoryParticipant = {
      id: 'special',
      name: 'Alice & <Bob>',
      status: 'active',
      identities: [{ connector: 'teams', externalId: 'aad-special' }],
    };
    const result = prepareText('@special', collective([special]), 'groupChat');
    expect(result.text).toBe('<at>Alice &amp; &lt;Bob&gt;</at>');
    expect(result.mentions).toEqual([{
      type: 'mention',
      text: '<at>Alice &amp; &lt;Bob&gt;</at>',
      mentioned: { id: 'aad-special', name: 'Alice & <Bob>', role: 'user' },
    }]);
    expect(escapeMentionLabel('A & <B>')).toBe('A &amp; &lt;B&gt;');
  });

  it('deduplicates repeated mentions of the same participant', () => {
    const result = prepareText('@bob @bob! @bob', collective([bob]), 'groupChat');
    expect(result.text).toBe('<at>Bob</at> <at>Bob</at>! <at>Bob</at>');
    expect(result.mentions).toEqual([bobMention]);
  });

  it('disables resolution for personal or missing conversation types and enables group/channel', () => {
    const c = collective([bob]);
    expect(prepareText('Hi @bob', c, 'personal')).toEqual({ text: 'Hi @bob', mentions: [] });
    expect(prepareText('Hi @bob', c, undefined)).toEqual({ text: 'Hi @bob', mentions: [] });
    expect(prepareText('Hi \\@bob', c, 'personal')).toEqual({ text: 'Hi \\@bob', mentions: [] });
    expect(prepareText('Hi @bob', c, 'groupChat').mentions).toHaveLength(1);
    expect(prepareText('Hi @bob', c, 'channel').mentions).toHaveLength(1);
  });
});

describe('prepareChunks', () => {
  it('keeps mention tokens atomic while chunking and scopes entities per chunk', () => {
    const bobSmith: DirectoryParticipant = {
      id: 'bob-smith', name: 'Bob Smith', status: 'active',
      identities: [{ connector: 'teams', externalId: 'aad-bob-smith' }],
    };
    expect(prepareChunks('Hi @Bob Smith', 6, collective([bobSmith]), 'groupChat')).toEqual([
      { text: 'Hi ', mentions: [] },
      {
        text: '<at>Bob Smith</at>',
        mentions: [{
          type: 'mention',
          text: '<at>Bob Smith</at>',
          mentioned: { id: 'aad-bob-smith', name: 'Bob Smith', role: 'user' },
        }],
      },
    ]);
  });

  it('preserves existing chunk boundaries when no mention tokens resolve', () => {
    const text = 'Hello world again';
    expect(prepareChunks(text, 8, collective([bob]), 'groupChat').map((chunk) => chunk.text))
      .toEqual(chunkMarkdown(text, 8));
  });
});

describe('prepareCard', () => {
  it('expands TextBlock and FactSet fields without mutating the input', () => {
    const bobSmith: DirectoryParticipant = {
      id: 'bob-smith', name: 'Bob Smith', status: 'active',
      identities: [{ connector: 'teams', externalId: 'aad-bob-smith' }],
    };
    const carol: DirectoryParticipant = {
      id: 'carol', name: 'Carol Jones', status: 'active',
      identities: [{ connector: 'teams', externalId: 'aad-carol' }],
    };
    const input: Record<string, unknown> = {
      type: 'AdaptiveCard',
      version: '1.4',
      msteams: {
        width: 'full',
        entities: [{
          type: 'mention',
          text: '<at>Existing</at>',
          mentioned: { id: 'existing', name: 'Existing' },
        }],
      },
      body: [
        { type: 'TextBlock', text: 'Hi @bob' },
        { type: 'FactSet', facts: [{ title: 'Owner', value: '@alice' }] },
        { type: 'Container', items: [{ type: 'TextBlock', text: 'CC @Carol Jones' }] },
      ],
      actions: [{ type: 'Action.Execute', title: '@bob', data: { note: '@bob' } }],
    };
    const prepared = prepareCard(input, collective([bob, alice, bobSmith, carol]), 'groupChat');
    expect(prepared).not.toBe(input);
    expect(prepared.body).toEqual([
      { type: 'TextBlock', text: 'Hi <at>Bob</at>' },
      { type: 'FactSet', facts: [{ title: 'Owner', value: '<at>Alice</at>' }] },
      { type: 'Container', items: [{ type: 'TextBlock', text: 'CC <at>Carol Jones</at>' }] },
    ]);
    expect(prepared.msteams).toEqual({
      width: 'full',
      entities: [
        {
          type: 'mention',
          text: '<at>Existing</at>',
          mentioned: { id: 'existing', name: 'Existing' },
        },
        {
          type: 'mention',
          text: '<at>Bob</at>',
          mentioned: { id: 'aad-bob', name: 'Bob', role: 'user' },
        },
        {
          type: 'mention',
          text: '<at>Alice</at>',
          mentioned: { id: 'aad-alice', name: 'Alice', role: 'user' },
        },
        {
          type: 'mention',
          text: '<at>Carol Jones</at>',
          mentioned: { id: 'aad-carol', name: 'Carol Jones', role: 'user' },
        },
      ],
    });
    expect((input.body as Array<{ text?: string }>)[0].text).toBe('Hi @bob');
    expect((input.msteams as { entities: unknown[] }).entities).toHaveLength(1);
    expect(prepared.actions).toEqual([
      { type: 'Action.Execute', title: '@bob', data: { note: '@bob' } },
    ]);
  });

  it('leaves cards unchanged for personal chats', () => {
    const card = {
      type: 'AdaptiveCard',
      version: '1.4',
      body: [{ type: 'TextBlock', text: 'Hi @bob' }],
    };
    expect(prepareCard(card, collective([bob]), 'personal')).toBe(card);
  });
});

describe('mention entities', () => {
  it('adds mention entities alongside existing activity entities and deduplicates', () => {
    const activity = new MessageActivityInput('Hi <at>Bob</at>');
    activity.addAiGenerated();
    const entity = buildMentionEntity('Bob', 'aad-bob');
    addMentionEntities(activity, [entity, entity]);
    addMentionEntities(activity, [entity]);
    expect(activity.entities).toEqual([
      expect.objectContaining({ additionalType: ['AIGeneratedContent'] }),
      entity,
    ]);
  });
});
