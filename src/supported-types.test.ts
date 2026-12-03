import { describe, expect, it } from 'vitest';
import { unsupportedChatText } from './supported-types.js';

describe('unsupportedChatText', () => {
  it.each([
    [{ groupChats: true, channels: true }, 'Only personal chats, group chats, and channels are supported.'],
    [{ groupChats: true, channels: false }, 'Only personal chats and group chats are supported.'],
    [{ groupChats: false, channels: true }, 'Only personal chats and channels are supported.'],
    [{ groupChats: false, channels: false }, 'Only personal chats are supported.'],
  ] as const)('chooses the enabled-types message for %j', (options, expected) => {
    expect(unsupportedChatText(options)).toBe(expected);
  });
});
