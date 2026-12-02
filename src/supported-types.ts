import type { ResolvedOptions } from './options.js';

export function unsupportedChatText(
  options: Pick<ResolvedOptions, 'groupChats' | 'channels'>,
): string {
  if (options.groupChats && options.channels) {
    return 'Only personal chats, group chats, and channels are supported.';
  }
  if (options.groupChats) return 'Only personal chats and group chats are supported.';
  if (options.channels) return 'Only personal chats and channels are supported.';
  return 'Only personal chats are supported.';
}
