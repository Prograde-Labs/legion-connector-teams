import { describe, expect, it } from 'vitest';
import { resolveReplyHint } from './reply-hint.js';

describe('resolveReplyHint', () => {
  it('expands the bot placeholder', () => {
    expect(resolveReplyHint('Reply with @{bot} to continue this thread.', 'Legion'))
      .toBe('Reply with @Legion to continue this thread.');
  });

  it('keeps a template without the placeholder', () => {
    expect(resolveReplyHint('Reply in this thread.', 'Legion')).toBe('Reply in this thread.');
  });

  it('disables the hint with null', () => {
    expect(resolveReplyHint(null, 'Legion')).toBeUndefined();
  });

  it('treats a blank template as disabled', () => {
    expect(resolveReplyHint('   ', 'Legion')).toBeUndefined();
  });
});
