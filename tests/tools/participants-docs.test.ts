import { describe, expect, it } from 'vitest';
import { readFileSync } from 'node:fs';
import { GROUP_TITLE_DESCRIPTION } from '../../src/tools/listing.js';

/**
 * Auto-review #165: since #164, participants come from the chat's member list
 * (every named member, sorted by name) — not "every recent sender, in that
 * order". The title text and README must not still promise the old contract.
 */
describe('participants wording after #164', () => {
  it('the untitled-chat title description no longer says participants are the recent senders in order', () => {
    expect(GROUP_TITLE_DESCRIPTION).not.toMatch(/in that order|in the same order/);
    expect(GROUP_TITLE_DESCRIPTION).toMatch(/member list/);
  });

  it('the README no longer says participants are the recent senders in order', () => {
    const readme = readFileSync(new URL('../../README.md', import.meta.url), 'utf8');
    expect(readme).not.toMatch(/every recent sender in\s+`participants` in the same order/);
  });
});
