import { describe, expect, it, vi } from 'vitest';
import { McpToolError } from '@chrischall/mcp-utils';
import type { DirectoryPerson } from '../src/substrate.js';
import { addSenderEmails, collectSenders, MAX_SENDER_LOOKUPS, SenderEmailResolver } from '../src/sender-email.js';

// Invented people only.
const oid = (n: number) => `00000000-0000-4000-8000-${String(n).padStart(12, '0')}`;
const mriOf = (n: number) => `8:orgid:${oid(n)}`;
const AVERY: DirectoryPerson = { mri: mriOf(1), name: 'Example, Avery', email: 'avery.example@contoso.test' };
const AVERY_TWIN: DirectoryPerson = { mri: mriOf(2), name: 'Example, Avery', email: 'avery.example2@contoso.test' };
const QUINN: DirectoryPerson = { mri: mriOf(3), name: 'Solo, Quinn', upn: 'qsolo@contoso.test' };

function directory(people: DirectoryPerson[] = [AVERY, AVERY_TWIN, QUINN], fail?: unknown) {
  return {
    suggestPeople: vi.fn(async (text: string): Promise<DirectoryPerson[]> => {
      if (fail !== undefined) throw fail;
      const q = text.toLowerCase();
      return people.filter((p) => p.name.toLowerCase().includes(q) || p.mri.toLowerCase().includes(q));
    }),
  };
}

const msg = (mri: string | undefined, sender: string) => ({ id: '1', sender, ...(mri ? { senderMri: mri } : {}), fromMe: false, text: 'x' });

describe('collectSenders / addSenderEmails', () => {
  it('finds every full message, in messages and in channel threads, and sets senderEmail by MRI', () => {
    const result = {
      conversations: [
        { messages: [msg(AVERY.mri, 'Example, Avery'), msg(undefined, 'unknown')] },
        { threads: [{ root: msg(QUINN.mri, 'Solo, Quinn'), replies: [msg(AVERY.mri, 'Example, Avery')] }] },
      ],
    };
    expect(collectSenders(result)).toEqual([
      { mri: AVERY.mri, name: 'Example, Avery' },
      { mri: QUINN.mri, name: 'Solo, Quinn' },
    ]);
    addSenderEmails(result, new Map([[AVERY.mri.toLowerCase(), 'avery.example@contoso.test']]));
    const [a, none] = result.conversations[0].messages!;
    expect(a).toMatchObject({ senderEmail: 'avery.example@contoso.test' });
    expect(none).not.toHaveProperty('senderEmail');
    expect(result.conversations[1].threads![0].replies[0]).toMatchObject({ senderEmail: 'avery.example@contoso.test' });
    expect(result.conversations[1].threads![0].root).not.toHaveProperty('senderEmail');
  });
});

describe('SenderEmailResolver', () => {
  it('takes the email of the directory entry with exactly that MRI — never a namesake — and the UPN when it has no email', async () => {
    const dir = directory();
    const { emails, error } = await new SenderEmailResolver(dir).resolve([
      { mri: AVERY_TWIN.mri, name: 'Example, Avery' },
      { mri: QUINN.mri, name: 'Solo, Quinn' },
    ]);
    expect(error).toBeUndefined();
    expect(emails.get(AVERY_TWIN.mri.toLowerCase())).toBe('avery.example2@contoso.test');
    expect(emails.get(QUINN.mri.toLowerCase())).toBe('qsolo@contoso.test');
  });

  it('asks once per sender and caches across calls, misses included', async () => {
    const dir = directory();
    const r = new SenderEmailResolver(dir);
    const senders = [
      { mri: AVERY.mri, name: 'Example, Avery' },
      { mri: mriOf(99), name: 'Gone, Former' },
    ];
    await r.resolve(senders);
    const calls = dir.suggestPeople.mock.calls.length;
    const again = await r.resolve(senders);
    expect(dir.suggestPeople.mock.calls.length).toBe(calls);
    expect(again.emails.get(AVERY.mri.toLowerCase())).toBe('avery.example@contoso.test');
    expect(again.emails.has(mriOf(99))).toBe(false);
  });

  it('forgets entries after the TTL', async () => {
    let now = 0;
    const dir = directory();
    const r = new SenderEmailResolver(dir, { ttlMs: 1000, now: () => now });
    await r.resolve([{ mri: AVERY.mri, name: 'Example, Avery' }]);
    now = 2000;
    await r.resolve([{ mri: AVERY.mri, name: 'Example, Avery' }]);
    expect(dir.suggestPeople).toHaveBeenCalledTimes(2);
  });

  it('searches by the object id when the sender has no display name, and skips bots', async () => {
    const dir = directory();
    const { emails } = await new SenderEmailResolver(dir).resolve([
      { mri: QUINN.mri, name: QUINN.mri },
      { mri: '28:bot-id', name: 'A Bot' },
    ]);
    expect(dir.suggestPeople.mock.calls.map(([t]) => t)).toEqual([oid(3)]);
    expect(emails.get(QUINN.mri.toLowerCase())).toBe('qsolo@contoso.test');
  });

  it('reports a directory failure once, resolves nothing and caches nothing', async () => {
    const fail = new McpToolError('Substrate search is disabled (no token source).', { hint: 'Unset TEAMS_DISABLE_FETCHPROXY.' });
    const dir = directory([AVERY], fail);
    const r = new SenderEmailResolver(dir);
    const out = await r.resolve([{ mri: AVERY.mri, name: 'Example, Avery' }]);
    expect(out.emails.size).toBe(0);
    expect(out.error).toMatchObject({ error: expect.stringContaining('disabled'), hint: 'Unset TEAMS_DISABLE_FETCHPROXY.' });
    await r.resolve([{ mri: AVERY.mri, name: 'Example, Avery' }]);
    expect(dir.suggestPeople).toHaveBeenCalledTimes(2);
  });

  it(`looks up at most ${MAX_SENDER_LOOKUPS} new senders per call and counts the rest`, async () => {
    const dir = directory([]);
    const many = Array.from({ length: MAX_SENDER_LOOKUPS + 5 }, (_, i) => ({ mri: mriOf(1000 + i), name: `P${i}` }));
    const { unresolved } = await new SenderEmailResolver(dir).resolve(many);
    expect(dir.suggestPeople).toHaveBeenCalledTimes(MAX_SENDER_LOOKUPS);
    expect(unresolved).toBe(5);
  });
});
