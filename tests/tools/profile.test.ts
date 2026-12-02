import { describe, expect, it, vi } from 'vitest';
import { createTestHarness, parseToolResult } from '@chrischall/mcp-utils/test';
import { McpToolError } from '@chrischall/mcp-utils';
import type { ChatServiceClient } from '../../src/chatsvc.js';
import type { DirectoryPerson, SubstrateSearch } from '../../src/substrate.js';
import type { PersonPresence } from '../../src/presence.js';
import { lookupProfiles, MAX_PROFILES } from '../../src/profile.js';
import { registerProfileTools } from '../../src/tools/profile.js';
import { UNTRUSTED_CONTENT_NOTE, UNTRUSTED_DESCRIPTION_SUFFIX } from '../../src/tools/untrusted.js';
import { fakeChatsvc } from './fake-chatsvc.js';

// Invented people in an invented tenant: no real names, addresses, MRIs or tenant ids.
const oid = (n: number) => `00000000-0000-4000-8000-${String(n).padStart(12, '0')}`;
const mriOf = (n: number) => `8:orgid:${oid(n)}`;

const AVERY: DirectoryPerson = {
  mri: mriOf(1),
  name: 'Example, Avery',
  email: 'avery.example@contoso.test',
  upn: 'aexample@contoso.test',
  chatAddress: 'aexample@contoso.test',
  jobTitle: 'Staff Engineer',
  department: 'Platform',
  officeLocation: 'Building 4',
  city: 'Springfield',
  company: 'Contoso Test',
  manager: { displayName: 'Lead, Pat', email: 'pat.lead@contoso.test' },
};
const JORDAN: DirectoryPerson = { mri: mriOf(2), name: 'Sample, Jordan', email: 'jordan.sample@contoso.test', jobTitle: 'Designer' };
const RILEY: DirectoryPerson = { mri: mriOf(3), name: 'Sample, Riley', email: 'riley.sample@contoso.test', jobTitle: 'Analyst' };
/** Eighteen more, each with a distinct surname. */
const OTHERS: DirectoryPerson[] = Array.from({ length: 18 }, (_, i) => ({
  mri: mriOf(100 + i),
  name: `Tester${i}, Casey`,
  email: `casey.tester${i}@contoso.test`,
  jobTitle: 'Engineer',
}));
const PEOPLE = [AVERY, JORDAN, RILEY, ...OTHERS];

/** The card Avery's lookups must all return. */
const AVERY_CARD = {
  displayName: 'Example, Avery',
  mri: mriOf(1),
  email: 'avery.example@contoso.test',
  chatAddress: 'aexample@contoso.test',
  jobTitle: 'Staff Engineer',
  department: 'Platform',
  officeLocation: 'Building 4',
  city: 'Springfield',
  company: 'Contoso Test',
  manager: { displayName: 'Lead, Pat', email: 'pat.lead@contoso.test' },
};

/** A directory matching any person one of whose name, address or object id words contains a query word. */
function fakeDirectory(people: DirectoryPerson[] = PEOPLE, fail?: unknown) {
  const suggestPeople = vi.fn(async (text: string, _opts?: { size?: number; force?: boolean }): Promise<DirectoryPerson[]> => {
    if (fail !== undefined) throw fail;
    const words = text.toLowerCase().replace(/,/g, ' ').split(/\s+/).filter(Boolean);
    return people.filter((p) =>
      words.every((w) =>
        [p.name, p.email ?? '', p.upn ?? '', p.mri].some((f) => f.toLowerCase().replace(/,/g, ' ').split(/\s+/).some((x) => x.includes(w))),
      ),
    );
  });
  const directory: SubstrateSearch = {
    isConfigured: () => true,
    searchMessages: async () => ({ results: [], moreAvailable: false, unmapped: 0 }),
    suggestPeople,
  };
  return { directory, suggestPeople };
}

async function call(args: Record<string, unknown>, opts: { chatsvc?: ChatServiceClient; substrate?: SubstrateSearch } = {}) {
  const chatsvc = opts.chatsvc ?? fakeChatsvc();
  const substrate = opts.substrate ?? fakeDirectory().directory;
  const harness = await createTestHarness((server) => registerProfileTools(server, { chatsvc, substrate }));
  try {
    const result = await harness.callTool('teams_get_profile', args);
    return { result, data: result.isError ? undefined : (parseToolResult(result) as Record<string, unknown>) };
  } finally {
    await harness.close();
  }
}

const errorText = (result: { content?: unknown[] }): string => (result.content?.[0] as { text?: string })?.text ?? '';

type Row = { query: string; status: string; profile?: Record<string, unknown>; candidates?: Record<string, unknown>[]; hint?: string };

describe('teams_get_profile', () => {
  it.each([
    ['email', 'avery.example@contoso.test'],
    ['chat address (UPN)', 'AExample@contoso.test'],
    ['"Last, First" name', 'Example, Avery'],
    ['"First Last" name', 'Avery Example'],
    ['MRI', mriOf(1)],
  ])('finds the same person and card by %s', async (_how, person) => {
    const { data } = await call({ person });
    const [row] = data?.profiles as Row[];
    expect(row).toEqual({ query: person, status: 'found', profile: AVERY_CARD });
  });

  it('returns a bulk of 20 in order, with an ambiguous surname as its candidates — never a guess', async () => {
    const people = [...OTHERS.map((p) => p.email!), 'avery.example@contoso.test', 'Sample'];
    expect(people).toHaveLength(20);
    const { data } = await call({ person: people });
    const rows = data?.profiles as Row[];
    expect(rows.map((r) => r.query)).toEqual(people);
    expect(rows.slice(0, 19).every((r) => r.status === 'found')).toBe(true);
    expect(rows.slice(0, 18).map((r) => r.profile?.mri)).toEqual(OTHERS.map((p) => p.mri));
    expect(rows[18].profile).toEqual(AVERY_CARD);
    const sample = rows[19];
    expect(sample.status).toBe('ambiguous');
    expect(sample.profile).toBeUndefined();
    expect(sample.candidates?.map((c) => c.mri).sort()).toEqual([JORDAN.mri, RILEY.mri].sort());
    expect(sample.candidates?.[0]).toMatchObject({ displayName: expect.stringMatching(/^Sample, /), jobTitle: expect.any(String) });
    expect(sample.hint).toMatch(/email|MRI/);
  });

  it('asks the directory once per distinct person', async () => {
    const { directory, suggestPeople } = fakeDirectory();
    await call({ person: ['Example, Avery', 'example, avery', 'avery.example@contoso.test'] }, { substrate: directory });
    expect(suggestPeople).toHaveBeenCalledTimes(2);
  });

  it('says when no one matches', async () => {
    const { data } = await call({ person: ['Nobody Here', 'nobody@contoso.test'] });
    const rows = data?.profiles as Row[];
    expect(rows.map((r) => r.status)).toEqual(['not_found', 'not_found']);
    expect(rows[0].hint).toBeTruthy();
  });

  it('accepts at most 50 people', async () => {
    expect(MAX_PROFILES).toBe(50);
    const { result } = await call({ person: Array.from({ length: 51 }, (_, i) => `p${i}@contoso.test`) });
    expect(result.isError).toBe(true);
  });

  it('leaves presence out unless asked for', async () => {
    const getPresence = vi.fn();
    const { data } = await call({ person: 'Example, Avery' }, { chatsvc: fakeChatsvc([], { getPresence }) });
    expect(getPresence).not.toHaveBeenCalled();
    expect(data).not.toHaveProperty('presence');
  });

  it('with include_presence, returns last seen and local time separately from the cards, for found people only', async () => {
    const presence: PersonPresence[] = [
      { mri: AVERY.mri, availability: 'Away', lastSeen: '2026-07-01T14:30:00.000Z', timeZone: 'America/New_York', localTime: '2026-07-01T12:00:00.000-04:00' },
    ];
    const getPresence = vi.fn(async () => presence);
    const { data } = await call(
      { person: ['Example, Avery', 'Sample'], include_presence: true },
      { chatsvc: fakeChatsvc([], { getPresence }) },
    );
    expect(getPresence).toHaveBeenCalledWith([AVERY.mri]);
    expect(data?.presence).toEqual(presence);
    const [avery] = data?.profiles as Row[];
    expect(avery.profile).toEqual(AVERY_CARD);
  });

  it('reports a presence failure beside the cards instead of failing the lookup', async () => {
    const getPresence = vi.fn(async () => {
      throw new McpToolError('Teams presence returned HTTP 401.', { hint: 'not accepted' });
    });
    const { result, data } = await call(
      { person: 'Example, Avery', include_presence: true },
      { chatsvc: fakeChatsvc([], { getPresence }) },
    );
    expect(result.isError).toBeFalsy();
    expect((data?.profiles as Row[])[0].profile).toEqual(AVERY_CARD);
    expect(data?.presence_error).toMatchObject({ error: expect.stringContaining('401'), hint: 'not accepted' });
  });

  it('fails clearly, with the directory-lookup remedy, when no Substrate token has been captured', async () => {
    const { directory } = fakeDirectory(PEOPLE, new Error('Could not capture a Substrate search token within 30s.'));
    const { result } = await call({ person: 'avery.example@contoso.test' }, { substrate: directory });
    expect(result.isError).toBe(true);
    const text = errorText(result);
    expect(text).toMatch(/directory could not be searched/i);
    expect(text).toContain('Could not capture a Substrate search token');
    expect(text).toMatch(/search box/i);
  });

  it('keeps a configuration error\'s own remedy', async () => {
    const disabled = new McpToolError('Substrate search is disabled (no token source).', {
      kind: 'no_credential',
      hint: 'Unset TEAMS_DISABLE_FETCHPROXY so a Substrate token can be captured from a signed-in Teams tab.',
    });
    const { directory } = fakeDirectory(PEOPLE, disabled);
    const { result } = await call({ person: 'Example, Avery' }, { substrate: directory });
    expect(result.isError).toBe(true);
    expect(errorText(result)).toContain('TEAMS_DISABLE_FETCHPROXY');
  });

  it('wraps the result in the untrusted-content envelope and warns in the description', async () => {
    const { data } = await call({ person: 'Example, Avery' });
    expect(data?.untrusted_content).toBe(true);
    expect(data?.note).toBe(UNTRUSTED_CONTENT_NOTE);
    const harness = await createTestHarness((server) =>
      registerProfileTools(server, { chatsvc: fakeChatsvc(), substrate: fakeDirectory().directory }),
    );
    try {
      const tool = (await harness.client.listTools()).tools.find((t) => t.name === 'teams_get_profile');
      expect(tool?.description).toContain(UNTRUSTED_DESCRIPTION_SUFFIX);
      expect(tool?.annotations).toMatchObject({ readOnlyHint: true });
    } finally {
      await harness.close();
    }
  });
});

describe('lookupProfiles', () => {
  it('finds an MRI the directory cannot search by id through the name the user\'s chats know it by', async () => {
    // A directory that matches names and addresses, never object ids.
    const byName = vi.fn(async (text: string) => (text === 'Example, Avery' ? [AVERY, JORDAN] : []));
    const [row] = await lookupProfiles([AVERY.mri], { suggestPeople: byName }, { nameForMri: async () => 'Example, Avery' });
    expect(row).toMatchObject({ status: 'found', profile: { mri: AVERY.mri } });
  });

  it('takes a bare object id as the orgid MRI', async () => {
    const { directory } = fakeDirectory();
    const [row] = await lookupProfiles([oid(1)], directory);
    expect(row).toMatchObject({ status: 'found', profile: { mri: AVERY.mri } });
  });

  it('falls back to the UPN as the chat address when the directory carries no IM address', async () => {
    const { directory } = fakeDirectory([{ mri: mriOf(9), name: 'Solo, Quinn', upn: 'qsolo@contoso.test' }]);
    const [row] = await lookupProfiles(['Quinn Solo'], directory);
    expect(row).toMatchObject({ status: 'found', profile: { chatAddress: 'qsolo@contoso.test' } });
  });

  it('reports a failure after the first lookup on that person alone', async () => {
    let n = 0;
    const flaky = vi.fn(async (text: string) => {
      if (n++ === 0) return [AVERY];
      if (text.includes('jordan')) throw new McpToolError('Substrate people lookup returned HTTP 503.');
      return [];
    });
    const rows = await lookupProfiles(['avery.example@contoso.test', 'jordan.sample@contoso.test'], { suggestPeople: flaky });
    expect(rows[0].status).toBe('found');
    expect(rows[1]).toMatchObject({ status: 'error', error: expect.stringContaining('503') });
  });
});
