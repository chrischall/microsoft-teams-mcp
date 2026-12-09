/**
 * Profile-card lookup for `teams_get_profile`: who a person is — name, MRI,
 * email, chat address, job title, department, office, city, company and
 * manager — as the Teams profile card shows it.
 *
 * Source: the Substrate people suggestions the Teams search box (and the
 * group-chat member tools, `tools/people.ts`) already use, through the token
 * `substrate-auth.ts` already captures — no new token and no new bridge scope.
 * Teams' own card reads its extended fields (manager, city, LinkedIn) from
 * the Loki/Delve profile service, which needs a token for another audience on
 * another host (`*.loki.delve.office.com`) and so a new capture declaration
 * and a bridge re-pair; this lookup deliberately stays on the existing token
 * and reads what the suggestion carries. Fields it does not carry are simply
 * absent (see `substrate.ts`: `OfficeLocation` and `ImAddress` were in the
 * live sample; `CompanyName`, `City` and `Manager` are read when present).
 *
 * A person is matched, never guessed:
 *   - an MRI (`8:orgid:<oid>`) or bare oid — the suggestion with that MRI, the
 *     directory asked by the oid, then (if that finds no one) by the name the
 *     user's chats know them by;
 *   - an address (has an `@`) — the suggestion whose email, UPN or chat
 *     address equals it, ignoring case;
 *   - a name — the one suggestion whose name equals it ("Last, First" and
 *     "First Last" compare equal), or the only suggestion when the name is a
 *     run of its whole words. Several, or several near matches, come back as
 *     candidates.
 */
import { mapWithConcurrency, McpToolError, messageOf } from '@chrischall/mcp-utils';
import type { DirectoryPerson, SubstrateSearch } from './substrate.js';
import { normaliseName, personMri } from './tools/people.js';

/** People one call may look up. */
export const MAX_PROFILES = 50;

/** Candidates an ambiguous lookup lists. */
const MAX_CANDIDATES = 10;

/** Suggestions asked for: enough to see that a surname is shared. */
const SUGGESTIONS = 25;

/** Directory lookups run at once after the first. */
const LOOKUP_CONCURRENCY = 4;

/** One person's card. Every field but the name and MRI is best-effort: absent when the directory does not say. */
export interface ProfileCard {
  displayName: string;
  mri: string;
  email?: string;
  /** The Teams chat (IM/SIP) address; the UPN when the directory gives no IM address. */
  chatAddress?: string;
  jobTitle?: string;
  department?: string;
  officeLocation?: string;
  city?: string;
  company?: string;
  manager?: { displayName?: string; email?: string };
}

export type ProfileResult =
  | { query: string; status: 'found'; profile: ProfileCard }
  | { query: string; status: 'ambiguous'; candidates: ProfileCard[]; hint: string }
  | { query: string; status: 'not_found'; hint: string }
  | { query: string; status: 'error'; error: string; hint?: string };

export interface LookupOptions {
  /** The name the user's chats know `mri` by, when the directory cannot be searched by id. */
  nameForMri?: (mri: string) => Promise<string | undefined>;
  /**
   * Force a fresh token capture on the first query (default true: a user's
   * explicit lookup should retry after they run a Teams search). Background
   * naming passes false, so it respects the capture cooldown and fails fast.
   */
  force?: boolean;
}

type Directory = Pick<SubstrateSearch, 'suggestPeople'>;

export function cardOf(p: DirectoryPerson): ProfileCard {
  const chatAddress = p.chatAddress ?? p.upn;
  return {
    displayName: p.name,
    mri: p.mri,
    ...(p.email !== undefined ? { email: p.email } : {}),
    ...(chatAddress !== undefined ? { chatAddress } : {}),
    ...(p.jobTitle !== undefined ? { jobTitle: p.jobTitle } : {}),
    ...(p.department !== undefined ? { department: p.department } : {}),
    ...(p.officeLocation !== undefined ? { officeLocation: p.officeLocation } : {}),
    ...(p.city !== undefined ? { city: p.city } : {}),
    ...(p.company !== undefined ? { company: p.company } : {}),
    ...(p.manager !== undefined ? { manager: p.manager } : {}),
  };
}

type Kind = 'mri' | 'address' | 'name';

function kindOf(query: string): { kind: Kind; mri?: string } {
  const mri = personMri(query);
  if (mri !== undefined) return { kind: 'mri', mri };
  if (/^[^@\s]+@[^@\s]+$/.test(query.trim())) return { kind: 'address' };
  return { kind: 'name' };
}

/** The key two queries share when they must mean the same person. */
function keyOf(query: string): string {
  const { kind, mri } = kindOf(query);
  if (kind === 'mri') return `mri:${mri!.toLowerCase()}`;
  if (kind === 'address') return `@${query.trim().toLowerCase()}`;
  return `name:${normaliseName(query)}`;
}

const PASS_ADDRESS = 'Pass their email address or MRI (8:orgid:…) to pick one.';

function ambiguous(query: string, people: readonly DirectoryPerson[]): ProfileResult {
  return { query, status: 'ambiguous', candidates: people.slice(0, MAX_CANDIDATES).map(cardOf), hint: PASS_ADDRESS };
}

function found(query: string, p: DirectoryPerson): ProfileResult {
  return { query, status: 'found', profile: cardOf(p) };
}

function byAddress(query: string, people: readonly DirectoryPerson[]): ProfileResult {
  const want = query.trim().toLowerCase();
  const hits = people.filter((p) => [p.email, p.upn, p.chatAddress].some((a) => a?.toLowerCase() === want));
  if (hits.length === 1) return found(query, hits[0]);
  if (hits.length > 1) return ambiguous(query, hits);
  return {
    query,
    status: 'not_found',
    hint:
      "No one in your organisation's directory has that address. Check it, or pass the person's name or MRI " +
      '(only people in your organisation, not distribution lists or personal contacts, are found).',
  };
}

function byName(query: string, people: readonly DirectoryPerson[]): ProfileResult {
  const q = normaliseName(query);
  const exact = people.filter((p) => normaliseName(p.name) === q);
  if (exact.length === 1) return found(query, exact[0]);
  if (exact.length > 1) return ambiguous(query, exact);
  if (people.length === 1 && ` ${normaliseName(people[0].name)} `.includes(` ${q} `)) return found(query, people[0]);
  if (people.length > 0) return ambiguous(query, people);
  return {
    query,
    status: 'not_found',
    hint: "No one in your organisation's directory is called that. Try their surname alone, or their email address.",
  };
}

function withMri(people: readonly DirectoryPerson[], mri: string): DirectoryPerson | undefined {
  const want = mri.toLowerCase();
  return people.find((p) => p.mri.toLowerCase() === want);
}

async function byMri(query: string, mri: string, ask: (text: string) => Promise<DirectoryPerson[]>, opts: LookupOptions): Promise<ProfileResult> {
  const id = mri.replace(/^8:orgid:/i, '');
  const direct = withMri(await ask(id), mri);
  if (direct !== undefined) return found(query, direct);
  const name = await opts.nameForMri?.(mri);
  if (name !== undefined && name.trim() !== '') {
    const viaName = withMri(await ask(name), mri);
    if (viaName !== undefined) return found(query, viaName);
  }
  return {
    query,
    status: 'not_found',
    hint: "No directory entry with that MRI was found. Pass the person's email address or name instead.",
  };
}

/**
 * A failed directory as the lookup's failure: its message and kind kept, its
 * own remedy if it has one, else how to let this server capture the token —
 * as the group-chat member tools word it.
 */
export function directoryFailed(err: unknown): McpToolError {
  const message = messageOf(err);
  const own = err instanceof McpToolError ? err.hint : undefined;
  return new McpToolError(`Could not look up profiles because the directory could not be searched: ${message}`, {
    hint:
      own ??
      'Run any search in the Teams search box of a signed-in Teams tab while retrying (that is what lets this ' +
        'server capture the token it searches the directory with).',
    ...(err instanceof McpToolError && err.kind !== undefined ? { kind: err.kind } : {}),
    cause: err,
  });
}

/**
 * Each query's result, in order. The directory is asked once per distinct
 * person: the first alone and forced (so a retry after running a Teams search
 * really re-captures), and if THAT fails the whole lookup fails with
 * {@link directoryFailed}; the rest a few at a time, a failure then reported
 * on that person alone.
 */
export async function lookupProfiles(queries: readonly string[], directory: Directory, opts: LookupOptions = {}): Promise<ProfileResult[]> {
  const distinct = [...new Map(queries.map((q) => [keyOf(q), q])).entries()];
  const results = new Map<string, ProfileResult>();

  const one = async (query: string, force: boolean): Promise<ProfileResult> => {
    const ask = (text: string) => directory.suggestPeople(text, { size: SUGGESTIONS, force });
    const { kind, mri } = kindOf(query);
    if (kind === 'mri') return byMri(query, mri!, ask, opts);
    const people = await ask(query.trim());
    return kind === 'address' ? byAddress(query, people) : byName(query, people);
  };

  const [first, ...rest] = distinct;
  if (first !== undefined) {
    try {
      results.set(first[0], await one(first[1], opts.force !== false));
    } catch (err) {
      throw directoryFailed(err);
    }
  }
  await mapWithConcurrency(rest, LOOKUP_CONCURRENCY, async ([key, query]) => {
    try {
      results.set(key, await one(query, false));
    } catch (err) {
      const e = directoryFailed(err);
      results.set(key, { query, status: 'error', error: e.message, ...(e.hint !== undefined ? { hint: e.hint } : {}) });
    }
  });

  return queries.map((query) => ({ ...results.get(keyOf(query))!, query }));
}
