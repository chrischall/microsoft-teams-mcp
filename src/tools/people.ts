/**
 * People by name, for the tools that act on someone: a group chat's members
 * (`teams_add_chat_members`, `teams_remove_chat_members`,
 * `teams_create_group_chat`) and a message's
 * @mentions (`teams_send_message`).
 *
 * A person is, in this order:
 *   - an MRI (`8:orgid:<oid>`) or a bare oid — taken as is (source `id`);
 *   - an email address (has an `@`) — looked up in the directory (Substrate's
 *     people suggestions, `substrate.ts`), and taken only when exactly one
 *     person there has that email or UPN, ignoring case;
 *   - a display name — matched first among the people this MCP can already
 *     see (source `chat`): the other person of each 1:1 chat (named as
 *     `tools/titles.ts` names that 1:1) and the recent senders of the chat
 *     being changed; exact (as {@link normaliseName} compares), else
 *     substring; several is refused. ONLY when that finds no one is the
 *     directory asked (source `directory`), and a suggestion is taken only
 *     when it is (a) the one suggestion whose normalised name equals the
 *     query's, or (b) the ONLY suggestion and the normalised query is a run of
 *     whole words of its normalised name ("solomon" or "gary" for "Solomon,
 *     Gary", never "sol"). Anything else is refused, listing the suggestions.
 *
 * A name is never guessed: ambiguous or unknown is an error. The chat
 * service's own user-search endpoints answer 401 with the chat-service token
 * (live, 2026-11-09), so the directory is reached through Substrate with the
 * token search already captures.
 */
import { McpToolError } from '@chrischall/mcp-utils';
import { captureFailure } from '../capture-feedback.js';
import type { ChatServiceClient } from '../chatsvc.js';
import type { DirectoryPerson, SubstrateSearch } from '../substrate.js';
import { isUserMessage, oneOnOnePeerMri, senderMri, summariseAll } from '../model.js';
import { enrichTitles } from './titles.js';
import { THIRD_PARTY_NAMES_NOTE } from './untrusted.js';

/** An MRI such as `8:orgid:<oid>` (a person) or `28:<id>` (a bot). */
export const MRI = /^\d+:\S+$/;

/** A bare Entra object id. */
const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

/** Recent messages scanned for senders. */
const RECENT_MESSAGES = 200;

/** Candidates an error lists. */
const MAX_CANDIDATES = 10;

export interface KnownPerson {
  mri: string;
  name: string;
}

/**
 * Where a person was found: taken as the MRI / object id given (`id`), from
 * the user's chats (`chat`), from the ids the caller supplied (`caller`, the
 * resolver hook — e.g. looked up in the Outlook MCP's people list), or from
 * the directory (`directory`).
 */
export type PersonSource = 'id' | 'chat' | 'caller' | 'directory';

/**
 * The resolver hook: ids the caller already looked up elsewhere, keyed by the
 * people entry they are for (matched trimmed, ignoring case) → an MRI or a bare
 * Entra object id.
 */
export type CallerIds = Readonly<Record<string, string>>;

export interface ResolvedPerson {
  /** What the caller passed. */
  person: string;
  mri: string;
  /** A known display name, when there is one. */
  name?: string;
  source: PersonSource;
  /** A directory person's email (or UPN), so the user can see exactly who it is. */
  email?: string;
}

/** What resolution needs of the directory. */
export type PeopleDirectory = Pick<SubstrateSearch, 'suggestPeople'>;

/** The MRI an input names directly — an MRI as is, a bare GUID as `8:orgid:<guid>` — else `undefined` (a name). */
export function personMri(input: string): string | undefined {
  const s = input.trim();
  if (MRI.test(s)) return s;
  if (GUID.test(s)) return `8:orgid:${s.toLowerCase()}`;
  return undefined;
}

/**
 * A name for comparing: lower-cased, spacing collapsed, and a "Last, First"
 * display name (common in Teams) turned round to "first last".
 */
export function normaliseName(name: string): string {
  const s = name.trim().toLowerCase().replace(/\s+/g, ' ');
  const m = /^([^,]+),\s*([^,]+)$/.exec(s);
  return m ? `${m[2].trim()} ${m[1].trim()}` : s;
}

/** Who has written in the conversation lately, by MRI → display name. */
export async function recentSenders(chatsvc: ChatServiceClient, conversationId: string): Promise<Map<string, string>> {
  const out = new Map<string, string>();
  for (const m of await chatsvc.getMessages(conversationId, { max: RECENT_MESSAGES })) {
    const mri = senderMri(m.from);
    const name = m.imdisplayname?.trim();
    if (isUserMessage(m) && mri !== undefined && name && !out.has(mri)) out.set(mri, name);
  }
  return out;
}

/**
 * Everyone this MCP can put a name to for `conversationId`: the other person
 * of every 1:1 the user has (as that 1:1 is titled), then the chat's recent
 * senders. With no `conversationId` (a chat not yet made), the 1:1 people
 * only. One entry per MRI (ignoring case), the 1:1 name winning. Never
 * throws — a failed read just knows fewer people.
 */
export async function knownPeople(chatsvc: ChatServiceClient, me: string, conversationId?: string): Promise<KnownPerson[]> {
  const byMri = new Map<string, KnownPerson>();
  const add = (mri: string, name: string) => {
    const key = mri.toLowerCase();
    if (name.trim() && !byMri.has(key)) byMri.set(key, { mri, name: name.trim() });
  };
  try {
    const raw = await chatsvc.listConversations();
    const oneOnOnes = summariseAll(raw, me).filter((s) => s.kind === 'oneOnOne');
    for (const s of await enrichTitles(chatsvc, raw, me, oneOnOnes)) {
      const peer = oneOnOnePeerMri(s.id, me);
      const name = s.participants?.[0];
      if (peer !== undefined && name !== undefined) add(peer, name);
    }
  } catch {
    // No 1:1 names; the chat's own senders may still do.
  }
  if (conversationId === undefined) return [...byMri.values()];
  try {
    for (const [mri, name] of await recentSenders(chatsvc, conversationId)) add(mri, name);
  } catch {
    // Fewer names, not a failure.
  }
  return [...byMri.values()];
}

/** The known name of `mri`, if any. */
export function knownName(mri: string, known: readonly KnownPerson[]): string | undefined {
  const key = mri.toLowerCase();
  return known.find((k) => k.mri.toLowerCase() === key)?.name;
}

/** An email address, as opposed to a name. */
function isEmail(input: string): boolean {
  return /^[^@\s]+@[^@\s]+$/.test(input.trim());
}

/** Candidates, JSON-quoted (they are other people's display names), with email when known and MRI. */
function candidateList(people: readonly { name: string; mri: string; email?: string; upn?: string }[]): string {
  return people
    .slice(0, MAX_CANDIDATES)
    .map((k) => {
      const email = k.email ?? k.upn;
      return `${JSON.stringify(k.name)}${email !== undefined ? ` <${email}>` : ''} (${k.mri})`;
    })
    .join('; ');
}

/**
 * Why one person did not resolve, as a stable code:
 * - `person_ambiguous` — several people match;
 * - `person_not_found` — no one matches (in chats, the caller's ids, or the directory);
 * - `person_conflict` — the caller's id names someone other than the chat match;
 * - `caller_id_invalid` — the caller's id is not an MRI or an Entra object id;
 * - `directory_unavailable` — the directory could not be searched (its token could not be captured, …);
 * - `person_not_checked` — not looked up, because another person already failed.
 */
export type PersonErrorCode =
  | 'person_ambiguous'
  | 'person_not_found'
  | 'person_conflict'
  | 'caller_id_invalid'
  | 'directory_unavailable'
  | 'person_not_checked';

/** A refusal for one person, with its code. */
class PersonError extends McpToolError {
  constructor(
    readonly code: PersonErrorCode,
    message: string,
    opts: ConstructorParameters<typeof McpToolError>[1] = {},
  ) {
    super(message, opts);
  }
}

/** The local match for a name: one person, none (`undefined`), or a refusal when several match. */
function matchKnown(person: string, known: readonly KnownPerson[]): KnownPerson | undefined {
  const q = normaliseName(person);
  const raw = person.trim().toLowerCase();
  const exact = known.filter((k) => normaliseName(k.name) === q);
  const found =
    exact.length > 0
      ? exact
      : known.filter((k) => normaliseName(k.name).includes(q) || k.name.toLowerCase().includes(raw));
  if (found.length === 1) return found[0];
  if (found.length > 1) {
    throw new PersonError(
      'person_ambiguous',
      `"${person}" matches ${found.length} people: ${candidateList(found)}. ${THIRD_PARTY_NAMES_NOTE}`,
      { hint: 'Pass the MRI (8:orgid:…) of the one you mean, or map this entry to it in ids.' },
    );
  }
  return undefined;
}

const PASS_ID =
  "Pass the person's Entra object id or MRI (8:orgid:…) instead — e.g. from the Outlook MCP's people list — " +
  'in people, or map this entry to it in ids.';

/**
 * A directory failure as the refusal for `person`. A capture failure (anything
 * not already an `McpToolError`) names its step, how long it waited and its
 * `token_<step>` code (`capture-feedback.ts`); its hint says to search WHILE the
 * retry waits. An `McpToolError` (a disabled bridge, an HTTP error) keeps its
 * own message, kind and remedy.
 */
function directoryFailed(person: string, err: unknown, email: boolean): PersonError {
  const own = err instanceof McpToolError ? err : captureFailure(err, 'search the directory', 'substrate');
  const lead = email ? `Could not look up "${person}" because` : `No one in your chats is called "${person}", and`;
  return new PersonError('directory_unavailable', `${lead} the directory could not be searched: ${own.message}`, {
    hint: `${own.hint ?? ''} ${PASS_ID}`.trim(),
    ...(own.kind !== undefined ? { kind: own.kind } : {}),
    cause: err,
  });
}

function fromDirectory(person: string, p: DirectoryPerson): ResolvedPerson {
  const email = p.email ?? p.upn;
  return { person, mri: p.mri, name: p.name, source: 'directory', ...(email !== undefined ? { email } : {}) };
}

/** The one directory person an email names: their email or UPN equal to it, ignoring case. */
function pickByEmail(person: string, found: readonly DirectoryPerson[]): ResolvedPerson {
  const want = person.trim().toLowerCase();
  const hits = found.filter((p) => p.email?.toLowerCase() === want || p.upn?.toLowerCase() === want);
  if (hits.length === 1) return fromDirectory(person, hits[0]);
  if (hits.length > 1) {
    throw new PersonError(
      'person_ambiguous',
      `"${person}" is the address of ${hits.length} people in the directory: ${candidateList(hits)}. ${THIRD_PARTY_NAMES_NOTE}`,
      { hint: 'Pass the MRI (8:orgid:…) of the one you mean.' },
    );
  }
  throw new PersonError('person_not_found', `No one in your organisation's directory has the address "${person}".`, {
    hint:
      "Check the address, or pass the person's name or MRI (8:orgid:…) instead. Only people in your " +
      'organisation (not distribution lists or personal contacts) are found there.',
  });
}

/**
 * The one directory person a name means — see the module comment for the
 * rule: a unique exact normalised match, or the only suggestion when the
 * query is a run of whole words of its name. Otherwise refused.
 */
function pickByName(person: string, found: readonly DirectoryPerson[]): ResolvedPerson {
  const q = normaliseName(person);
  const exact = found.filter((p) => normaliseName(p.name) === q);
  if (exact.length === 1) return fromDirectory(person, exact[0]);
  if (exact.length > 1) {
    throw new PersonError(
      'person_ambiguous',
      `"${person}" matches ${exact.length} people in the directory: ${candidateList(exact)}. ${THIRD_PARTY_NAMES_NOTE}`,
      { hint: 'Pass the email address or MRI (8:orgid:…) of the one you mean.' },
    );
  }
  if (found.length === 1 && ` ${normaliseName(found[0].name)} `.includes(` ${q} `)) return fromDirectory(person, found[0]);
  if (found.length > 0) {
    throw new PersonError(
      'person_ambiguous',
      `No one in your chats is called "${person}", and no one in the directory is called exactly that; it ` +
        `suggested: ${candidateList(found)}. ${THIRD_PARTY_NAMES_NOTE}`,
      { hint: 'If one of them is who you mean, pass their email address or MRI (8:orgid:…).' },
    );
  }
  throw new PersonError('person_not_found', `No one in your chats or your organisation's directory is called "${person}".`, {
    hint:
      `${PASS_ID} A name is matched among the other person of each of your 1:1 chats and (for an existing chat) ` +
      "its recent senders, then the ids you pass, then searched in your organisation's directory.",
  });
}

/** The caller's id for `person`, as an MRI; `undefined` when there is none. Refuses one that is not an id. */
function callerId(person: string, ids: CallerIds): string | undefined {
  const want = person.trim().toLowerCase();
  const entry = Object.entries(ids).find(([k]) => k.trim().toLowerCase() === want);
  if (entry === undefined) return undefined;
  const mri = personMri(entry[1]);
  if (mri === undefined) {
    throw new PersonError(
      'caller_id_invalid',
      `The id given for "${person}" in ids (${JSON.stringify(entry[1])}) is not an MRI (8:orgid:…) or an Entra object id.`,
      { hint: 'Map each entry to an MRI or a bare Entra object id (a GUID).' },
    );
  }
  return mri;
}

/** How a resolved person reads in a partial-failure error. */
function resolvedLine(r: ResolvedPerson): string {
  return `${JSON.stringify(r.name ?? r.person)} (${r.mri}, from ${r.source === 'id' ? 'the id given' : r.source === 'caller' ? 'your ids' : r.source === 'chat' ? 'your chats' : 'the directory'})`;
}

/** Every failure, and who did resolve, as the one refusal the call throws. */
function unresolved(failures: readonly { person: string; error: PersonError }[], resolved: readonly ResolvedPerson[], total: number): McpToolError {
  const named = resolved.some((r) => r.name !== undefined);
  const ok =
    resolved.length > 0
      ? ` Resolved: ${resolved.map(resolvedLine).join('; ')}.${named && !failures.some((f) => f.error.message.includes(THIRD_PARTY_NAMES_NOTE)) ? ` ${THIRD_PARTY_NAMES_NOTE}` : ''}`
      : '';
  // The remedy comes from a real failure, never from someone merely not checked.
  const first = (failures.find((f) => f.error.code !== 'person_not_checked') ?? failures[0]).error;
  if (failures.length === 1) {
    return new McpToolError(`${first.message}${ok} (error code: ${first.code})`, {
      ...(first.hint !== undefined ? { hint: first.hint } : {}),
      ...(first.kind !== undefined ? { kind: first.kind } : {}),
      cause: first,
    });
  }
  const each = failures.map((f) => `"${f.person}" [${f.error.code}]: ${f.error.message}`).join(' ');
  return new McpToolError(`Could not resolve ${failures.length} of ${total} people. ${each}${ok} (error code: people_unresolved)`, {
    ...(first.hint !== undefined ? { hint: first.hint } : {}),
    ...(first.kind !== undefined ? { kind: first.kind } : {}),
    cause: first,
  });
}

/**
 * Each requested person's MRI (and name, source and — from the directory —
 * email). In order, for each input:
 *   (a) an MRI or a bare Entra object id — taken as given;
 *   (b) a name — matched among the people in the user's chats;
 *   (c) the caller's `ids` (the resolver hook) for that entry — also for an
 *       email; one that names someone other than the chat match is refused;
 *   (d) the directory (Substrate), last — the one step that needs a token
 *       captured from the browser.
 * Nothing is guessed. Every person resolves or the call throws ONE error that
 * names each failure (with its code) and lists who did resolve. The directory
 * is asked once per distinct input (`force`, so a retry really re-captures),
 * not at all when someone already failed locally, and not again after its
 * token could not be captured — one wait, not one per person.
 */
export async function resolvePeople(
  inputs: readonly string[],
  known: readonly KnownPerson[],
  directory: PeopleDirectory,
  ids: CallerIds = {},
): Promise<ResolvedPerson[]> {
  type Pending = { person: string; email: boolean };
  type Failed = { person: string; error: PersonError };
  const slots: (ResolvedPerson | Pending | Failed)[] = inputs.map((person) => {
    try {
      const direct = personMri(person);
      if (direct !== undefined) {
        const name = knownName(direct, known);
        return { person, mri: direct, ...(name !== undefined ? { name } : {}), source: 'id' as const };
      }
      const given = callerId(person, ids);
      const asCaller = (mri: string): ResolvedPerson => {
        const name = knownName(mri, known);
        return { person, mri, ...(name !== undefined ? { name } : {}), source: 'caller' };
      };
      if (isEmail(person)) return given !== undefined ? asCaller(given) : { person, email: true };
      let k: KnownPerson | undefined;
      try {
        k = matchKnown(person, known);
      } catch (err) {
        // Several in the chats: the caller's id is what tells them apart.
        if (given !== undefined) return asCaller(given);
        throw err;
      }
      if (k !== undefined) {
        if (given !== undefined && given.toLowerCase() !== k.mri.toLowerCase()) {
          throw new PersonError(
            'person_conflict',
            `"${person}" is ${JSON.stringify(k.name)} (${k.mri}) in your chats, but ids maps it to ${given}. ${THIRD_PARTY_NAMES_NOTE}`,
            { hint: 'Pass the MRI of the one you mean in people, or fix the entry in ids.' },
          );
        }
        return { person, mri: k.mri, name: k.name, source: 'chat' as const };
      }
      return given !== undefined ? asCaller(given) : { person, email: false };
    } catch (err) {
      if (err instanceof PersonError) return { person, error: err };
      throw err;
    }
  });

  const isFailed = (r: ResolvedPerson | Pending | Failed): r is Failed => 'error' in r;
  const isResolved = (r: ResolvedPerson | Pending | Failed): r is ResolvedPerson => 'mri' in r;
  let directoryDown: PersonError | undefined;
  const asked = new Map<string, DirectoryPerson[]>();
  const anyLocalFailure = slots.some(isFailed);

  for (let i = 0; i < slots.length; i++) {
    const r = slots[i];
    if (isFailed(r) || isResolved(r)) continue;
    if (anyLocalFailure) {
      slots[i] = {
        person: r.person,
        error: new PersonError('person_not_checked', `"${r.person}" was not looked up in the directory, because someone else already failed.`),
      };
      continue;
    }
    if (directoryDown !== undefined) {
      slots[i] = { person: r.person, error: directoryFailed(r.person, directoryDown.cause, r.email) };
      continue;
    }
    const text = r.person.trim();
    const key = r.email ? `@${text.toLowerCase()}` : normaliseName(text);
    let found = asked.get(key);
    if (found === undefined) {
      try {
        found = await directory.suggestPeople(text, { force: true });
      } catch (err) {
        directoryDown = directoryFailed(r.person, err, r.email);
        slots[i] = { person: r.person, error: directoryDown };
        continue;
      }
      asked.set(key, found);
    }
    try {
      slots[i] = r.email ? pickByEmail(r.person, found) : pickByName(r.person, found);
    } catch (err) {
      if (!(err instanceof PersonError)) throw err;
      slots[i] = { person: r.person, error: err };
    }
  }

  const failures = slots.filter(isFailed);
  const resolved = slots.filter(isResolved);
  if (failures.length > 0) throw unresolved(failures, resolved, inputs.length);
  return resolved;
}
