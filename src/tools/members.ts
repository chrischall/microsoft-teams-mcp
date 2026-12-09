/**
 * Who is in a chat, from the chat's own member list — the thread read
 * (`GET /threads/{id}`, `chatsvc.getThread`) that `teams_add_chat_members`,
 * `teams_remove_chat_members` and the send preview's mention check use — and
 * not from its title.
 *
 * Before this, `participants` existed only for chats with NO topic: an
 * untitled group chat's title is built from its recent senders
 * (`titles.ts`), and those senders were its participants. A chat with a
 * custom topic ("Data Migration Utility") or a meeting chat had no
 * participants key at all, and nothing said why (live, 2026-12-04).
 *
 * The member list is MRIs and roles only — no names — so names come from what
 * this MCP already sees: the chat's recent senders, the other person of each
 * 1:1 in the listing, and the last sender of every listed conversation. A
 * member none of those names is counted (`participants_unnamed`), never
 * guessed; `teams_get_chat_members` with `resolve_names` asks the directory.
 *
 * Where members cannot be read the result says so — `participants_available:
 * false` with `participants_reason` — rather than leaving the key out:
 *   - a channel: its members are its team's roster, which this MCP cannot list;
 *   - a member-list read that failed (403/404/…) or came back empty;
 *   - in a listing, a chat beyond {@link LISTING_MEMBER_READS} reads, or the
 *     caller passed `participants: false`.
 *
 * Cost. A single-chat read (`teams_list_messages`, `teams_get_chat_members`)
 * reads the member list and one {@link MEMBER_SAMPLE_MESSAGES}-message page
 * for names. A listing reads them only for the group and meeting chats it
 * RETURNS, at most {@link LISTING_MEMBER_READS} per call,
 * {@link MEMBER_CONCURRENCY} at a time, and keeps each against the chat's last
 * message id: adding or removing someone posts a system message, which
 * changes that id, so a cached list is never stale for longer than it takes
 * the listing to see the change. A 1:1's two people come from its id and the
 * self-chat is the user alone — neither is read.
 */
import { mapWithConcurrency } from '@chrischall/mcp-utils';
import type { ChatServiceClient, RawConversation, RawMessage } from '../chatsvc.js';
import { isUserMessage, oneOnOnePeerMri, senderMri, type ConversationKind, type ConversationSummary } from '../model.js';
import { messageOf } from '@chrischall/mcp-utils';
import { lookupProfiles, MAX_PROFILES } from '../profile.js';
import type { SubstrateSearch } from '../substrate.js';
import { wrapApiError } from './errors.js';
import { byNameThenMri } from './titles.js';

/** Recent messages read per chat to put names to its members. */
export const MEMBER_SAMPLE_MESSAGES = 30;
/** Most member lists one listing call reads (cached ones do not count). */
export const LISTING_MEMBER_READS = 20;
/** Member lists read at once. */
export const MEMBER_CONCURRENCY = 4;

export interface ChatMember {
  mri: string;
  /** The member's role in the chat (`Admin` / `User`), when Teams says. */
  role?: string;
  /** A display name, when one is known. */
  name?: string;
  /** A directory email, when `resolve_names` found one. */
  email?: string;
  /** The signed-in user. */
  you?: true;
  /** A bot or app (an MRI starting `28:`), which has no directory entry. */
  bot?: true;
}

/** True for a bot/app MRI (`28:<id>`). */
export const isBotMri = (mri: string): boolean => mri.startsWith('28:');

export type MemberList = { available: true; members: ChatMember[] } | { available: false; reason: string };

/** Names by lower-cased MRI. */
export type NameMap = Map<string, string>;

export const CHANNEL_REASON =
  "a channel's members are its team's roster, which this MCP cannot list; the senders of its messages are in it";

/** Tool-description text on the participant fields a conversation row carries. */
export const PARTICIPANTS_DESCRIPTION =
  'Who is in a chat comes from its own member list (the one teams_add_chat_members changes), for titled and ' +
  'untitled group chats and meeting chats alike: participants are the names of everyone but the user, sorted ' +
  '(participants_source "members"), with member_count (the user included) and participants_unnamed (members ' +
  'with no known name: names come from recent senders and the user\'s 1:1s, never guessed — ' +
  'teams_get_chat_members lists their MRIs and can ask the directory). When the member list is not available ' +
  'the row says participants_available: false with participants_reason (a channel, a failed read, or a listing ' +
  'past its per-call cap); an untitled chat then keeps its recent senders as participants_source ' +
  '"recent_senders".';

/** The reason a listing gives for a chat whose member list it did not read past the per-call cap. */
export const OVER_CAP_REASON =
  `not read: a listing reads at most ${LISTING_MEMBER_READS} chats' member lists per call — call ` +
  'teams_get_chat_members (or teams_list_messages) for this chat, or narrow the listing with query, since or limit';

/** The reason a listing gives when the caller turned the member reads off. */
export const SKIPPED_REASON = 'not read: the listing was called with participants: false';

const member = (mri: string, me: string, role?: string): ChatMember => ({
  mri,
  ...(role !== undefined ? { role } : {}),
  ...(mri.toLowerCase() === me.toLowerCase() ? { you: true as const } : {}),
  ...(isBotMri(mri) ? { bot: true as const } : {}),
});

/**
 * A conversation's members, unnamed: a 1:1's two people from its id, the
 * self-chat's one, a group or meeting chat's from its thread (one read). A
 * channel, a failed read and an empty list are `available: false` with the
 * reason. Never throws.
 */
export async function readMemberList(
  chatsvc: ChatServiceClient,
  me: string,
  conv: { id: string; kind: ConversationKind },
): Promise<MemberList> {
  if (conv.kind === 'channel') return { available: false, reason: CHANNEL_REASON };
  if (conv.kind === 'self') return { available: true, members: [member(me, me)] };
  if (conv.kind === 'oneOnOne') {
    const peer = oneOnOnePeerMri(conv.id, me);
    if (peer !== undefined) return { available: true, members: [member(me, me), member(peer, me)] };
  }
  try {
    const thread = await chatsvc.getThread(conv.id);
    const members = (thread.members ?? []).filter((m) => typeof m.id === 'string' && m.id !== '');
    if (members.length === 0) return { available: false, reason: 'Teams returned no members for this chat' };
    return { available: true, members: members.map((m) => member(m.id, me, m.role)) };
  } catch (err) {
    return { available: false, reason: `could not read this chat's member list: ${wrapApiError(err, "read the chat's members").message}` };
  }
}

/** Who wrote `messages` (people only, not system events), lower-cased MRI → their newest display name. */
export function namesFromMessages(messagesNewestFirst: readonly RawMessage[], into: NameMap = new Map()): NameMap {
  for (const m of messagesNewestFirst) {
    if (!isUserMessage(m)) continue;
    const mri = senderMri(m.from)?.toLowerCase();
    const name = m.imdisplayname?.trim();
    if (mri !== undefined && name && !into.has(mri)) into.set(mri, name);
  }
  return into;
}

/**
 * Names the listing already carries, with no read: the last sender of every
 * conversation, and the other person of each 1:1 the rows name (`rows`'
 * `participants`, as `titles.ts` set them).
 */
export function namesFromListing(
  raw: readonly RawConversation[],
  me: string,
  rows: readonly Pick<ConversationSummary, 'id' | 'kind' | 'participants'>[] = [],
  into: NameMap = new Map(),
): NameMap {
  for (const row of rows) {
    const peer = row.kind === 'oneOnOne' ? oneOnOnePeerMri(row.id, me) : undefined;
    const name = row.participants?.[0];
    if (peer !== undefined && name !== undefined && !into.has(peer.toLowerCase())) into.set(peer.toLowerCase(), name);
  }
  for (const c of raw) {
    const last = c.lastMessage;
    if (last === undefined || !isUserMessage(last)) continue;
    const mri = senderMri(last.from)?.toLowerCase();
    const name = last.imdisplayname?.trim();
    if (mri !== undefined && name && !into.has(mri)) into.set(mri, name);
  }
  return into;
}

/** `list` with each member named from `names` (the first source to know them wins), where not already named. */
export function nameMembers(list: MemberList, ...sources: NameMap[]): MemberList {
  if (!list.available) return list;
  return {
    available: true,
    members: list.members.map((m) => {
      if (m.name !== undefined) return m;
      const key = m.mri.toLowerCase();
      const name = sources.find((s) => s.has(key))?.get(key);
      return name !== undefined ? { ...m, name } : m;
    }),
  };
}

/** Members in a stable order: named ones by name (then MRI), then unnamed ones by MRI. */
export function sortMembers(members: readonly ChatMember[]): ChatMember[] {
  const named = members.filter((m) => m.name !== undefined) as (ChatMember & { name: string })[];
  const unnamed = members.filter((m) => m.name === undefined);
  return [...named.sort(byNameThenMri), ...unnamed.sort((a, b) => (a.mri < b.mri ? -1 : a.mri > b.mri ? 1 : 0))];
}

/** What a conversation row says about who is in it. */
export interface ParticipantFields {
  /**
   * Everyone in the chat other than the user whose name is known, sorted by
   * name — or, with `participants_source: "recent_senders"`, only the
   * recent senders an untitled chat's title was built from.
   */
  participants?: string[];
  /** Whether the chat's member list was read; false comes with `participants_reason`. */
  participants_available: boolean;
  /** `members` (the chat's member list) or `recent_senders` (a fallback: who wrote lately, not everyone). */
  participants_source?: 'members' | 'recent_senders';
  /** Why the member list is not available. */
  participants_reason?: string;
  /** Everyone in the chat, the user included. */
  member_count?: number;
  /** Members other than the user with no known name (not in `participants`); absent when 0. */
  participants_unnamed?: number;
}

/**
 * The row fields for a (named) member list. Unavailable, they say why; a
 * `fallback` (an untitled chat's recent senders, already in the row) is kept
 * and labelled as such.
 */
export function participantFields(list: MemberList, fallback?: readonly string[]): ParticipantFields {
  if (!list.available) {
    return {
      ...(fallback !== undefined ? { participants: [...fallback] } : {}),
      participants_available: false,
      ...(fallback !== undefined ? { participants_source: 'recent_senders' as const } : {}),
      participants_reason: list.reason,
    };
  }
  const others = sortMembers(list.members.filter((m) => !m.you));
  const named = others.filter((m) => m.name !== undefined).map((m) => m.name as string);
  const unnamed = others.filter((m) => m.name === undefined && m.bot !== true).length;
  return {
    participants: named,
    participants_available: true,
    participants_source: 'members',
    member_count: list.members.length,
    ...(unnamed > 0 ? { participants_unnamed: unnamed } : {}),
  };
}

type Directory = Pick<SubstrateSearch, 'suggestPeople'>;

/** Directory answers by directory client, then lower-cased MRI: a person is asked for once. */
/** Per directory client: each asked MRI's answer, or null when the directory had no such person. */
const directoryCache = new WeakMap<object, Map<string, { name: string; email?: string } | null>>();

/**
 * `list` with its unnamed members (bots excepted: they have no directory entry)
 * named from the directory, up to {@link MAX_PROFILES} per call, the answers
 * cached per directory client. With `wantEmail`, a member with no email is
 * asked for too. Never throws: a directory that cannot be searched (no token
 * captured) leaves the list as it was and says why in `error`.
 */
export async function nameFromDirectory(
  list: MemberList,
  directory: Directory | undefined,
  { wantEmail = false }: { wantEmail?: boolean } = {},
): Promise<{ list: MemberList; error?: string }> {
  if (!list.available || directory === undefined) return { list };
  let cache = directoryCache.get(directory);
  if (cache === undefined) directoryCache.set(directory, (cache = new Map()));
  const known = cache;
  const needs = (m: ChatMember) => !m.you && m.bot !== true && (m.name === undefined || (wantEmail && m.email === undefined));
  const ask = list.members.filter((m) => needs(m) && !known.has(m.mri.toLowerCase())).slice(0, MAX_PROFILES);
  let error: string | undefined;
  if (ask.length > 0) {
    try {
      // Never forced: this runs on ordinary reads, so with no Substrate token it
      // must fail fast inside the capture cooldown, not wait a capture window.
      const found = await lookupProfiles(ask.map((m) => m.mri), directory, { force: false });
      for (const r of found) {
        if (r.status === 'found') known.set(r.profile.mri.toLowerCase(), { name: r.profile.displayName, ...(r.profile.email !== undefined ? { email: r.profile.email } : {}) });
      }
      // A person the directory answered for without a match is not asked again.
      found.forEach((r, i) => {
        const key = ask[i].mri.toLowerCase();
        if (r.status !== 'error' && !known.has(key)) known.set(key, null);
      });
    } catch (err) {
      error = messageOf(err);
    }
  }
  return {
    list: {
      available: true,
      members: list.members.map((m) => {
        const hit = needs(m) ? known.get(m.mri.toLowerCase()) : undefined;
        if (hit === undefined || hit === null) return m;
        return { ...m, name: m.name ?? hit.name, ...(hit.email !== undefined ? { email: hit.email } : {}) };
      }),
    },
    ...(error !== undefined ? { error } : {}),
  };
}

/** A recent-message sample's senders; a failed read knows no one. */
async function sampleNames(chatsvc: ChatServiceClient, id: string): Promise<NameMap> {
  try {
    return namesFromMessages(await chatsvc.getMessages(id, { max: MEMBER_SAMPLE_MESSAGES, pageSize: MEMBER_SAMPLE_MESSAGES }));
  } catch {
    return new Map();
  }
}

/**
 * One chat's member list, named from its recent senders (one sample read,
 * only once the list has been read) and from `names` (what the caller already
 * knows — the listing, the messages it read). Never throws.
 */
export async function namedMemberList(
  chatsvc: ChatServiceClient,
  me: string,
  conv: { id: string; kind: ConversationKind },
  ...names: NameMap[]
): Promise<MemberList> {
  const list = await readMemberList(chatsvc, me, conv);
  if (!list.available) return list;
  const needSample = (conv.kind === 'group' || conv.kind === 'meeting') && list.members.some((m) => !names.some((n) => n.has(m.mri.toLowerCase())));
  const sampled = needSample ? await sampleNames(chatsvc, conv.id) : new Map<string, string>();
  return nameMembers(list, sampled, ...names);
}

/** A cached listing read: the chat's last message id when read, and its (unnamed) members and sampled senders. */
interface CacheEntry {
  lastMessageId: string;
  list: MemberList & { available: true };
  sampled: NameMap;
}

const caches = new WeakMap<ChatServiceClient, Map<string, CacheEntry>>();

function cacheFor(chatsvc: ChatServiceClient): Map<string, CacheEntry> {
  let cache = caches.get(chatsvc);
  if (cache === undefined) {
    cache = new Map();
    caches.set(chatsvc, cache);
  }
  return cache;
}

export interface ListingParticipantOptions {
  /** False: read nothing, and say so on every group and meeting row. */
  enabled?: boolean;
  /** Most member lists read (cached ones do not count); default {@link LISTING_MEMBER_READS}. */
  maxReads?: number;
}

/**
 * `rows` (already titled) with participant fields: every 1:1 and the
 * self-chat from their ids, and the group and meeting chats' from their
 * member lists — the first `maxReads` not already cached, in row order — named
 * from the listing, the chat's sampled senders and the titled 1:1s among
 * `rows`. A chat whose list was not read says why; an untitled one keeps its
 * recent senders as `participants_source: "recent_senders"`.
 */
export async function withListingParticipants<T extends ConversationSummary>(
  chatsvc: ChatServiceClient,
  raw: readonly RawConversation[],
  me: string,
  rows: readonly T[],
  { enabled = true, maxReads = LISTING_MEMBER_READS }: ListingParticipantOptions = {},
): Promise<(T & ParticipantFields)[]> {
  const listingNames = namesFromListing(raw, me, rows);
  const byId = new Map(raw.map((c) => [c.id, c]));
  const cache = cacheFor(chatsvc);
  const lists = new Map<string, MemberList>();
  const sampledById = new Map<string, NameMap>();
  const toRead: { id: string; kind: ConversationKind; lastMessageId?: string }[] = [];

  for (const row of rows) {
    if (lists.has(row.id) || toRead.some((r) => r.id === row.id)) continue;
    // A 1:1 and the self-chat need no read — unless a 1:1's id does not name its two people.
    const needsRead = row.kind === 'group' || row.kind === 'meeting' || (row.kind === 'oneOnOne' && oneOnOnePeerMri(row.id, me) === undefined);
    if (!needsRead) {
      lists.set(row.id, await readMemberList(chatsvc, me, row));
      continue;
    }
    if (!enabled) {
      lists.set(row.id, { available: false, reason: SKIPPED_REASON });
      continue;
    }
    const lastMessageId = byId.get(row.id)?.lastMessage?.id || undefined;
    const hit = lastMessageId !== undefined ? cache.get(row.id) : undefined;
    if (hit !== undefined && hit.lastMessageId === lastMessageId) {
      lists.set(row.id, hit.list);
      sampledById.set(row.id, hit.sampled);
    } else if (toRead.length < maxReads) {
      toRead.push({ id: row.id, kind: row.kind, ...(lastMessageId !== undefined ? { lastMessageId } : {}) });
    } else {
      lists.set(row.id, { available: false, reason: OVER_CAP_REASON });
    }
  }

  await mapWithConcurrency(toRead, MEMBER_CONCURRENCY, async ({ id, kind, lastMessageId }) => {
    const list = await readMemberList(chatsvc, me, { id, kind });
    const sampled = list.available ? await sampleNames(chatsvc, id) : new Map<string, string>();
    lists.set(id, list);
    sampledById.set(id, sampled);
    if (list.available && lastMessageId !== undefined) cache.set(id, { lastMessageId, list, sampled });
    else cache.delete(id);
  });

  return rows.map((row) => {
    const list = lists.get(row.id) ?? { available: false as const, reason: OVER_CAP_REASON };
    const named = nameMembers(list, sampledById.get(row.id) ?? new Map(), listingNames);
    const { participants: fallback, ...rest } = row;
    return { ...rest, ...participantFields(named, fallback) } as T & ParticipantFields;
  });
}
