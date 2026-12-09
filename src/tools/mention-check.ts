/**
 * Mention checks for the write previews (`teams_send_message`,
 * `teams_edit_message`): what the user is about to @-mention, and what they
 * wrote as an "@name" that will NOT be a mention.
 *
 * - `unmatched_mentions` — every "@name" in the text that no mention entry
 *   covers. Teams only notifies for a mention entry; a bare "@Name" goes out as
 *   plain text and notifies nobody. A warning, never a block.
 * - each mention's `mention_type` (person, channel or team), resolved display
 *   `name` when known, and — for a person — whether they are in the
 *   conversation (`in_conversation`: true, false or "unknown").
 * - a one-line `mentions_summary` and visible `mention_notes` for a person who
 *   is not a member, or a channel that is not the one being posted to.
 *
 * Everything here uses data the tool already reads (recent senders, the
 * conversation listing, the chat's member list — one read each per call, never
 * one per mention), so it is best-effort: a chat's members are exact, but in
 * a channel only someone who posted lately is known to be in it.
 *
 * ## The unmatched-"@name" heuristic
 *
 * An "@" counts when it starts a word: at the start of the text or after a
 * character that is not a letter, digit or one of `_ . + - %` (so `a@b.com`
 * is an email, not a mention), and a LETTER follows it (so "@3pm" is not one).
 * "@"s inside a URL (`http(s)://…`, `www.…`), an inline code span (`…`) or a
 * fenced code block are skipped, as are those a mention entry covers.
 *
 * The name taken after the "@" is the LONGEST known name that the text
 * continues with (ignoring case, ending at a word boundary) — known names are
 * recent senders' display names, the mentions' resolved names and, in a
 * channel, the channel's and team's names. Failing that it is ONE word:
 * letters, digits and `_`, joined by single `.` or `-` (so "@jo.doe" and
 * "@ann-marie", but "@Alice's" is "@Alice"). "Hi @Platform Ops team" is
 * "@Platform Ops" in the Platform Ops channel, "@Platform" anywhere else.
 * Each name is listed once, as first written.
 */
import type { ChatServiceClient } from '../chatsvc.js';
import { mentionRanges, type MentionTarget } from '../compose.js';
import { oneOnOnePeerMri, summariseAll } from '../model.js';
import { normaliseName } from './people.js';

export type MentionType = 'person' | 'channel' | 'team' | 'everyone';

/** Where a conversation is in the user's Teams — the parts a mention check reads. */
interface Where {
  id: string;
  kind: string;
  title: string;
}

/** A channel's (or team's) thread id: `19:…@thread.tacv2`, or the older `…@thread.skype`. */
export const CHANNEL_ID = /^19:\S+@thread\.(?:tacv2|skype)$/i;

/** The channels a mention may name, read from the conversation listing. */
export interface MentionScope {
  /** The channel being posted to, when it is one. */
  channel?: { id: string; title: string };
  /** That channel's team (its own thread id and name), when the listing has it. */
  team?: { id: string; name: string };
  /** Every channel/team thread in the listing, lower-cased id → title. */
  threads: ReadonlyMap<string, string>;
}

/** A mention as resolved: who it names and how it was found. */
export interface ResolvedMention {
  target: MentionTarget;
  /** What the preview shows as `person`: the MRI/id as given, or the matched display name. */
  person: string;
  type: MentionType;
  /** The display name, when known. */
  name?: string;
}

/**
 * The channel scope for `mentions`: read only when a mention could name a
 * channel — the conversation is a channel, or a mention's person is a
 * channel/team id. One listing read; a failed read just knows less.
 */
export async function mentionScope(
  chatsvc: ChatServiceClient,
  me: string,
  target: Where,
  mentions: readonly { person: string }[],
): Promise<MentionScope | undefined> {
  const inChannel = target.kind === 'channel';
  if (mentions.length === 0 || (!inChannel && !mentions.some((m) => CHANNEL_ID.test(m.person.trim())))) return undefined;
  const channel = inChannel ? { id: target.id, title: target.title } : undefined;
  try {
    const raw = await chatsvc.listConversations();
    const summaries = summariseAll(raw, me);
    const threads = new Map(summaries.filter((s) => CHANNEL_ID.test(s.id)).map((s) => [s.id.toLowerCase(), s.title]));
    const spaceId = inChannel ? raw.find((c) => c.id === target.id)?.threadProperties?.spaceId : undefined;
    const teamName = inChannel ? summaries.find((s) => s.id === target.id)?.team : undefined;
    const team = spaceId !== undefined && teamName !== undefined ? { id: spaceId, name: teamName } : undefined;
    return { ...(channel ? { channel } : {}), ...(team ? { team } : {}), threads };
  } catch {
    return { ...(channel ? { channel } : {}), threads: new Map() };
  }
}

/** The channel or team of the conversation that `name` names exactly (ignoring case and spacing). */
export function scopeByName(scope: MentionScope | undefined, name: string): { id: string; type: MentionType; name: string } | undefined {
  if (scope === undefined) return undefined;
  const q = normaliseName(name);
  if (scope.channel !== undefined && normaliseName(scope.channel.title) === q) {
    return { id: scope.channel.id, type: 'channel', name: scope.channel.title };
  }
  if (scope.team !== undefined && normaliseName(scope.team.name) === q) return { id: scope.team.id, type: 'team', name: scope.team.name };
  return undefined;
}

/** What a channel/team id names: the conversation's team, else a channel (its title when listed). */
export function scopeById(scope: MentionScope | undefined, id: string): { type: MentionType; name?: string } {
  const key = id.toLowerCase();
  if (scope?.channel !== undefined && scope.channel.id.toLowerCase() === key) return { type: 'channel', name: scope.channel.title };
  if (scope?.team !== undefined && scope.team.id.toLowerCase() === key) return { type: 'team', name: scope.team.name };
  const title = scope?.threads.get(key);
  return { type: 'channel', ...(title !== undefined ? { name: title } : {}) };
}

const WORD = /[\p{L}\p{N}_]/u;
/** A character that, before an "@", makes it part of an address (`a@b.com`) rather than a mention. */
const ADDRESS_CHAR = /[\p{L}\p{N}_.+\-%]/u;
const LETTER = /\p{L}/u;
const ONE_WORD = /^[\p{L}\p{N}_]+(?:[.-][\p{L}\p{N}_]+)*/u;
/** Spans whose "@"s never count: fenced code, inline code, URLs. */
const SKIPPED = /```[\s\S]*?(?:```|$)|`[^`\n]*`|\b(?:https?:\/\/|www\.)\S+/giu;

/**
 * Every "@name" in `text` that no mention covers (`taken`, from
 * `mentionRanges`), as written, once each — see the heuristic above.
 * `known` are display names a multi-word "@name" is matched against.
 */
export function unmatchedMentions(text: string, taken: readonly (readonly [number, number])[], known: readonly string[]): string[] {
  const skipped: [number, number][] = [...text.matchAll(SKIPPED)].map((m) => [m.index, m.index + m[0].length]);
  const inside = (spans: readonly (readonly [number, number])[], i: number) => spans.some(([s, e]) => i >= s && i < e);
  const names = [...new Set(known.map((k) => k.trim()).filter((k) => k !== ''))].sort((a, b) => b.length - a.length);
  const out: string[] = [];
  const seen = new Set<string>();
  for (let i = text.indexOf('@'); i >= 0; i = text.indexOf('@', i + 1)) {
    if (i > 0 && ADDRESS_CHAR.test(text[i - 1])) continue;
    if (!LETTER.test(text[i + 1] ?? '')) continue;
    if (inside(skipped, i) || inside(taken, i) || inside(taken, i + 1)) continue;
    const rest = text.slice(i + 1);
    const lower = rest.toLowerCase();
    const longest = names.find((n) => lower.startsWith(n.toLowerCase()) && !WORD.test(rest[n.length] ?? ''));
    const name = longest !== undefined ? rest.slice(0, longest.length) : ONE_WORD.exec(rest)?.[0];
    if (name === undefined) continue;
    const key = name.toLowerCase();
    if (seen.has(key)) continue;
    seen.add(key);
    out.push(`@${name}`);
  }
  return out;
}

/** A conversation kind in words, for a note. */
function kindWords(kind: string): string {
  switch (kind) {
    case 'group':
      return 'group chat';
    case 'meeting':
      return 'meeting chat';
    case 'oneOnOne':
      return '1:1 chat';
    case 'self':
      return 'self-chat';
    default:
      return kind;
  }
}

/** Whether a person is in the conversation: from its member list, or "unknown" when that cannot be read. */
export type InConversation = boolean | 'unknown';

/** One mention as the preview shows it. */
export interface MentionView {
  name_in_text: string;
  person: string;
  mri: string;
  mention_type: MentionType;
  name?: string;
  /** People only. */
  in_conversation?: InConversation;
  /** People only: true when the mention is the signed-in user (it notifies nobody). */
  is_you?: true;
  /** Everyone only: how many members the chat has, when its member list could be read. */
  member_count?: number;
}

export interface MentionCheck {
  /** Per mention, for the preview's fenced `mentions`. */
  mentions: MentionView[];
  /** The preview fields that go ABOVE the message text, each only when it has something to say. */
  above: {
    unmatched_mentions?: string[];
    mention_warning?: string;
    mention_notes?: string[];
    mentions_summary?: string;
  };
  /** How many "@name"s are not mentions (for the action line). */
  unmatched: number;
}

/**
 * The conversation's member MRIs (lower-cased), from data that names them:
 * a 1:1's id, the self-chat, else the chat's member list (one read). A
 * channel's members are its team's, which this MCP cannot list: `undefined`,
 * as is a failed read.
 */
async function membersOf(chatsvc: ChatServiceClient, target: Where, me: string): Promise<Set<string> | undefined> {
  if (target.kind === 'channel') return undefined;
  if (target.kind === 'self') return new Set([me.toLowerCase()]);
  const peer = target.kind === 'oneOnOne' ? oneOnOnePeerMri(target.id, me) : undefined;
  if (peer !== undefined) return new Set([me.toLowerCase(), peer.toLowerCase()]);
  try {
    const thread = await chatsvc.getThread(target.id);
    if (thread.members === undefined || thread.members.length === 0) return undefined;
    return new Set(thread.members.map((m) => m.id.toLowerCase()));
  } catch {
    return undefined;
  }
}

/**
 * Check what `text` will mention: each mention's type, name and membership,
 * the "@name"s no mention covers, and the notes to show. `senders` loads the
 * conversation's recent senders (MRI → name) at most once; it is only called
 * when a name is needed. Never throws for a failed read — it knows less.
 */
export async function checkMentions(
  chatsvc: ChatServiceClient,
  {
    target,
    me,
    text,
    mentions,
    scope,
    senders,
  }: {
    target: Where;
    me: string;
    text: string;
    mentions: readonly (ResolvedMention & { name_in_text: string })[];
    scope: MentionScope | undefined;
    senders: () => Promise<ReadonlyMap<string, string>>;
  },
): Promise<MentionCheck> {
  const safeSenders = async (): Promise<ReadonlyMap<string, string>> => {
    try {
      const all = await senders();
      return new Map([...all].map(([mri, name]) => [mri.toLowerCase(), name]));
    } catch {
      return new Map();
    }
  };
  let known: ReadonlyMap<string, string> | undefined;
  const sendersOnce = async () => (known ??= await safeSenders());

  const people = mentions.filter((m) => m.type === 'person');
  const everyone = mentions.some((m) => m.type === 'everyone');
  const members = people.length > 0 || everyone ? await membersOf(chatsvc, target, me) : undefined;
  const needNames = people.some((m) => m.name === undefined) || (people.length > 0 && target.kind === 'channel');
  const named = needNames ? await sendersOnce() : new Map<string, string>();

  const views: MentionView[] = mentions.map((m) => {
    const mri = m.target.mri;
    const name = m.name ?? (m.type === 'person' ? named.get(mri.toLowerCase()) : undefined);
    let in_conversation: InConversation | undefined;
    if (m.type === 'person') {
      if (members !== undefined) in_conversation = members.has(mri.toLowerCase());
      // In a channel, someone who posted lately is in it; anyone else may be.
      else in_conversation = target.kind === 'channel' && named.has(mri.toLowerCase()) ? true : 'unknown';
    }
    return {
      name_in_text: m.name_in_text,
      person: m.person,
      mri,
      mention_type: m.type,
      ...(name !== undefined ? { name } : {}),
      ...(in_conversation !== undefined ? { in_conversation } : {}),
      ...(m.type === 'person' && mri.toLowerCase() === me.toLowerCase() ? { is_you: true as const } : {}),
      ...(m.type === 'everyone' && members !== undefined ? { member_count: members.size } : {}),
    };
  });

  const notes: string[] = [];
  for (const v of views) {
    const shown = JSON.stringify(v.name ?? v.name_in_text);
    if (v.mention_type === 'person' && v.in_conversation === false) {
      notes.push(
        `${shown} (${v.mri}) is not a member of this ${kindWords(target.kind)}: the mention is still sent, but they are ` +
          'not in the conversation to see it. Check that this is the right person.',
      );
    }
    if (v.is_you) {
      notes.push(
        `The mention of ${shown} is you (${v.mri}): mentioning yourself notifies nobody. ` +
          'If you meant someone else, give their name or MRI as person; for the whole chat use person "everyone".',
      );
    }
    if (v.mention_type === 'channel' || v.mention_type === 'team') {
      const here = scope?.channel?.id.toLowerCase() === v.mri.toLowerCase() || scope?.team?.id.toLowerCase() === v.mri.toLowerCase();
      if (!here) {
        notes.push(
          `The mention of ${shown} (${v.mri}) names a different channel than the one being posted to ` +
            `(${target.kind === 'channel' ? JSON.stringify(target.title) : `this is a ${kindWords(target.kind)}`}).`,
        );
      }
    }
  }

  // Unmatched "@names": a cheap pass first; known names are read only when one turns up.
  const taken = mentionRanges(
    text,
    mentions.map((m) => m.target),
  );
  let unmatched = unmatchedMentions(text, taken, []);
  if (unmatched.length > 0) {
    const names = [
      ...(await sendersOnce()).values(),
      ...views.flatMap((v) => (v.name !== undefined ? [v.name] : [])),
      ...(scope?.channel !== undefined ? [scope.channel.title] : []),
      ...(scope?.team !== undefined ? [scope.team.name] : []),
      ...(target.kind === 'channel' && scope === undefined ? [target.title] : []),
    ];
    unmatched = unmatchedMentions(text, taken, names);
  }

  const summary =
    views.length === 0
      ? undefined
      : 'Mentions: ' +
        views
          .map((v) => {
            const tag =
              v.mention_type === 'everyone'
                ? ` (whole chat${v.member_count !== undefined ? `, ${v.member_count} members` : ''})`
                : v.mention_type !== 'person'
                  ? ` (${v.mention_type})`
                  : v.is_you
                    ? ' (this is you)'
                    : v.in_conversation === false
                      ? ' (not in this conversation)'
                      : '';
            return `${JSON.stringify(v.name ?? v.name_in_text)}${tag}`;
          })
          .join(', ');

  return {
    mentions: views,
    unmatched: unmatched.length,
    above: {
      ...(unmatched.length > 0
        ? {
            unmatched_mentions: unmatched,
            mention_warning:
              `${unmatched.join(', ')} ${unmatched.length === 1 ? 'is' : 'are'} written as plain text: no mention names ` +
              `${unmatched.length === 1 ? 'it' : 'them'}, so nobody is notified. To mention, add to mentions ` +
              '(name_in_text, and person: an MRI, a display name, or this channel\'s or team\'s id or name); ' +
              'otherwise it is sent as written.',
          }
        : {}),
      ...(notes.length > 0 ? { mention_notes: notes } : {}),
      ...(summary !== undefined ? { mentions_summary: summary } : {}),
    },
  };
}
