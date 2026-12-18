/**
 * `teams_send_message` — post a message to any chat or channel through the
 * chat-service API: plain text (escaped; newlines kept), `:key:` emoji,
 * @mentions, a quote of an earlier message, or a threaded channel reply.
 *
 * Gated by `confirmWrite` exactly as office-outlook-mcp's writes are: the
 * first call returns a preview and a token, and only the repeat call carrying
 * it posts. A post is visible to everyone in the conversation and cannot be
 * recalled by this MCP, so it is declared destructive and non-idempotent.
 *
 * After posting, the newest messages are read back and the post is looked for
 * by its `clientmessageid` — a 201 alone is not proof it landed where meant.
 */
import type { McpServer } from '@modelcontextprotocol/server';
import { z } from 'zod';
import {
  CONFIRM_FLOW_SENTENCE,
  CONFIRM_INJECTION_RULE,
  confirmTokenParam,
  confirmWrite,
  McpToolError,
  toolAnnotations,
  unknownOutcomeReason,
  writeOrUnknown,
  type WriteOutcomeUnknownError,
} from '@chrischall/mcp-utils';
import type { ChatServiceClient } from '../chatsvc.js';
import type { TeamsDeps } from '../deps.js';
import {
  buildSendBody,
  clipText,
  MESSAGE_FORMATS,
  mentionsProperty,
  newClientMessageId,
  qtdMsgsProperty,
  quoteHtml,
  renderMessageHtml,
  type RenderedMessage,
  type MentionTarget,
  type QuotedMessage,
} from '../compose.js';
import {
  htmlToText,
  localIsoTime,
  matchConversations,
  normaliseMessage,
  SELF_CHAT,
  SELF_CHAT_ALIASES,
  senderMri,
  summariseAll,
} from '../model.js';
import { resolveConversation, resolveListed } from './conversation.js';
import { enrichTitles } from './titles.js';
import { wrapApiError } from './errors.js';
import { knownPeople, MRI, normaliseName, personMri, recentSenders } from './people.js';
import { namedMemberList } from './members.js';
import { draftIdOf, draftIdParam, draftNote, forgetDraft, rememberDraft, resolveDraft, withRenewal } from './draft.js';
import { linkPatternsFromEnv, tableParam, LINK_PATTERNS_ENV } from '../outgoing.js';
import { CHANNEL_ID, checkMentions, mentionScope, scopeById, scopeByName, type MentionScope, type ResolvedMention } from './mention-check.js';
import {
  THIRD_PARTY_NAMES_NOTE,
  untrustedField,
  untrustedResult,
  UNTRUSTED_DESCRIPTION_SUFFIX,
} from './untrusted.js';
import { workMeta } from './hints.js';
import { attachmentsParam } from '../attachments.js';
import { attachmentResult, deliverAttachments, planAttachments, type AttachOptions } from './attach.js';
import { filesProperty } from '../file-upload.js';
import { actionTime, resolveTimeZone, tzArg } from './timezone.js';

const TOOL = 'teams_send_message';

/**
 * The user's own notes chat — the one `48:*` system conversation that takes
 * messages, and the safe place to try this tool out. Every other `48:*` id
 * (calendar, notifications, …) is refused.
 */
export { SELF_CHAT };

/** The arguments that make up the message itself (a confirm call with none of them is token-only). */
const SEND_CONTENT_KEYS = ['text', 'table', 'attachments', 'mentions', 'quote', 'reply_to', 'format', 'header_spacing'] as const;

/** Recent messages scanned for the read-back. */
const READBACK_MESSAGES = 50;

/** Candidates a mention error lists. */
const MAX_CANDIDATES = 10;

/** Previewed text of a quoted message. */
const PREVIEW_CHARS = 200;

/** Quoted text carried in the preview's one-line `quoting`. */
const QUOTING_LINE_CHARS = 80;

/** How `text` is read: shared by `teams_send_message` and `teams_edit_message`. */
export const formatParam = z
  .enum(MESSAGE_FORMATS)
  .optional()
  .describe(
    'How text is written (default "text"). text: plain text, escaped. markdown: **bold**, *italic*, ~~strike~~, ' +
      '`code`, fenced code blocks, - and 1. lists (nested by indenting), [text](https://…) links; nothing else is markup. ' +
      'html: a sanitised subset of HTML — table, thead, tbody, tr, th, td, a (href http/https/mailto), strong, em, br, p, ul, ol, li, ' +
      'colspan on td/th, and style limited to color and background-color; anything else is dropped (no mentions in html). ' +
      'A paragraph holding only U+00A0 is kept as a blank gap.',
  );

/** `header_spacing`, shared by `teams_send_message` and `teams_edit_message`. */
export const headerSpacingParam = z
  .boolean()
  .optional()
  .describe(
    'Markdown only (default true): draw a blank line between paragraphs as a visible gap (an empty paragraph), and put one above a ' +
      'bold header line or bold lead-in that follows a list or other content, because Teams draws paragraphs tightly. A header stays ' +
      'tight to the text under it. Never added at the very top or twice. The preview shows them in html and counts them in gaps_applied.',
  );

/** The `table` parameter, shared by `teams_send_message` and `teams_edit_message`. */
export { tableParam };

export interface Target {
  id: string;
  title: string;
  kind: string;
  /** An untitled group chat's participants (its title names the first three), or an untitled 1:1's other person. */
  participants?: string[];
  /**
   * When a person's name picked their 1:1 over other matches (`preferOneOnOne`),
   * the other conversations it matched — shown, so the caller can see the choice.
   */
  other_matches?: { id: string; title: string; kind: string }[];
}

export const mentionArg = z.object({
  name_in_text: z
    .string()
    .min(1)
    .describe('How the person is named in text — its first "@name" (else "name") becomes the mention.'),
  person: z
    .string()
    .min(1)
    .describe(
      'Who to mention: an MRI (8:orgid:…) or bare Entra object id, a display name matched among recent senders in this ' +
        'conversation or its members, "everyone" for the whole group/meeting chat, "channel" (or the id ' +
        '19:…@thread.tacv2 / exact name of the channel or its team) for a channel. "all" is refused.',
    ),
});

/**
 * The conversation a write goes to: `48:notes` (also by the names `notes` /
 * `self`), else an id or name as `teams_list_messages` resolves it. `verb` words the refusals ("post to",
 * "react in").
 */
export async function resolveTarget(
  chatsvc: ChatServiceClient,
  conversation: string,
  me: string,
  verb = 'post to',
  opts: { preferOneOnOne?: boolean } = {},
): Promise<Target> {
  if (conversation === SELF_CHAT) return { id: SELF_CHAT, title: 'Notes (self-chat)', kind: 'self' };
  if (conversation.startsWith('48:')) {
    throw new McpToolError(`Refusing to ${verb} the Teams system conversation ${conversation}.`, {
      hint: `Only ${SELF_CHAT} (the self-chat) takes messages among 48: ids; pass a chat or channel instead.`,
    });
  }
  const raw = await chatsvc.listConversations();
  const isName = !SELF_CHAT_ALIASES.has(conversation.trim().toLowerCase()) && !raw.some((c) => c.id === conversation);
  if (opts.preferOneOnOne && isName) {
    // A person's name: their 1:1 wins over group chats and channels that also
    // match it — but only when the name is EXACTLY that one 1:1's person
    // (ignoring case and "Last, First" order). The rest are listed, not hidden.
    const titled = await enrichTitles(chatsvc, raw, me, summariseAll(raw, me));
    const q = normaliseName(conversation);
    const exact = titled.filter(
      (t) => t.kind === 'oneOnOne' && (normaliseName(t.title) === q || (t.participants ?? []).some((p) => normaliseName(p) === q)),
    );
    if (exact.length === 1) {
      const one = exact[0];
      const others = matchConversations(titled, conversation)
        .filter((m) => m.id !== one.id)
        .map((m) => ({ id: m.id, title: m.title, kind: m.kind }));
      return {
        id: one.id,
        title: one.title,
        kind: one.kind,
        ...(one.participants !== undefined ? { participants: one.participants } : {}),
        ...(others.length > 0 ? { other_matches: others } : {}),
      };
    }
    const s = resolveConversation(titled, conversation, verb);
    return { id: s.id, title: s.title, kind: s.kind, ...(s.participants !== undefined ? { participants: s.participants } : {}) };
  }
  const s = await resolveListed(chatsvc, raw, me, conversation, verb);
  return { id: s.id, title: s.title, kind: s.kind, ...(s.participants !== undefined ? { participants: s.participants } : {}) };
}

/**
 * Each mention's MRI: an MRI is taken as-is (a bare Entra object id as
 * `8:orgid:<id>`; a channel/team id is a channel mention); "everyone" is the
 * whole group/meeting chat (its mention's MRI is the conversation id) and
 * "channel" the channel being posted to; "all" is refused (it used to match
 * the sender's own name); the exact name of the channel being posted to or its
 * team (`scope`) is that channel/team; any other name must match exactly one
 * recent sender (exactly, else as a substring, ignoring case) and, failing
 * that, one chat member the MCP can name (`members`). Ambiguous or unknown is
 * an error naming the candidates — never a guess. `senders` loads the recent
 * senders (shared with the preview's mention check, so they are read once).
 */
export async function resolveMentions(
  chatsvc: ChatServiceClient,
  conversationId: string,
  mentions: readonly { name_in_text: string; person: string }[],
  opts: {
    scope?: MentionScope;
    senders?: () => Promise<ReadonlyMap<string, string>>;
    /** Members of the chat with a known name (MRI → name), read only when no sender matches. */
    members?: () => Promise<ReadonlyMap<string, string>>;
    /** The conversation posted to, for "everyone" / "channel". */
    target?: { id: string; kind: string };
  } = {},
): Promise<ResolvedMention[]> {
  if (mentions.length === 0) return [];
  const { scope } = opts;
  const keyword = (p: string): string => p.replace(/^@/, '').trim().toLowerCase();
  const isKeyword = (p: string): boolean => ['everyone', 'all', 'channel'].includes(keyword(p)) && scopeByName(scope, p) === undefined;
  const byName = (p: string) => personMri(p) === undefined && scopeByName(scope, p) === undefined && !isKeyword(p);
  const senders = mentions.some((m) => byName(m.person.trim()))
    ? await (opts.senders ?? (() => recentSenders(chatsvc, conversationId)))()
    : new Map<string, string>();
  const known = [...senders].map(([mri, name]) => ({ mri, name }));
  let memberKnown: { mri: string; name: string }[] | undefined;

  const matchIn = (list: readonly { mri: string; name: string }[], q: string) => {
    const exact = list.filter((k) => k.name.toLowerCase() === q);
    return exact.length > 0 ? exact : list.filter((k) => k.name.toLowerCase().includes(q));
  };

  const out: ResolvedMention[] = [];
  for (const { name_in_text, person } of mentions) {
    const p = person.trim();
    const mri = personMri(p);
    if (mri !== undefined) {
      if (CHANNEL_ID.test(mri)) out.push({ target: { text: name_in_text, mri }, person: p, ...scopeById(scope, mri) });
      else out.push({ target: { text: name_in_text, mri }, person: p, type: 'person' as const });
      continue;
    }
    const place = scopeByName(scope, p);
    if (place !== undefined) {
      out.push({ target: { text: name_in_text, mri: place.id }, person: place.name, type: place.type, name: place.name });
      continue;
    }
    const kw = isKeyword(p) ? keyword(p) : undefined;
    if (kw === 'all') {
      throw new McpToolError('"all" is not a person, so it cannot be mentioned.', {
        hint: 'To notify the whole chat use person "everyone" (group and meeting chats) or "channel" (in a channel); otherwise name the person.',
      });
    }
    if (kw === 'everyone') {
      const kind = opts.target?.kind;
      const id = opts.target?.id ?? conversationId;
      if (kind === 'channel' || /@thread\.(?:tacv2|skype)$/i.test(id)) {
        throw new McpToolError('"everyone" mentions a whole chat; this is a channel.', { hint: 'Use person "channel" to mention the channel.' });
      }
      if (kind === 'oneOnOne' || kind === 'self' || !/@thread\.v2$/i.test(id)) {
        throw new McpToolError('"everyone" needs a group or meeting chat; this conversation has only one other person.', {
          hint: 'Mention the person by name or MRI instead.',
        });
      }
      out.push({ target: { text: name_in_text, mri: id, displayName: 'Everyone' }, person: 'everyone', type: 'everyone', name: 'Everyone' });
      continue;
    }
    if (kw === 'channel' && scope?.channel !== undefined) {
      const c = scope.channel;
      out.push({ target: { text: name_in_text, mri: c.id }, person: c.title, type: 'channel', name: c.title });
      continue;
    }
    if (kw === 'channel') {
      throw new McpToolError('"channel" can only be mentioned when posting to a channel.', {
        hint: 'In a chat use person "everyone" for the whole chat, or name the person.',
      });
    }
    const q = p.toLowerCase();
    let found = matchIn(known, q);
    if (found.length === 0 && opts.members !== undefined) {
      memberKnown ??= [...(await opts.members().catch(() => new Map<string, string>()))].map(([m, name]) => ({ mri: m, name }));
      found = matchIn(memberKnown, q);
    }
    if (found.length === 1) {
      out.push({ target: { text: name_in_text, mri: found[0].mri }, person: found[0].name, type: 'person' as const, name: found[0].name });
      continue;
    }
    // Candidate names are other people's display names: JSON-quoted and
    // flagged as data, as a read tool's envelope would.
    if (found.length > 1) {
      const named = found
        .slice(0, MAX_CANDIDATES)
        .map((k) => `${JSON.stringify(k.name)} (${k.mri})`)
        .join('; ');
      throw new McpToolError(
        `"${person}" matches ${found.length} people in this conversation: ${named}. ${THIRD_PARTY_NAMES_NOTE}`,
        { hint: 'Pass the MRI of the one to mention as person.' },
      );
    }
    const some = known
      .slice(0, MAX_CANDIDATES)
      .map((k) => JSON.stringify(k.name))
      .join(', ');
    throw new McpToolError(`No recent sender or named member of this conversation is called "${person}".`, {
      hint:
        (some ? `Recent senders: ${some}. ${THIRD_PARTY_NAMES_NOTE} ` : '') +
        "Pass an exact display name, the person's MRI (8:orgid:…) — teams_get_chat_members lists the chat's members — " +
        'or "everyone" / "channel" / the channel\'s id or exact name.',
    });
  }
  return out;
}

/**
 * The chat's members the MCP can put a name to (MRI → name): its member list
 * named from recent senders and the user's 1:1s. For a mention of a member who
 * has not posted yet. Channels have no member list: empty.
 */
export function memberNames(chatsvc: ChatServiceClient, me: string, target: { id: string; kind: string }): () => Promise<ReadonlyMap<string, string>> {
  return once(async () => {
    const out = new Map<string, string>();
    if (target.kind !== 'group' && target.kind !== 'meeting') return out;
    const names = new Map((await knownPeople(chatsvc, me, target.id)).map((k) => [k.mri.toLowerCase(), k.name]));
    const list = await namedMemberList(chatsvc, me, { id: target.id, kind: target.kind }, names);
    if (list.available) for (const m of list.members) if (m.name !== undefined && !m.you) out.set(m.mri, m.name);
    return out;
  });
}

/** Load `load` once, however many times the result is asked for. */
export function once<T>(load: () => Promise<T>): () => Promise<T> {
  let p: Promise<T> | undefined;
  return () => (p ??= load());
}

/** The message a quote points at, read for its sender and text. */
async function quoted(
  chatsvc: ChatServiceClient,
  conversationId: string,
  id: string,
): Promise<QuotedMessage & { time?: string }> {
  const m = await chatsvc.getMessage(conversationId, id);
  if (m === undefined) {
    throw new McpToolError(`There is no message ${id} in this conversation to quote.`, {
      hint: 'Take message ids from teams_list_messages.',
    });
  }
  const mri = senderMri(m.from) ?? '';
  const time = m.originalarrivaltime ?? m.composetime;
  return {
    id: m.id,
    senderMri: mri,
    senderName: m.imdisplayname?.trim() || mri,
    text: htmlToText(m.content ?? ''),
    ...(time ? { time } : {}),
  };
}

/**
 * When a quoted message was sent, to the minute: in TEAMS_TIME_ZONE when one is
 * set ("2026-11-12 12:31 America/New_York"), else UTC. A bad TEAMS_TIME_ZONE
 * falls back to UTC here — it must not stop a preview.
 */
function quotedWhen(iso: string | undefined): string | undefined {
  if (iso === undefined || Number.isNaN(Date.parse(iso))) return undefined;
  let zone: string | undefined;
  try {
    zone = resolveTimeZone(undefined);
  } catch {
    zone = undefined;
  }
  const local = zone !== undefined ? localIsoTime(iso, zone) : undefined;
  if (zone !== undefined && local !== undefined) return `${local.slice(0, 16).replace('T', ' ')} ${zone}`;
  return `${new Date(iso).toISOString().slice(0, 16).replace('T', ' ')} UTC`;
}

/**
 * The preview's plain-words `quoting` line: `none`, or the quoted sender, when
 * and the start of what they wrote. Sender and text are other people's, so each
 * is JSON-quoted (on one line, its own quotes escaped) as the title is in the summary.
 */
function quotingLine(q: (QuotedMessage & { time?: string }) | undefined): string {
  if (q === undefined) return 'none';
  const when = quotedWhen(q.time);
  return `${JSON.stringify(q.senderName)}${when ? `, ${when}` : ''}: ${JSON.stringify(clipText(q.text, QUOTING_LINE_CHARS, '…'))}`;
}

/**
 * The channel root post a threaded reply goes under, read to prove it is one:
 * it must exist in this channel and not itself be a reply (Teams threads are
 * one level deep, so a reply cannot itself be replied under).
 */
async function threadRoot(chatsvc: ChatServiceClient, channelId: string, id: string, me: string): Promise<void> {
  const m = await chatsvc.getMessage(channelId, id);
  if (m === undefined) {
    throw new McpToolError(`There is no post ${id} in this channel to reply under.`, {
      hint: 'Take the root post\'s id from teams_list_messages.',
    });
  }
  const replyTo = normaliseMessage(m, me).replyTo;
  if (replyTo !== undefined) {
    throw new McpToolError(`Message ${id} is itself a reply in this channel, not a root post.`, {
      hint: `Reply under its root post instead: reply_to "${replyTo}".`,
    });
  }
}

/** The action line's word on "@name"s that are not mentions, so it shows in the one-line summary too. */
export function unmatchedNote(count: number): string {
  if (count === 0) return '';
  return `, with ${count} @name${count === 1 ? ' that is' : 's that are'} not a mention (sent as plain text)`;
}

/**
 * A send that may or may not have landed becomes a `status: "unknown"`
 * result, never an error: an error invites a fresh preview and a second post.
 * Any other failure is a real failure and still throws (`writeOrUnknown`).
 */
function unconfirmedPost(conversation: Target) {
  return (e: WriteOutcomeUnknownError) =>
    untrustedResult({
      status: 'unknown',
      conversation,
      warning:
        `Teams did not confirm this post (${unknownOutcomeReason(e, { sent: 'the post' })}), ` +
        'so it may already be in the conversation. Check the conversation before retrying ' +
        '(teams_list_messages); do not resend blindly.',
    });
}

export function registerSendTools(
  server: McpServer,
  { chatsvc, ...attach }: Pick<TeamsDeps, 'chatsvc'> & AttachOptions,
): void {
  server.registerTool(
    TOOL,
    {
      title: 'Send a Teams message',
      description:
        'Post a message as the signed-in user to any chat or channel, by id (from teams_list_conversations / ' +
        'teams_list_channels) or by name. text is plain text by default: it is escaped, newlines are kept, ' +
        'and :key: shortcodes become emoji: Teams\' animated ones for like, heart, laugh, surprised, sad, angry, smile, ' +
        'wink, cool, hearteyes, fire and party; the plain character for common names (:rocket:, :tada:, :thumbsup:, ' +
        ':eyes:, :white_check_mark:, …) and unicode-style keys (:1f680_rocket:). format "markdown" ' +
        'reads text as Markdown instead: **bold**, *italic*, ~~strike~~, `inline code`, ``` code blocks ```, ' +
        'bulleted (- item) and numbered (1. item) lists, [link text](https://…), blank-line paragraphs and ' +
        'line breaks; raw HTML, headings, quotes and images are escaped and shown as written. By default ' +
        'nothing is quoted. reply_to in a channel posts into that root post\'s thread (a thread reply, no ' +
        'quote); in a chat, reply_to and quote are the same thing: both quote-reply that message, so the ' +
        'post opens with a quote of it. quote quote-replies a message in any conversation. Pass reply_to ' +
        'or quote only when the user asked for a reply or a quote; when the request is ambiguous (they ' +
        'mention a message\'s timestamp, or say "reply" in a chat), ask them whether they want it quoted ' +
        'rather than guessing. A conversation given as a person\'s exact name (either "First Last" or "Last, First") goes to ' +
        'your 1:1 with them even when group chats also match; the preview and result list those other matches ' +
        '(other_matches). It posts only to conversations that exist: for someone you have no 1:1 with yet use ' +
        'teams_create_chat, and a brand-new meeting\'s chat cannot be posted to until it has been opened in Teams (both ' +
        'fail with "No chat or channel matches"). mentions @-mention people: name_in_text must appear ' +
        'in text, and person is an MRI or a display name matched among recent senders (ambiguous names ' +
        `are refused with the candidates). conversation "${SELF_CHAT}" (or "notes" / "self") is the user's own notes self-chat — ` +
        'use it to try this tool without anyone else seeing; other 48: system conversations are refused. ' +
        'Everyone in the conversation sees the post. The result says whether the post was found again by ' +
        'reading the conversation back (verified); status "unknown" means Teams did not confirm it — check ' +
        'the conversation before retrying. attachments sends files with the message (any type, up to 10, each at most ' +
        '100 MiB): in a chat they are uploaded to your OneDrive "Microsoft Teams Chat Files" folder and shared (view) with ' +
        'the chat\'s members; in a channel, to the channel\'s folder of the team\'s SharePoint "Shared Documents". They show ' +
        'as file cards, as when Teams sends a file; text may then be left out. A file that cannot be uploaded or shared ' +
        'stops the send — the message is never posted without its files. ' +
        'A mention\'s person may also be a bare Entra object id, or the id (19:…@thread.tacv2) or exact name of the ' +
        'channel being posted to or of its team, to mention that channel or team. An "@name" in text that no mention ' +
        'covers is sent as plain text and notifies nobody: the preview lists it as unmatched_mentions (with ' +
        'mention_warning) above the text — a warning, not a refusal. ' +
        'format "html" sends a sanitised subset of HTML (tables, links, bold/italic, lists, colspan, color and background-color), ' +
        'and table (headers, rows, colspanRows) appends a real table with a header row, with any format. With markdown, a blank ' +
        'line between paragraphs or above a bold header shows as a gap (header_spacing, default true; counted in the preview as gaps_applied). ' +
        `Ticket keys are auto-linked in markdown when ${LINK_PATTERNS_ENV} is set. mentions: person "everyone" mentions the whole ` +
        'group or meeting chat, "channel" the channel posted to; "all" is refused; a chat member who has not posted yet is found ' +
        'by name through the chat\'s member list. The result gives time (UTC), time_local (tz, else TEAMS_TIME_ZONE), ' +
        'conversation_id and mentions_resolved (who each mention resolved to; a mention of yourself is flagged). ' +
        'A write NEVER goes out on the first call, whatever flags are passed (there is no confirm argument; confirm: true does ' +
        'nothing): the first call returns status "confirmation-required" with the preview, a draftId and a confirmToken and ' +
        'sends nothing. After the user approves, call again with ONLY { confirmToken } — the previewed draft is stored and sent exactly. ' +
        'A confirmToken that expired is renewed with ONLY { draft_id }: a fresh preview of the same draft. ' +
        CONFIRM_FLOW_SENTENCE +
        ' The preview shows the conversation and exactly what would be posted (text and the final html), says in plain words what ' +
        'is quoted (quoting: the sender, time and text, or "none"), warns when reply_to is set, shows each mention ' +
        '(mentions_summary, and per mention its mention_type person|channel|team, resolved name, MRI and, for a person, ' +
        'in_conversation true|false|"unknown"; mention_notes when someone is not a member or a channel is not the one ' +
        'posted to), and lists each attached ' +
        'file (name, size, type, SHA-256, destination) and who gets access; nothing is uploaded until it is confirmed, and ' +
        'a file that changed in between is refused. ' +
        CONFIRM_INJECTION_RULE +
        UNTRUSTED_DESCRIPTION_SUFFIX,
      annotations: toolAnnotations({ readOnly: false, destructive: true, idempotent: false, openWorld: true }),
      _meta: workMeta('send', { aliases: ['message', 'send a message', 'reply', 'tell', 'post', 'chat'] }),
      inputSchema: {
        conversation: z
          .string()
          .min(1)
          .optional()
          .describe(
            `The conversation id (or "${SELF_CHAT}" — also by the name "notes" or "self" — for the self-chat), ` +
              "or a case-insensitive substring of the chat title, channel name, team name or an untitled chat's participant names. " +
              'Required, except when confirming with only confirmToken.',
          ),
        text: z
          .string()
          .min(1)
          .optional()
          .describe(
            'The message: plain text (newlines kept, :key: shortcodes become emoji), or Markdown with format "markdown". ' +
              'May be left out only when attachments are given.',
          ),
        format: formatParam,
        header_spacing: headerSpacingParam,
        table: tableParam,
        tz: tzArg,
        attachments: attachmentsParam,
        reply_to: z
          .string()
          .min(1)
          .optional()
          .describe(
            'A message id. Channel: the root post to reply under (threaded, no quote). Chat: the message to ' +
              'quote-reply — the same as quote. Only when the user asked for a reply or quote.',
          ),
        quote: z.string().min(1).optional().describe('A message id to quote-reply, in any conversation. Only when the user asked for a quote.'),
        mentions: z.array(mentionArg).max(20).optional().describe('People to @-mention in text.'),
        draft_id: draftIdParam,
        confirmToken: confirmTokenParam,
      },
    },
    async (input, ctx) => {
      try {
        const args = resolveDraft(TOOL, input, SEND_CONTENT_KEYS);
        const { conversation, text: givenText, format = 'text', header_spacing, table, tz, attachments, reply_to, quote, mentions, confirmToken } = args;
        if (conversation === undefined) {
          throw new McpToolError('Pass conversation (or confirm a previewed draft with only confirmToken).', { kind: 'unknown' });
        }
        if ((givenText === undefined || givenText === '') && (attachments === undefined || attachments.length === 0) && table === undefined) {
          throw new McpToolError('Pass text or attachments (or a table, or any of them): there is nothing to send.', { kind: 'unknown' });
        }
        resolveTimeZone(tz); // a bad TEAMS_TIME_ZONE fails here, before anything is sent
        const draftId = draftIdOf(TOOL, args);
        const text = givenText ?? '';
        const [me, meName] = await Promise.all([chatsvc.meMri(), chatsvc.meDisplayName()]);
        // A person's name prefers their 1:1 (the other matches are listed in the preview).
        const target = await resolveTarget(chatsvc, conversation, me, 'post to', { preferOneOnOne: true });
        // Every file is read, vetted and hashed on BOTH calls; nothing is uploaded here.
        const plan = attachments !== undefined ? await planAttachments(chatsvc, attach, target, attachments, me) : undefined;
        const inChannel = target.kind === 'channel';

        // In a chat there is no thread to reply under, so reply_to means "quote this".
        let quoteId = quote;
        if (!inChannel && reply_to !== undefined) {
          if (quote !== undefined && quote !== reply_to) {
            throw new McpToolError('reply_to and quote name different messages, and a chat message can quote only one.', {
              hint: 'In a chat, pass just one of them.',
            });
          }
          quoteId = reply_to;
        }
        // A threaded channel reply posts to "<channelId>;messageid=<rootId>" (unverified live; see the plan).
        const postTo = inChannel && reply_to !== undefined ? `${target.id};messageid=${reply_to}` : target.id;

        if (inChannel && reply_to !== undefined) await threadRoot(chatsvc, target.id, reply_to, me);
        const q = quoteId !== undefined ? await quoted(chatsvc, target.id, quoteId) : undefined;
        const senders = once(() => recentSenders(chatsvc, target.id));
        const scope = await mentionScope(chatsvc, me, target, mentions ?? []);
        const people = await resolveMentions(chatsvc, target.id, mentions ?? [], {
          scope,
          senders,
          members: memberNames(chatsvc, me, target),
          target,
        });
        const checked = await checkMentions(chatsvc, {
          target,
          me,
          text,
          mentions: people.map((p, i) => ({ ...p, name_in_text: mentions![i].name_in_text })),
          scope,
          senders,
        });
        const rendered: RenderedMessage =
          text === '' && people.length === 0 && table === undefined
            ? { html: '', mentions: [], gaps: 0, warnings: [] }
            : renderMessageHtml(
                text,
                people.map((p) => p.target),
                format,
                { headerSpacing: header_spacing, linkPatterns: linkPatternsFromEnv(), table },
              );
        const content = (q ? quoteHtml(q) : '') + rendered.html;
        const quoting = quotingLine(q);
        // reply_to is easy to pass by reflex; it changes what is posted, so the preview says so.
        const replyWarning =
          reply_to === undefined
            ? undefined
            : inChannel
              ? `reply_to is set: this posts into the thread under root post ${reply_to}, not as a new post ` +
                'in the channel. Drop reply_to unless the user asked to reply in that thread.'
              : `reply_to is set: in a chat it quote-replies message ${reply_to}, so the post opens with a ` +
                'quote of it (see quoting). Drop reply_to unless the user asked for a quote.';
        const properties = {
          ...(rendered.mentions.length > 0 ? { mentions: mentionsProperty(rendered.mentions) } : {}),
          ...(q ? { qtdMsgs: qtdMsgsProperty(q) } : {}),
        };

        // What is bound and previewed: the body minus the parts minted at send
        // time (clientmessageid, timestamps), which differ on every call and
        // would otherwise refuse every phase-2 call as changed.
        const draft = buildSendBody({ conversationId: postTo, meMri: me, meName, content, clientmessageid: '', now: new Date(0), ...properties });
        const { clientmessageid: _id, composetime: _c, originalarrivaltime: _o, ...bound } = draft;
        const path = `/users/ME/conversations/${encodeURIComponent(postTo)}/messages`;

        const gate = await confirmWrite(ctx, {
          tool: TOOL,
          action: 'chat.send_message',
          message: 'Review and confirm this Teams message before it is posted:',
          // The title is someone else's text: JSON-quoted so it cannot break out of its quotes.
          summary:
            `Post a message to ${target.kind} ${JSON.stringify(target.title)}` +
            (q ? `, quoting ${JSON.stringify(q.senderName)}` : ', no quote') +
            (inChannel && reply_to !== undefined ? `, in the thread under ${reply_to}` : '') +
            (plan ? `, with ${plan.files.length} attached file${plan.files.length === 1 ? '' : 's'}` : '') +
            unmatchedNote(checked.unmatched),
          // The signed-in user, so an approval minted under one account never posts as another.
          account: me,
          target: postTo,
          request: { method: 'POST', path, body: bound },
          // The conversation title, the quoted message and the resolved names
          // are written by other people, so each is fenced as a read tool's
          // result is; `text` is the caller's own.
          preview: {
            conversation: untrustedField(target),
            quoting,
            ...(replyWarning ? { warning: replyWarning } : {}),
            // Mention warnings sit ABOVE the text, where they are read first.
            ...checked.above,
            ...(rendered.warnings.length > 0 ? { warnings: rendered.warnings } : {}),
            text,
            format,
            // The final HTML as it will be posted: spacers, links and tables show here.
            html: content,
            ...(format === 'markdown' ? { gaps_applied: rendered.gaps } : {}),
            draft_id: draftId,
            confirm_note: draftNote(draftId),
            ...(inChannel && reply_to !== undefined ? { thread_root: reply_to } : {}),
            ...(people.length > 0 ? { mentions: untrustedField(checked.mentions) } : {}),
            ...(q
              ? { quoted_message: untrustedField({ id: q.id, sender: q.senderName, preview: clipText(q.text, PREVIEW_CHARS) }) }
              : {}),
            ...(plan ? plan.preview : {}),
            note:
              'clientmessageid and the timestamps are filled in when the message is posted' +
              (plan ? '; properties.files is filled with the file cards once the files are uploaded.' : '.'),
          },
          confirmToken,
        });
        if (gate) {
          rememberDraft(TOOL, args, gate);
          return withRenewal(TOOL, gate, draftId);
        }
        forgetDraft(confirmToken);

        // Confirmed: upload and share every file first. Any failure throws, so
        // the message is never posted without its files.
        const uploaded = plan ? await deliverAttachments(attach, plan) : [];

        const clientmessageid = newClientMessageId();
        const body = buildSendBody({
          conversationId: postTo,
          meMri: me,
          meName,
          content,
          clientmessageid,
          now: new Date(),
          ...properties,
          ...(uploaded.length > 0 ? { files: filesProperty(uploaded) } : {}),
        });
        const sent = await writeOrUnknown(() => chatsvc.sendMessage(postTo, body), unconfirmedPost(target));
        if (!sent.ok) return sent.result;

        // Read back: a channel lists its thread replies, so read the channel itself.
        let found: string | undefined;
        let foundAt: string | undefined;
        let readBackFailed = false;
        try {
          const recent = await chatsvc.getMessages(target.id, { max: READBACK_MESSAGES });
          const hit = recent.find((m) => m.clientmessageid === clientmessageid);
          found = hit?.id;
          foundAt = hit?.originalarrivaltime ?? hit?.composetime;
        } catch {
          readBackFailed = true;
        }
        const verified = found !== undefined;
        const message_id = sent.value.id ?? found;
        const files = plan ? await attachmentResult(plan, uploaded) : {};
        return untrustedResult({
          status: 'sent',
          conversation: target,
          conversation_id: target.id,
          ...(message_id !== undefined ? { message_id } : {}),
          // When it was posted: Teams' own arrival time when read back, else the time it was sent.
          ...actionTime(foundAt !== undefined && !Number.isNaN(Date.parse(foundAt)) ? foundAt : body.composetime, tz),
          ...(checked.mentions.length > 0 ? { mentions_resolved: checked.mentions } : {}),
          ...files,
          verified,
          ...(verified
            ? {}
            : {
                warning: readBackFailed
                  ? 'Teams accepted the post, but reading the conversation back failed — check it before posting again.'
                  : 'Teams accepted the post, but it was not among the newest messages on reading back — check the conversation before posting again.',
              }),
        });
      } catch (err) {
        throw wrapApiError(err, 'send the message');
      }
    },
  );
}
