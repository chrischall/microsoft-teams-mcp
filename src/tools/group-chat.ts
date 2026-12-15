/**
 * Group-chat housekeeping through the chat-service thread API (verified live
 * 2026-11-09): `teams_rename_chat` sets a group chat's topic,
 * `teams_add_chat_members` adds people to it, `teams_remove_chat_members`
 * takes people out of it and `teams_create_group_chat` starts a new one.
 *
 * Creating is the odd one out: it is NOT idempotent (each call makes another
 * chat, and a chat cannot be deleted), so an unconfirmed create is reported
 * as `unknown` with a warning never to retry blindly — there is no id to read
 * back. A confirmed one is read back like the others.
 *
 * Each is gated by `confirmWrite` as `teams_react` is: Teams posts a notice
 * in the chat for every change, so everyone in it sees what was done. All
 * three are idempotent (the same name, an existing member, an absent member
 * change nothing); only removal is declared destructive — it takes someone's
 * access to the chat away.
 *
 * Only group chats are touched: a 1:1 cannot take more people, a meeting
 * chat's roster follows its meeting, a channel's follows its team, and the
 * self-chat has no one else in it.
 *
 * People are resolved before anything is previewed — every one, or the call
 * is refused (`people.ts`): MRIs as given, names from the user's chats first,
 * then (and email addresses always) from the directory through Substrate. The
 * preview shows each person's source and, for a directory hit, their email,
 * so the user sees exactly who is meant. After the writes the thread is read back once and
 * each change looked for; a write Teams did not confirm (a timeout, a dropped
 * connection, a 5xx) is settled by that read-back, as for a reaction.
 */
import type { McpServer } from '@modelcontextprotocol/server';
import { z } from 'zod';
import {
  CONFIRM_FLOW_SENTENCE,
  CONFIRM_INJECTION_RULE,
  confirmTokenParam,
  confirmWrite,
  McpToolError,
  messageOf,
  toolAnnotations,
  writeOutcomeStatus,
  WriteOutcomeUnknownError,
} from '@chrischall/mcp-utils';
import type { ChatServiceClient, RawMessage, RawThread } from '../chatsvc.js';
import type { TeamsDeps } from '../deps.js';
import { UNTITLED_GROUP_TITLE } from '../model.js';
import {
  buildSendBody,
  mentionRanges,
  mentionsProperty,
  newClientMessageId,
  renderMessageHtml,
  type MessageFormat,
} from '../compose.js';
import { wrapApiError } from './errors.js';
import { workMeta } from './hints.js';
import {
  knownPeople,
  MRI,
  normaliseName,
  resolvePeople,
  type CallerIds,
  type PeopleDirectory,
  type ResolvedPerson,
} from './people.js';
import { formatParam, mentionArg, resolveTarget, SELF_CHAT, unmatchedNote, type Target } from './send.js';
import { unmatchedMentions } from './mention-check.js';
import { THIRD_PARTY_NAMES_NOTE } from './untrusted.js';
import { untrustedField, untrustedResult, UNTRUSTED_DESCRIPTION_SUFFIX } from './untrusted.js';

const RENAME = 'teams_rename_chat';
const ADD = 'teams_add_chat_members';
const REMOVE = 'teams_remove_chat_members';
const CREATE = 'teams_create_group_chat';

/** Most people one call adds or removes. */
const MAX_PEOPLE = 20;

const KIND_LABELS: Readonly<Record<string, string>> = {
  oneOnOne: 'a 1:1 chat',
  meeting: 'a meeting chat',
  channel: 'a channel',
  self: 'your notes self-chat',
};

const conversationParam = z
  .string()
  .min(1)
  .describe(
    'The group chat: its id (from teams_list_conversations), or a case-insensitive substring of its title or ' +
      "an untitled chat's participant names.",
  );

/** How a person may be named, for a `people` parameter; `local` says where a name is matched before the directory. */
function peopleParamText(local: string): string {
  return (
    'each an MRI (8:orgid:…), a bare Entra object id, an email address (looked up in your organisation\'s ' +
    'directory), or a display name ("Greg King" and "King, Greg" are the same) matched among ' +
    `${local}, then — only if no one there matches — in the directory.`
  );
}

const peopleParam = z
  .array(z.string().trim().min(1))
  .min(1)
  .max(MAX_PEOPLE)
  .describe(`Who: ${peopleParamText('the other people of your 1:1 chats and recent senders in this chat')}`);

/**
 * The resolver hook (`people.ts`): ids the caller already looked up elsewhere,
 * so a person not in the user's chats needs no directory search — and so no
 * Substrate token captured from the browser.
 */
export const idsParam = z
  .record(z.string(), z.string().trim().min(1))
  .optional()
  .describe(
    'Optional ids you already looked up elsewhere (e.g. the Outlook MCP\'s people list), keyed by the exact people ' +
      'entry → an MRI (8:orgid:…) or bare Entra object id. Used for a name not found in your chats, and for an ' +
      'email, BEFORE the directory is searched; one that names someone other than the chat match is refused.',
  );

/** The description's sentence on naming people; `local` says where a name is matched before the directory. */
function peopleSentence(local: string): string {
  return (
    'people are MRIs (8:orgid:…), bare Entra object ids, email addresses, or display names, resolved in this ' +
    `order: an id as given; a name matched (ignoring case, "First Last" or "Last, First") among ${local}; ` +
    'the ids argument (ids you looked up elsewhere, e.g. the Outlook MCP\'s people list — also for an email); ' +
    "and only then the organisation's directory, where the one person with exactly that name is taken (or the " +
    "only suggestion, when the name is whole words of it) and an email must be exactly one person's email or " +
    'UPN. Nothing is guessed: an ambiguous or unknown person refuses the whole call, listing candidates, naming ' +
    'which people DID resolve, with a stable error code (person_ambiguous, person_not_found, ' +
    'directory_unavailable, …). The directory needs the Substrate search token, captured only while the call ' +
    'waits: if it is not held (teams_token_status), the user must run a search in the Teams search box within ' +
    'the window after the call starts — so prefer passing an Entra id or using ids. '
  );
}

const PEOPLE_SENTENCE = peopleSentence(
  "the other person of each of the user's 1:1 chats and the chat's recent senders",
);

/** The conversation, refused unless it is a group chat. `doing` words the refusal ("renamed"). */
async function groupChat(chatsvc: ChatServiceClient, conversation: string, me: string, doing: string): Promise<Target> {
  const target = await resolveTarget(chatsvc, conversation, me, `change`);
  if (target.kind === 'group') return target;
  const what = KIND_LABELS[target.kind] ?? `a ${target.kind}`;
  throw new McpToolError(
    `${JSON.stringify(target.title)} is ${what}, not a group chat: only a group chat can be ${doing}.`,
    {
      hint:
        target.kind === 'oneOnOne'
          ? 'A 1:1 cannot take more people or a name; start a group chat in Teams instead.'
          : 'Pass a group chat (kind "group" in teams_list_conversations).',
    },
  );
}

/** Why Teams did not confirm a write, for a warning. */
export function unconfirmedWhy(e: WriteOutcomeUnknownError): string {
  const status = writeOutcomeStatus(e);
  return e.timedOut ? 'it did not answer in time' : status !== undefined ? `it answered HTTP ${status}` : 'the connection dropped';
}

/** The thread's members' MRIs, lower-cased. */
function memberSet(thread: RawThread): Set<string> {
  return new Set((thread.members ?? []).map((m) => m.id.toLowerCase()));
}

/** A person as a preview or a result shows them: where they were found and, from the directory, their email. */
export function shown(p: ResolvedPerson): ResolvedPerson {
  return {
    person: p.person,
    mri: p.mri,
    ...(p.name !== undefined ? { name: p.name } : {}),
    source: p.source,
    ...(p.email !== undefined ? { email: p.email } : {}),
  };
}

/**
 * People resolved and de-duplicated by MRI (the first naming of each kept).
 * Names are matched among the user's 1:1s and, given `conversationId`, that
 * chat's recent senders; with none (a chat not yet made), the 1:1s only.
 */
async function resolveFor(
  chatsvc: ChatServiceClient,
  directory: PeopleDirectory,
  me: string,
  conversationId: string | undefined,
  people: readonly string[],
  ids: CallerIds = {},
): Promise<ResolvedPerson[]> {
  const known = await knownPeople(chatsvc, me, conversationId);
  const seen = new Set<string>();
  return (await resolvePeople(people, known, directory, ids)).filter((p) => {
    const key = p.mri.toLowerCase();
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
}

type MemberStatus = 'added' | 'removed' | 'already_member' | 'not_member' | 'unknown' | 'failed';

interface MemberResult extends ResolvedPerson {
  status: MemberStatus;
  verified?: boolean | null;
  error?: string;
}

/**
 * Run one write per person, read the thread back once, and report each:
 * `done` (shown, or Teams confirmed it — `verified` saying whether the
 * read-back showed it, null when the read-back failed), `unknown` (Teams did
 * not confirm and the read-back does not show it) or `failed` (refused).
 */
async function applyMemberChanges(
  chatsvc: ChatServiceClient,
  threadId: string,
  people: readonly ResolvedPerson[],
  write: (mri: string) => Promise<void>,
  done: 'added' | 'removed',
): Promise<{ results: MemberResult[]; warning?: string }> {
  const outcomes: { p: ResolvedPerson; unconfirmed?: WriteOutcomeUnknownError; error?: string }[] = [];
  for (const p of people) {
    try {
      await write(p.mri);
      outcomes.push({ p });
    } catch (e) {
      if (e instanceof WriteOutcomeUnknownError) outcomes.push({ p, unconfirmed: e });
      else outcomes.push({ p, error: messageOf(e) });
    }
  }

  let members: Set<string> | undefined;
  try {
    members = memberSet(await chatsvc.getThread(threadId));
  } catch {
    members = undefined;
  }
  const changed = (mri: string) => {
    const present = members?.has(mri.toLowerCase());
    return present === undefined ? null : done === 'added' ? present : !present;
  };

  const notes: string[] = [];
  const results: MemberResult[] = outcomes.map(({ p, unconfirmed, error }) => {
    if (error !== undefined) return { ...shown(p), status: 'failed', error };
    const verified = changed(p.mri);
    if (unconfirmed !== undefined && verified !== true) {
      notes.push(
        `Teams did not confirm the change for ${p.mri} (${unconfirmedWhy(unconfirmed)}), and reading the chat back ` +
          `${verified === null ? 'failed' : `did not show it ${done}`}.`,
      );
      return { ...shown(p), status: 'unknown', verified: verified ?? false };
    }
    if (unconfirmed !== undefined) {
      notes.push(`Teams did not confirm the change for ${p.mri}, but reading the chat back shows it ${done}.`);
    } else if (verified === false) {
      notes.push(`Teams accepted the change for ${p.mri}, but reading the chat back did not show it ${done}.`);
    }
    return { ...shown(p), status: done, verified };
  });

  if (members === undefined) notes.push('Teams accepted the changes, but reading the chat back failed.');
  if (results.some((r) => r.status === 'failed')) notes.push("Some changes failed: see each person's error.");
  if (notes.length === 0) return { results };
  return {
    results,
    warning:
      `${notes.join(' ')} Check the chat before retrying — running this tool again is safe: anyone already ` +
      `${done === 'added' ? 'in the chat is reported as already_member' : 'gone is reported as not_member'} and not written again.`,
  };
}

/** Recent messages read back to find the first message by its clientmessageid. */
const READBACK_MESSAGES = 50;

/** How long a chat created without its first message is remembered for a send-only retry (24 h). */
const PENDING_TTL_MS = 24 * 60 * 60 * 1000;

/**
 * Chats `teams_create_group_chat` created whose first message did not go
 * through, keyed by who is in them and the topic (`pendingKey`). A repeat of
 * the same call then only SENDS, to this conversation id — it never creates a
 * second chat (chats cannot be deleted). Process memory only; cleared once the
 * message is sent, or after a day.
 */
const pendingFirstMessages = new Map<string, { id: string; title: string; at: number; outcome: 'failed' | 'unknown' }>();

/** Forget every pending first message (tests). */
export function resetPendingFirstMessages(): void {
  pendingFirstMessages.clear();
}

function pendingKey(me: string, mris: readonly string[], topic: string | undefined): string {
  return JSON.stringify([me.toLowerCase(), [...mris].map((m) => m.toLowerCase()).sort(), topic ?? '']);
}

function pendingFor(key: string): { id: string; title: string; at: number; outcome: 'failed' | 'unknown' } | undefined {
  const p = pendingFirstMessages.get(key);
  if (p !== undefined && Date.now() - p.at > PENDING_TTL_MS) {
    pendingFirstMessages.delete(key);
    return undefined;
  }
  return p;
}

export interface FirstMessage {
  text: string;
  format: MessageFormat;
  /** The rendered HTML, exactly as posted. */
  content: string;
  /** `properties.mentions`, a JSON string (`'[]'` for none). */
  mentions: string;
  /** Each mention as previewed, and the MRI it resolved to. */
  shown: { name_in_text: string; person: string; name?: string; mri: string }[];
  /** "@name"s in the text that no mention covers (sent as plain text), as written. */
  unmatched: string[];
}

/**
 * Each mention resolved against the NEW chat's members (never recent senders —
 * there are none yet): an MRI that is a member, else a member whose name (or
 * the people entry that named them) equals `person` (normalised, "Last, First"
 * either way), else contains it. None or several is refused with a stable code.
 */
function resolveMemberMentions(
  mentions: readonly { name_in_text: string; person: string }[],
  members: readonly ResolvedPerson[],
  chat: string,
): FirstMessage['shown'] {
  const list = (ms: readonly ResolvedPerson[]) =>
    ms.map((m) => `${JSON.stringify(m.name ?? m.person)} (${m.mri})`).join('; ');
  return mentions.map(({ name_in_text, person }) => {
    const p = person.trim();
    let found: ResolvedPerson[];
    if (MRI.test(p)) {
      found = members.filter((m) => m.mri.toLowerCase() === p.toLowerCase());
    } else {
      const q = normaliseName(p);
      const names = (m: ResolvedPerson) => [m.name, m.person].filter((n): n is string => n !== undefined).map(normaliseName);
      const exact = members.filter((m) => names(m).includes(q));
      found = exact.length > 0 ? exact : members.filter((m) => names(m).some((n) => n.includes(q)));
    }
    if (found.length === 1) {
      const m = found[0];
      return { name_in_text, person, ...(m.name !== undefined ? { name: m.name } : {}), mri: m.mri };
    }
    if (found.length > 1) {
      throw new McpToolError(
        `The mention of "${person}" matches ${found.length} members of ${chat}: ${list(found)}. ${THIRD_PARTY_NAMES_NOTE} ` +
          '(error code: mention_ambiguous)',
        { hint: 'Pass the MRI of the member to mention as person.' },
      );
    }
    throw new McpToolError(
      `The mention of "${person}" matches no member of ${chat}. Members: ${list(members)}. ${THIRD_PARTY_NAMES_NOTE} ` +
        '(error code: mention_no_member)',
      { hint: 'Mention only people in people: pass their display name or MRI as person, or add them to people.' },
    );
  });
}

/** Render the first message as it will be posted, with its mentions resolved against the members. */
export function firstMessage(
  text: string,
  format: MessageFormat,
  mentions: readonly { name_in_text: string; person: string }[],
  members: readonly ResolvedPerson[],
  /** How a refusal names the chat. */
  chat = 'the new chat',
): FirstMessage {
  const shown = resolveMemberMentions(mentions, members, chat);
  const targets = shown.map((m) => ({ text: m.name_in_text, mri: m.mri }));
  const rendered = renderMessageHtml(text, targets, format);
  // The new chat's members are the only names a multi-word "@name" can mean here.
  const known = members.flatMap((m) => [m.name, m.person].filter((n): n is string => n !== undefined && !MRI.test(n)));
  return {
    text,
    format,
    content: rendered.html,
    mentions: rendered.mentions.length > 0 ? mentionsProperty(rendered.mentions) : '[]',
    shown,
    unmatched: unmatchedMentions(text, mentionRanges(text, targets), known),
  };
}

/**
 * The mention fields that go ABOVE the first message's text in the preview,
 * as teams_send_message shows them: a warning (never a refusal) for an
 * "@name" no mention covers, and a one-line summary of who is mentioned.
 */
export function mentionAbove(msg: FirstMessage): Record<string, unknown> {
  const n = msg.unmatched.length;
  return {
    ...(n > 0
      ? {
          unmatched_mentions: msg.unmatched,
          mention_warning:
            `${msg.unmatched.join(', ')} ${n === 1 ? 'is' : 'are'} written as plain text: no mention names ` +
            `${n === 1 ? 'it' : 'them'}, so nobody is notified. To mention, add to mentions (name_in_text, and ` +
            'person: a member of the chat); otherwise it is sent as written.',
        }
      : {}),
    ...(msg.shown.length > 0
      ? { mentions_summary: 'Mentions: ' + msg.shown.map((m) => JSON.stringify(m.name ?? m.person)).join(', ') }
      : {}),
  };
}

/** What a first-message post came to. */
export type PostOutcome =
  | { status: 'sent'; message_id?: string; time: string; verified: boolean; warning?: string }
  | { status: 'failed'; error: string }
  | { status: 'unknown'; reason: string };

/**
 * Post the first message to `conversationId` — the id Teams returned for the
 * new chat, never a name lookup — and look for it again by its clientmessageid.
 */
export async function postFirstMessage(
  chatsvc: ChatServiceClient,
  conversationId: string,
  me: string,
  msg: FirstMessage,
  /** Wraps the POST alone (a retry on a refusal); never the read-back. */
  attempt: <T>(write: () => Promise<T>) => Promise<T> = (write) => write(),
): Promise<PostOutcome> {
  const meName = await chatsvc.meDisplayName().catch(() => '');
  const clientmessageid = newClientMessageId();
  const body = buildSendBody({
    conversationId,
    meMri: me,
    meName,
    content: msg.content,
    clientmessageid,
    now: new Date(),
    ...(msg.mentions !== '[]' ? { mentions: msg.mentions } : {}),
  });
  let sentId: string | undefined;
  try {
    sentId = (await attempt(() => chatsvc.sendMessage(conversationId, body))).id;
  } catch (e) {
    if (e instanceof WriteOutcomeUnknownError) return { status: 'unknown', reason: unconfirmedWhy(e) };
    return { status: 'failed', error: messageOf(e) };
  }
  let found: RawMessage | undefined;
  let readBackFailed = false;
  try {
    found = (await chatsvc.getMessages(conversationId, { max: READBACK_MESSAGES })).find((m) => m.clientmessageid === clientmessageid);
  } catch {
    readBackFailed = true;
  }
  const message_id = sentId ?? found?.id;
  const verified = found !== undefined;
  return {
    status: 'sent',
    ...(message_id !== undefined ? { message_id } : {}),
    time: found?.originalarrivaltime ?? found?.composetime ?? body.composetime,
    verified,
    ...(verified
      ? {}
      : {
          warning: readBackFailed
            ? 'Teams accepted the message, but reading the chat back failed — check it before posting again.'
            : 'Teams accepted the message, but it was not found on reading the chat back — check it before posting again.',
        }),
  };
}

/** What a "partial" result warns: the chat exists; how to send the message without making another. */
function partialWarning(outcome: Exclude<PostOutcome, { status: 'sent' }>): string {
  const why =
    outcome.status === 'unknown'
      ? `Teams did not confirm the first message (${outcome.reason}), so it may already be in the chat — check it with ` +
        'teams_list_messages (conversation: the id above) before sending it again.'
      : `The first message failed: ${outcome.error}.`;
  return (
    `The group chat WAS created (conversation id above), but ${why} To send the message, run retry ` +
    '(teams_send_message to that conversation id). Do NOT call teams_create_group_chat again to retry — the chat ' +
    'already exists (a repeat of the same call would only send to it).'
  );
}

/** A send-only retry, ready to run: teams_send_message to the created chat, mentions by MRI. */
function retryCall(conversationId: string, msg: FirstMessage) {
  return {
    tool: 'teams_send_message',
    arguments: {
      conversation: conversationId,
      text: msg.text,
      format: msg.format,
      ...(msg.shown.length > 0 ? { mentions: msg.shown.map((m) => ({ name_in_text: m.name_in_text, person: m.mri })) } : {}),
    },
  };
}

export function registerGroupChatTools(
  server: McpServer,
  { chatsvc, substrate }: Pick<TeamsDeps, 'chatsvc' | 'substrate'>,
): void {
  server.registerTool(
    RENAME,
    {
      title: 'Rename a Teams group chat',
      description:
        "Rename a group chat (set its topic) as the signed-in user. conversation is the chat's id or name as for " +
        `teams_list_messages; only group chats can be renamed — 1:1s, meeting chats, channels and the self-chat ` +
        `(${SELF_CHAT}) are refused. Teams posts a notice in the chat that the user renamed it, so everyone in it ` +
        'sees the change. Renaming to the current name changes nothing and asks for no confirmation. The result ' +
        'says whether reading the chat back showed the new name (verified); status "unknown" means Teams did not ' +
        'confirm the change and the read-back did not show it — check the chat before retrying. ' +
        CONFIRM_FLOW_SENTENCE +
        ' The preview shows the chat, its current name and the new one. ' +
        CONFIRM_INJECTION_RULE +
        UNTRUSTED_DESCRIPTION_SUFFIX,
      annotations: toolAnnotations({ readOnly: false, destructive: false, idempotent: true, openWorld: true }),
      _meta: workMeta('send', { aliases: ['rename chat', 'rename', 'chat name', 'topic', 'set topic'] }),
      inputSchema: {
        conversation: conversationParam,
        name: z.string().trim().min(1).describe('The new name for the chat (surrounding spaces are trimmed).'),
        confirmToken: confirmTokenParam,
      },
    },
    async ({ conversation, name, confirmToken }, ctx) => {
      try {
        const me = await chatsvc.meMri();
        const target = await groupChat(chatsvc, conversation, me, 'renamed');
        const current = (await chatsvc.getThread(target.id)).properties?.topic ?? '';
        if (current === name) {
          return untrustedResult({ status: 'unchanged', conversation: target, name });
        }

        const path = `/threads/${encodeURIComponent(target.id)}/properties?name=topic`;
        const gate = await confirmWrite(ctx, {
          tool: RENAME,
          action: 'chat.rename',
          message: 'Review and confirm this group chat rename before it is made:',
          // The title is someone else's text: JSON-quoted so it cannot break out of its quotes.
          summary: `Rename group chat ${JSON.stringify(target.title)} to ${JSON.stringify(name)}`,
          // The signed-in user, so an approval minted under one account never acts as another.
          account: me,
          target: target.id,
          request: { method: 'PUT', path, body: { topic: name } },
          // The title and the current name are set by other people, so each is fenced.
          preview: {
            conversation: untrustedField(target),
            current_name: untrustedField(current),
            new_name: name,
            note: 'Teams posts a notice in the chat that you renamed it.',
          },
          confirmToken,
        });
        if (gate) return gate;

        let unconfirmed: WriteOutcomeUnknownError | undefined;
        try {
          await chatsvc.setTopic(target.id, name);
        } catch (e) {
          if (!(e instanceof WriteOutcomeUnknownError)) throw e;
          unconfirmed = e;
        }

        let verified: boolean | null = false;
        try {
          verified = (await chatsvc.getThread(target.id)).properties?.topic === name;
        } catch {
          verified = null;
        }
        const base = { conversation: target, previous_name: current, name };

        if (unconfirmed !== undefined && verified !== true) {
          return untrustedResult({
            status: 'unknown',
            ...base,
            verified: verified ?? false,
            warning:
              `Teams did not confirm this rename (${unconfirmedWhy(unconfirmed)}), and reading the chat back ` +
              `${verified === null ? 'failed' : 'did not show the new name'} — check the chat (teams_list_conversations) ` +
              'before retrying; renaming again to the same name is harmless.',
          });
        }
        let warning: string | undefined;
        if (unconfirmed !== undefined) {
          warning = 'Teams did not confirm this rename, but reading the chat back shows the new name.';
        } else if (verified === null) {
          warning = 'Teams accepted the rename, but reading the chat back failed — check the chat (teams_list_conversations).';
        } else if (!verified) {
          warning = 'Teams accepted the rename, but reading the chat back did not show the new name — check the chat (teams_list_conversations).';
        }
        return untrustedResult({ status: 'renamed', ...base, verified, ...(warning !== undefined ? { warning } : {}) });
      } catch (err) {
        throw wrapApiError(err, 'rename the chat');
      }
    },
  );

  server.registerTool(
    ADD,
    {
      title: 'Add people to a Teams group chat',
      description:
        'Add people to a group chat as the signed-in user, as ordinary members. conversation is the chat\'s id or ' +
        'name as for teams_list_messages; only group chats take people — 1:1s, meeting chats, channels and the ' +
        `self-chat are refused. ${PEOPLE_SENTENCE}People already in the chat are reported as already_member and ` +
        'not written; if everyone is, nothing is asked or changed. Teams posts a notice in the chat for each person ' +
        'added, and they can read the chat\'s history as Teams allows. The result lists each person: added, ' +
        'already_member, unknown (Teams did not confirm and reading the chat back does not show them — check ' +
        'before retrying) or failed (with the error). ' +
        CONFIRM_FLOW_SENTENCE +
        ' The preview shows the chat and exactly who would be added — each with their source (id, chat, caller or ' +
        'directory) and, from the directory, their email — so the user can check it is the right person. ' +
        CONFIRM_INJECTION_RULE +
        UNTRUSTED_DESCRIPTION_SUFFIX,
      annotations: toolAnnotations({ readOnly: false, destructive: false, idempotent: true, openWorld: true }),
      _meta: workMeta('send', { aliases: ['add people', 'add to chat', 'invite', 'add members', 'members'] }),
      inputSchema: {
        conversation: conversationParam,
        people: peopleParam,
        ids: idsParam,
        confirmToken: confirmTokenParam,
      },
    },
    async ({ conversation, people, ids, confirmToken }, ctx) => {
      try {
        const me = await chatsvc.meMri();
        const target = await groupChat(chatsvc, conversation, me, 'given more people');
        const resolved = await resolveFor(chatsvc, substrate, me, target.id, people, ids);
        const members = memberSet(await chatsvc.getThread(target.id));
        const already = resolved.filter((p) => members.has(p.mri.toLowerCase()));
        const toAdd = resolved.filter((p) => !members.has(p.mri.toLowerCase()));
        const alreadyResults: MemberResult[] = already.map((p) => ({ ...shown(p), status: 'already_member' }));
        if (toAdd.length === 0) {
          return untrustedResult({ status: 'unchanged', conversation: target, results: alreadyResults });
        }

        const gate = await confirmWrite(ctx, {
          tool: ADD,
          action: 'chat.add_members',
          message: 'Review and confirm who is added to this group chat:',
          summary: `Add ${toAdd.length} ${toAdd.length === 1 ? 'person' : 'people'} to group chat ${JSON.stringify(target.title)}`,
          account: me,
          target: target.id,
          request: {
            method: 'PUT',
            path: `/threads/${encodeURIComponent(target.id)}/members`,
            body: { members: toAdd.map((p) => ({ id: p.mri, role: 'User' })) },
          },
          // The title and the resolved names are set by other people, so each is fenced.
          preview: {
            conversation: untrustedField(target),
            add: untrustedField(toAdd.map(shown)),
            ...(already.length > 0 ? { already_members: untrustedField(already.map(shown)) } : {}),
            note:
              'Sent as one PUT /threads/{id}/members/{mri} with {"role":"User"} per person. Teams posts a notice in ' +
              'the chat for each person added.',
          },
          confirmToken,
        });
        if (gate) return gate;

        const { results, warning } = await applyMemberChanges(
          chatsvc,
          target.id,
          toAdd,
          (mri) => chatsvc.addMember(target.id, mri, 'User'),
          'added',
        );
        return untrustedResult({
          status: 'done',
          conversation: target,
          results: orderAs(resolved, [...results, ...alreadyResults]),
          ...(warning !== undefined ? { warning } : {}),
        });
      } catch (err) {
        throw wrapApiError(err, 'add people to the chat');
      }
    },
  );

  server.registerTool(
    REMOVE,
    {
      title: 'Remove people from a Teams group chat',
      description:
        'Remove people from a group chat as the signed-in user. conversation is the chat\'s id or name as for ' +
        'teams_list_messages; only group chats are changed — 1:1s, meeting chats, channels and the self-chat are ' +
        `refused, and so is removing the signed-in user (leave the chat in Teams instead). ${PEOPLE_SENTENCE}` +
        'People not in the chat are reported as not_member and not written; if no one is, nothing is asked or ' +
        'changed. Teams posts a notice in the chat for each person removed, and they lose access to it. The ' +
        'result lists each person: removed, not_member, unknown (Teams did not confirm and reading the chat back ' +
        'still shows them — check before retrying) or failed (with the error). ' +
        CONFIRM_FLOW_SENTENCE +
        ' The preview shows the chat and exactly who would be removed — each with their source (id, chat, caller or ' +
        'directory) and, from the directory, their email. ' +
        CONFIRM_INJECTION_RULE +
        UNTRUSTED_DESCRIPTION_SUFFIX,
      annotations: toolAnnotations({ readOnly: false, destructive: true, idempotent: true, openWorld: true }),
      _meta: workMeta('send', { aliases: ['remove people', 'remove from chat', 'kick', 'remove members', 'members'] }),
      inputSchema: {
        conversation: conversationParam,
        people: peopleParam,
        ids: idsParam,
        confirmToken: confirmTokenParam,
      },
    },
    async ({ conversation, people, ids, confirmToken }, ctx) => {
      try {
        const me = await chatsvc.meMri();
        const target = await groupChat(chatsvc, conversation, me, 'changed');
        const resolved = await resolveFor(chatsvc, substrate, me, target.id, people, ids);
        const self = resolved.find((p) => p.mri.toLowerCase() === me.toLowerCase());
        if (self !== undefined) {
          throw new McpToolError(`Refusing to remove you (the signed-in user, "${self.person}") from the chat.`, {
            hint: 'To leave a group chat, use Leave in Teams. Remove the others by passing them without yourself.',
          });
        }
        const members = memberSet(await chatsvc.getThread(target.id));
        const toRemove = resolved.filter((p) => members.has(p.mri.toLowerCase()));
        const absent: MemberResult[] = resolved
          .filter((p) => !members.has(p.mri.toLowerCase()))
          .map((p) => ({ ...shown(p), status: 'not_member' }));
        if (toRemove.length === 0) {
          return untrustedResult({ status: 'unchanged', conversation: target, results: absent });
        }

        const gate = await confirmWrite(ctx, {
          tool: REMOVE,
          action: 'chat.remove_members',
          message: 'Review and confirm who is removed from this group chat:',
          summary:
            `Remove ${toRemove.length} ${toRemove.length === 1 ? 'person' : 'people'} from group chat ` +
            JSON.stringify(target.title),
          account: me,
          target: target.id,
          request: {
            method: 'DELETE',
            path: `/threads/${encodeURIComponent(target.id)}/members`,
            body: { members: toRemove.map((p) => p.mri) },
          },
          preview: {
            conversation: untrustedField(target),
            remove: untrustedField(toRemove.map(shown)),
            ...(absent.length > 0 ? { not_members: untrustedField(absent.map(shown)) } : {}),
            note:
              'Sent as one DELETE /threads/{id}/members/{mri} per person. Teams posts a notice in the chat for each ' +
              'person removed.',
          },
          confirmToken,
        });
        if (gate) return gate;

        const { results, warning } = await applyMemberChanges(
          chatsvc,
          target.id,
          toRemove,
          (mri) => chatsvc.removeMember(target.id, mri),
          'removed',
        );
        return untrustedResult({
          status: 'done',
          conversation: target,
          results: orderAs(resolved, [...results, ...absent]),
          ...(warning !== undefined ? { warning } : {}),
        });
      } catch (err) {
        throw wrapApiError(err, 'remove people from the chat');
      }
    },
  );

  server.registerTool(
    CREATE,
    {
      title: 'Create a Teams group chat',
      description:
        'Start a new group chat as the signed-in user with 2–20 other people, optionally named (topic). The user ' +
        'is always included (listing them is ignored), as are duplicates; fewer than two other people is refused — ' +
        'one other person is a 1:1, which teams_create_chat starts. ' +
        peopleSentence("the other person of each of the user's 1:1 chats") +
        'Everyone added sees the chat at once in their chat list, and it cannot be deleted afterwards — only ' +
        'left. Optionally post the first message in the same action: message (with format text|markdown and ' +
        'mentions, as for teams_send_message, except that each mention\'s person must be one of the new chat\'s ' +
        'members — by display name or MRI; one matching none or several is refused). The chat is created first ' +
        'and the message is then posted to the conversation id Teams returned (never looked up by name). ' +
        'Without message nothing is sent; teams_send_message can post later with the new conversation id. ' +
        'Not idempotent: every confirmed call makes a NEW chat. The result has the new conversation (id, title, ' +
        'kind "group"), the members and whether reading the chat back showed them all and the topic (verified), ' +
        'and with a message, message: {status "sent", message_id, verified}. Status "partial" means the chat WAS ' +
        'created but the message failed (or Teams did not confirm it): it carries the conversation id, the error ' +
        'and a ready retry (teams_send_message to that id) — never call this tool again to retry, though if you ' +
        'do, the same people and topic only send to the chat already made. Status "unknown" means Teams did not ' +
        'confirm the create — a chat may exist anyway, so check teams_list_conversations and do NOT retry blindly ' +
        '(that would make a second chat); no message is sent then. ' +
        CONFIRM_FLOW_SENTENCE +
        ' One confirmation covers both steps and is bound to the members, the topic and the exact message. The ' +
        'preview shows the topic, exactly who would be in the chat — each with their source (id, chat, caller or ' +
        'directory) and, from the directory, their email — and the exact message (text, format, rendered HTML and ' +
        'each mention with the member it resolved to), so the user can check it all. Above the message it adds ' +
        'mentions_summary and, for any "@name" in the text that no mention covers (it would go out as plain text ' +
        'and notify nobody), unmatched_mentions with a mention_warning — a warning, not a refusal. ' +
        CONFIRM_INJECTION_RULE +
        UNTRUSTED_DESCRIPTION_SUFFIX,
      // Destructive like teams_send_message: a first message, once posted, cannot be recalled.
      annotations: toolAnnotations({ readOnly: false, destructive: true, idempotent: false, openWorld: true }),
      _meta: workMeta('send', {
        aliases: ['create chat', 'new group chat', 'start a chat', 'new chat', 'group chat', 'start group chat'],
      }),
      inputSchema: {
        people: z
          .array(z.string().trim().min(1))
          .min(2)
          .max(MAX_PEOPLE)
          .describe(
            `Who to start the chat with (2–20 others; you are added automatically): ` +
              peopleParamText('the other people of your 1:1 chats'),
          ),
        topic: z
          .string()
          .optional()
          .describe('A name for the chat (surrounding spaces are trimmed). Omit or leave empty for an untitled chat.'),
        ids: idsParam,
        message: z
          .string()
          .min(1)
          .optional()
          .describe(
            'Optional first message, posted to the new chat right after it is created (same confirmation): plain text, ' +
              'or Markdown with format "markdown". Omit to create the chat only.',
          ),
        format: formatParam,
        mentions: z
          .array(mentionArg)
          .max(20)
          .optional()
          .describe(
            'People to @-mention in message: name_in_text must appear in message; person is a member of the new chat ' +
              '(their display name, the people entry that named them, or their MRI).',
          ),
        confirmToken: confirmTokenParam,
      },
    },
    async ({ people, topic: rawTopic, ids, message, format, mentions, confirmToken }, ctx) => {
      try {
        if (message === undefined && ((mentions?.length ?? 0) > 0 || format !== undefined)) {
          throw new McpToolError('mentions and format apply to message, and no message was given.', {
            hint: 'Pass message, or leave out mentions and format.',
          });
        }
        const me = await chatsvc.meMri();
        const topic = rawTopic?.trim() || undefined;
        const others = (await resolveFor(chatsvc, substrate, me, undefined, people, ids)).filter(
          (p) => p.mri.toLowerCase() !== me.toLowerCase(),
        );
        if (others.length < 2) {
          throw new McpToolError(
            `A group chat needs at least two other people besides you; ${others.length === 1 ? `only ${JSON.stringify(others[0].person)} is` : 'no one else is'} left once you and duplicates are dropped. One other person is a 1:1 chat, which teams_create_chat starts.`,
            {
              hint:
                'Add at least one more person, or to talk to one person use teams_create_chat, which reuses your 1:1 with ' +
                'them or starts it.',
            },
          );
        }
        const members = others.map(shown);
        const allMris = [me, ...others.map((p) => p.mri)];
        const msg = message !== undefined ? firstMessage(message, format ?? 'text', mentions ?? [], others) : undefined;
        const msgPreview =
          msg === undefined
            ? undefined
            : {
                ...mentionAbove(msg),
                text: msg.text,
                format: msg.format,
                rendered_html: msg.content,
                ...(msg.shown.length > 0 ? { mentions: untrustedField(msg.shown) } : {}),
              };
        const key = pendingKey(me, allMris, topic);

        // This chat was made by an earlier call whose first message did not go
        // through: only send, to that id. Never a second chat.
        const pending = msg !== undefined ? pendingFor(key) : undefined;
        if (pending !== undefined && msg !== undefined) {
          const path = `/users/ME/conversations/${encodeURIComponent(pending.id)}/messages`;
          const gate = await confirmWrite(ctx, {
            tool: CREATE,
            action: 'chat.send_message',
            message: 'This group chat was already created by an earlier call; review and confirm its first message:',
            summary: `Send the first message to group chat ${JSON.stringify(pending.title)} (${pending.id}), already created earlier — the chat is NOT created again`,
            account: me,
            target: pending.id,
            request: { method: 'POST', path, body: { content: msg.content, mentions: msg.mentions } },
            preview: {
              conversation: { id: pending.id, title: pending.title, kind: 'group' },
              members: untrustedField(members),
              first_message: msgPreview,
              note:
                'The chat with these people and this topic was already created by an earlier call whose first message ' +
                `${pending.outcome === 'unknown' ? 'Teams did not confirm — it may already be in the chat, so check teams_list_messages first' : 'failed'}. ` +
                'Confirming only posts the message there; no new chat is made.',
            },
            confirmToken,
          });
          if (gate) return gate;
          const outcome = await postFirstMessage(chatsvc, pending.id, me, msg);
          const conversation = { id: pending.id, title: pending.title, kind: 'group' };
          if (outcome.status === 'sent') {
            pendingFirstMessages.delete(key);
            return untrustedResult({ status: 'sent', conversation, created_earlier: true, message: outcome });
          }
          pendingFirstMessages.set(key, { ...pending, outcome: outcome.status });
          return untrustedResult({
            status: 'partial',
            conversation,
            created_earlier: true,
            message: outcome,
            retry: retryCall(pending.id, msg),
            warning: partialWarning(outcome),
          });
        }

        const count = `you and ${others.length} other people`;
        const gate = await confirmWrite(ctx, {
          tool: CREATE,
          action: 'chat.create',
          message:
            msg === undefined
              ? 'Review and confirm this new group chat before it is created — it cannot be deleted afterwards:'
              : 'Review and confirm this new group chat and its first message — the chat cannot be deleted afterwards:',
          // The topic is the caller's own text: JSON-quoted all the same, so it reads as one value.
          summary:
            `Create ${topic !== undefined ? `group chat ${JSON.stringify(topic)}` : 'an untitled group chat'} with ${count}` +
            (msg !== undefined ? ', then post its first message' + unmatchedNote(msg.unmatched.length) : ''),
          account: me,
          target: 'new group chat',
          // Bound to the members, the topic and — with a message — its exact rendered content and mentions.
          request: {
            method: 'POST',
            path: '/threads',
            body: {
              members: allMris,
              ...(topic !== undefined ? { topic } : {}),
              ...(msg !== undefined ? { first_message: { content: msg.content, mentions: msg.mentions } } : {}),
            },
          },
          // The resolved names are set by other people, so they are fenced.
          preview: {
            topic: topic ?? '(untitled)',
            members: untrustedField(members),
            ...(msgPreview !== undefined ? { first_message: msgPreview } : {}),
            note:
              'Creates a NEW group chat with everyone as a member (Teams makes each one an Admin). Everyone added ' +
              'sees it at once; it cannot be deleted afterwards, only left. ' +
              (msg === undefined
                ? 'No message is sent.'
                : 'Then posts first_message to the conversation id Teams returns for it (one POST ' +
                  '/users/ME/conversations/{id}/messages); clientmessageid and timestamps are filled in then.'),
          },
          confirmToken,
        });
        if (gate) return gate;

        let id: string;
        try {
          ({ id } = await chatsvc.createGroupChat(others.map((p) => p.mri), topic));
        } catch (e) {
          if (!(e instanceof WriteOutcomeUnknownError)) throw e;
          return untrustedResult({
            status: 'unknown',
            ...(topic !== undefined ? { topic } : {}),
            members,
            ...(msg !== undefined ? { message: { status: 'not_sent' } } : {}),
            warning:
              `Teams did not confirm creating the chat (${unconfirmedWhy(e)}), so it may or may not exist. Check ` +
              'teams_list_conversations for a new group chat with these people (no messages yet) before doing ' +
              'anything else — do NOT retry blindly: if it was created, retrying makes a second chat, and chats ' +
              'cannot be deleted.',
          });
        }

        let warning: string | undefined;
        let verified: boolean | null;
        try {
          const thread = await chatsvc.getThread(id);
          const present = memberSet(thread);
          const missing = allMris.filter((m) => !present.has(m.toLowerCase()));
          const shownTopic = thread.properties?.topic || undefined;
          const notes: string[] = [];
          if (missing.length > 0) notes.push(`did not show ${missing.join(', ')} as a member`);
          if (shownTopic !== topic) notes.push(`showed the topic as ${JSON.stringify(shownTopic ?? '')}`);
          verified = notes.length === 0;
          if (!verified) {
            warning = `Teams created the chat, but reading it back ${notes.join(' and ')} — check it in Teams (do not create it again).`;
          }
        } catch {
          verified = null;
          warning = 'Teams created the chat, but reading the chat back failed — check it in teams_list_conversations (do not create it again).';
        }
        const conversation = { id, title: topic ?? UNTITLED_GROUP_TITLE, kind: 'group' };
        if (msg === undefined) {
          return untrustedResult({
            status: 'created',
            conversation,
            ...(topic !== undefined ? { topic } : {}),
            members,
            verified,
            ...(warning !== undefined ? { warning } : {}),
          });
        }

        // Created: post the first message to the id Teams returned.
        const outcome = await postFirstMessage(chatsvc, id, me, msg);
        if (outcome.status === 'sent') {
          return untrustedResult({
            status: 'created',
            conversation,
            ...(topic !== undefined ? { topic } : {}),
            members,
            verified,
            message: outcome,
            ...(warning !== undefined ? { warning } : {}),
          });
        }
        // The chat exists; the message did not (or may not have) go through. Remember
        // the chat, so a repeat of this call only sends — never creates a second one.
        pendingFirstMessages.set(key, { id, title: conversation.title, at: Date.now(), outcome: outcome.status });
        return untrustedResult({
          status: 'partial',
          conversation,
          ...(topic !== undefined ? { topic } : {}),
          members,
          verified,
          message: outcome,
          retry: retryCall(id, msg),
          warning: [warning, partialWarning(outcome)].filter((w) => w !== undefined).join(' '),
        });
      } catch (err) {
        throw wrapApiError(err, 'create the group chat');
      }
    },
  );
}

/** `results` in the order the people were asked for. */
function orderAs(people: readonly ResolvedPerson[], results: readonly MemberResult[]): MemberResult[] {
  return people.map((p) => results.find((r) => r.mri === p.mri)!);
}
