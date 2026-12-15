/**
 * `teams_create_chat` — start the user's 1:1 with one person, or reuse it, and
 * optionally post a message there in the same action. `teams_send_message`
 * only posts to conversations that exist.
 *
 * Teams keeps ONE 1:1 per pair of people (a unique-roster thread) and makes its
 * id from their object ids, which is what makes this safe where creating a
 * group chat is not: an existing 1:1 is found even when the listing does not
 * show it (`GET /threads/{id}`; a pair with none answers 404, live 2026-12-15),
 * an unconfirmed create is settled by the same read, and repeating the call
 * never makes a second chat. A message is still posted once per confirmed call.
 *
 * People are resolved as for a group chat (`people.ts`): nothing is guessed.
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
  WriteOutcomeUnknownError,
} from '@chrischall/mcp-utils';
import type { ChatServiceClient } from '../chatsvc.js';
import type { TeamsDeps } from '../deps.js';
import { oneOnOneId, oneOnOnePeerMri, UNTITLED_ONE_ON_ONE_TITLE } from '../model.js';
import { isRateLimited, retryRateLimited } from '../rate-limit.js';
import { wrapApiError } from './errors.js';
import { firstMessage, idsParam, mentionAbove, postFirstMessage, shown, unconfirmedWhy } from './group-chat.js';
import { workMeta } from './hints.js';
import { knownPeople, resolvePeople, type ResolvedPerson } from './people.js';
import { formatParam, mentionArg, unmatchedNote } from './send.js';
import { untrustedField, untrustedResult, UNTRUSTED_DESCRIPTION_SUFFIX } from './untrusted.js';

const TOOL = 'teams_create_chat';

/** Refuse someone there can be no 1:1 with: the user themselves, a bot, a non-organisation account. */
function checkPeer(me: string, p: ResolvedPerson): void {
  if (p.mri.toLowerCase() === me.toLowerCase()) {
    throw new McpToolError(`"${p.person}" is you, the signed-in user. (error code: person_is_self)`, {
      hint: 'To write to yourself use teams_send_message with conversation "48:notes".',
    });
  }
  if (oneOnOneId(me, p.mri) === undefined) {
    const what = p.mri.startsWith('28:') ? 'a bot' : 'not an organisation account (8:orgid:…)';
    throw new McpToolError(`"${p.person}" (${p.mri}) is ${what}, so this tool cannot start a 1:1 with it. (error code: person_unsupported)`, {
      hint: 'Start that chat in Teams; teams_send_message can post to it once it exists.',
    });
  }
}

/**
 * The id of the user's 1:1 with `peer`, `undefined` when there is none. The
 * listing is matched first, by who is in each chat (a few ids are not in the
 * usual order); then the usual id is read, for a chat the listing leaves out.
 * Only a 404 means "none" — any other failure is thrown.
 */
async function findOneOnOne(chatsvc: ChatServiceClient, me: string, peer: string): Promise<string | undefined> {
  const key = peer.toLowerCase();
  const listed = (await chatsvc.listConversations()).find((c) => oneOnOnePeerMri(c.id, me)?.toLowerCase() === key);
  if (listed !== undefined) return listed.id;
  const id = oneOnOneId(me, peer)!;
  return (await threadExists(chatsvc, id)) ? id : undefined;
}

async function threadExists(chatsvc: ChatServiceClient, id: string): Promise<boolean> {
  try {
    await chatsvc.getThread(id);
    return true;
  } catch (e) {
    if (e instanceof McpToolError && e.status === 404) return false;
    throw e;
  }
}

export function registerOneOnOneTools(
  server: McpServer,
  { chatsvc, substrate, sleep }: Pick<TeamsDeps, 'chatsvc' | 'substrate'> & { sleep?: (ms: number) => Promise<void> },
): void {
  server.registerTool(
    TOOL,
    {
      title: 'Start a 1:1 Teams chat',
      description:
        'Start a 1:1 chat with one person as the signed-in user, or reuse the one they already have, and optionally ' +
        'post a message there in the same action. Use it to message someone for the first time, when ' +
        'teams_send_message says no chat matches them. An existing 1:1 (even hidden or never opened) is always ' +
        'reused: Teams keeps one per pair of people, so this never makes a second. For two or more people use ' +
        'teams_create_group_chat. person is an MRI (8:orgid:…), a bare Entra object id, an email address, or a ' +
        "display name matched among the other people of the user's 1:1 chats, then ids (ids you looked up " +
        "elsewhere, e.g. the Outlook MCP's people list), then the organisation's directory. Nothing is guessed: an " +
        'ambiguous or unknown person is refused, listing candidates, with a stable error code (person_ambiguous, ' +
        'person_not_found, directory_unavailable, …), as are the user themselves (person_is_self) and bots or ' +
        'non-organisation accounts (person_unsupported). The directory needs the Substrate search token; if it is ' +
        'not held (teams_token_status), prefer an Entra id or ids. message takes format and mentions as ' +
        'teams_send_message does; only the person can be mentioned. Without message, an existing chat is returned ' +
        'at once (status "exists") with no confirmation, and a new one is created empty. The result has created ' +
        '(true|false), conversation (id, title, kind "oneOnOne"), message (status, message_id, time, verified) and ' +
        'verified (whether reading back showed it). status: "created"; "sent" (posted to an existing chat); ' +
        '"partial" (the chat was created but the message failed: retry is safe to run; or Teams did not confirm the ' +
        'message: check teams_list_messages first); "unknown" (Teams did not confirm the write — see warning; ' +
        'never resend a message blindly). A rate-limited (429) write is retried a few times with growing waits. ' +
        CONFIRM_FLOW_SENTENCE +
        ' One confirmation covers both steps. The preview shows the person (name, email when the directory gave it, ' +
        'MRI, source), whether the chat is new or existing, and the exact message (text and rendered HTML), with a ' +
        'warning for any "@name" that is not a mention. ' +
        CONFIRM_INJECTION_RULE +
        UNTRUSTED_DESCRIPTION_SUFFIX,
      annotations: toolAnnotations({ readOnly: false, destructive: true, idempotent: false, openWorld: true }),
      _meta: workMeta('send', {
        aliases: ['start a chat', 'new chat', 'direct message', 'dm', '1:1', 'one on one', 'message someone new'],
      }),
      inputSchema: {
        person: z
          .string()
          .trim()
          .min(1)
          .describe(
            'Who: an MRI (8:orgid:…), a bare Entra object id, an email address, or a display name ("Greg King" and ' +
              '"King, Greg" are the same).',
          ),
        ids: idsParam.describe(
          'Optional id you already looked up elsewhere, keyed by the exact person value → an MRI (8:orgid:…) or bare ' +
            'Entra object id. Used before the directory is searched.',
        ),
        message: z
          .string()
          .min(1)
          .optional()
          .describe('Optional message to post to the chat (same confirmation). Omit to only find or create the chat.'),
        format: formatParam,
        mentions: z
          .array(mentionArg)
          .max(20)
          .optional()
          .describe('@-mentions in message: name_in_text must appear in message; person is the other person (name or MRI).'),
        confirmToken: confirmTokenParam,
      },
    },
    async ({ person, ids, message, format, mentions, confirmToken }, ctx) => {
      try {
        if (message === undefined && ((mentions?.length ?? 0) > 0 || format !== undefined)) {
          throw new McpToolError('mentions and format apply to message, and no message was given.', {
            hint: 'Pass message, or leave out mentions and format.',
          });
        }
        const me = await chatsvc.meMri();
        const [peer] = await resolvePeople([person], await knownPeople(chatsvc, me), substrate, ids);
        checkPeer(me, peer);
        const msg = message !== undefined ? firstMessage(message, format ?? 'text', mentions ?? [], [peer], 'this chat') : undefined;

        const existing = await findOneOnOne(chatsvc, me, peer.mri);
        const title = peer.name ?? UNTITLED_ONE_ON_ONE_TITLE;
        const at = (id: string) => ({ id, title, kind: 'oneOnOne' });
        const who = shown(peer);
        if (existing !== undefined && msg === undefined) {
          return untrustedResult({ status: 'exists', created: false, conversation: at(existing), person: who });
        }

        const label = JSON.stringify(peer.name ?? peer.mri);
        const gate = await confirmWrite(ctx, {
          tool: TOOL,
          action: existing !== undefined ? 'chat.send_message' : 'chat.create',
          message:
            existing !== undefined
              ? 'Review and confirm this message to your existing 1:1 chat:'
              : `Review and confirm this new 1:1 chat${msg !== undefined ? ' and its first message' : ''}:`,
          summary:
            (existing !== undefined
              ? `Post a message to your existing 1:1 chat with ${label}`
              : `Start a new 1:1 chat with ${label}${msg !== undefined ? ', then post a message' : ''}`) +
            unmatchedNote(msg?.unmatched.length ?? 0),
          account: me,
          target: existing ?? peer.mri,
          // Bound to the person, whether the chat is new, and the exact rendered message.
          request: {
            method: 'POST',
            path: existing !== undefined ? `/users/ME/conversations/${encodeURIComponent(existing)}/messages` : '/threads',
            body: {
              ...(existing === undefined ? { members: [me, peer.mri] } : {}),
              ...(msg !== undefined ? { message: { content: msg.content, mentions: msg.mentions } } : {}),
            },
          },
          preview: {
            // The name is set by someone else, so it is fenced.
            person: untrustedField(who),
            ...(peer.name === undefined
              ? { person_warning: 'No name is known for this id: check it is the right person before confirming.' }
              : {}),
            chat: existing !== undefined ? `existing 1:1 (${existing})` : 'new: you have no 1:1 with this person yet',
            ...(msg !== undefined
              ? {
                  first_message: {
                    ...mentionAbove(msg),
                    text: msg.text,
                    format: msg.format,
                    rendered_html: msg.content,
                    ...(msg.shown.length > 0 ? { mentions: untrustedField(msg.shown) } : {}),
                  },
                }
              : { note: 'No message is sent.' }),
          },
          confirmToken,
        });
        if (gate) return gate;

        const notes: string[] = [];
        let id = existing;
        let verified: boolean | null = true;
        if (id === undefined) {
          try {
            ({ id } = await retryRateLimited(() => chatsvc.createOneOnOneChat(peer.mri), sleep));
          } catch (e) {
            if (isRateLimited(e)) {
              throw new McpToolError(
                `Teams kept rate-limiting requests (429), so the chat was not created${msg !== undefined ? ' and no message was sent' : ''}.`,
                { status: 429, kind: 'http', hint: 'Wait a few minutes, then try again.', cause: e },
              );
            }
            if (!(e instanceof WriteOutcomeUnknownError)) throw e;
            // The pair determines the id, so reading it says whether the create landed.
            const expected = oneOnOneId(me, peer.mri)!;
            if (!(await threadExists(chatsvc, expected).catch(() => false))) {
              return untrustedResult({
                status: 'unknown',
                person: who,
                ...(msg !== undefined ? { message: { status: 'not_sent' } } : {}),
                verified: false,
                warning:
                  `Teams did not confirm creating the chat (${unconfirmedWhy(e)}), and reading it back did not show it. ` +
                  `${msg !== undefined ? 'No message was sent. ' : ''}Calling ${TOOL} again is safe: it reuses the chat if it was made.`,
              });
            }
            id = expected;
            notes.push(`Teams did not confirm creating the chat (${unconfirmedWhy(e)}), but reading it back shows it exists.`);
          }
          try {
            verified = await threadExists(chatsvc, id);
            if (!verified) notes.push('Teams created the chat, but reading it back did not show it yet.');
          } catch {
            verified = null;
            notes.push('Teams created the chat, but reading it back failed.');
          }
        }
        const created = existing === undefined;
        const base = { created, conversation: at(id), person: who };
        const warn = () => (notes.length > 0 ? { warning: notes.join(' ') } : {});
        if (msg === undefined) return untrustedResult({ status: 'created', ...base, verified, ...warn() });

        const outcome = await postFirstMessage(chatsvc, id, me, msg, (write) => retryRateLimited(write, sleep));
        if (outcome.status === 'sent') {
          return untrustedResult({
            status: created ? 'created' : 'sent',
            ...base,
            message: outcome,
            verified: outcome.verified && verified,
            ...warn(),
          });
        }
        if (outcome.status === 'unknown') {
          notes.push(
            `Teams did not confirm the message (${outcome.reason}), so it may already be in the chat: check it with ` +
              'teams_list_messages (conversation: the id above) before sending it again.',
          );
          return untrustedResult({ status: created ? 'partial' : 'unknown', ...base, message: outcome, verified: false, ...warn() });
        }
        // Nothing was written to an existing chat: a plain failure.
        if (!created) throw new McpToolError(`The message was not sent: ${outcome.error}`, { hint: 'The chat is unchanged; try again.' });
        notes.push(`The chat WAS created (conversation id above), but the message was not sent: ${outcome.error}. To send it, run retry: it reuses the chat.`);
        return untrustedResult({
          status: 'partial',
          ...base,
          message: outcome,
          verified: false,
          // This tool, not teams_send_message: the listing may leave out a chat with no messages yet.
          retry: {
            tool: TOOL,
            arguments: {
              person: peer.mri,
              message: msg.text,
              format: msg.format,
              ...(msg.shown.length > 0 ? { mentions: msg.shown.map((m) => ({ name_in_text: m.name_in_text, person: m.mri })) } : {}),
            },
          },
          ...warn(),
        });
      } catch (err) {
        throw wrapApiError(err, 'start the 1:1 chat');
      }
    },
  );
}
