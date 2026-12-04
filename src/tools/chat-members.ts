/**
 * `teams_get_chat_members` — who is in one chat, from its own member list
 * (`members.ts`), and whether given people are: the check to make before a
 * message @-mentions them.
 *
 * Members are MRIs; names come from the chat's recent senders, the user's
 * 1:1s and (with `resolve_names`) the directory. A person is checked by MRI
 * (exact), by email (against directory emails, so `resolve_names`) or by name
 * ("Last, First" and "First Last" compare equal; exact, else a substring).
 * When no member matches a name but some members have no known name, the
 * answer is "unknown", never a guessed "false".
 */
import type { McpServer } from '@modelcontextprotocol/server';
import { toolAnnotations } from '@chrischall/mcp-utils';
import { z } from 'zod';
import type { TeamsDeps } from '../deps.js';
import { lookupProfiles, MAX_PROFILES } from '../profile.js';
import { AmbiguousConversationError, ambiguousResult, resolveListed } from './conversation.js';
import { wrapApiError } from './errors.js';
import { workMeta } from './hints.js';
import {
  CHANNEL_REASON,
  namedMemberList,
  namesFromListing,
  participantFields,
  sortMembers,
  type ChatMember,
  type MemberList,
} from './members.js';
import { knownPeople, normaliseName, personMri } from './people.js';
import { untrustedResult, UNTRUSTED_DESCRIPTION_SUFFIX } from './untrusted.js';

/** People one call may check. */
const MAX_CHECKS = 20;

export interface MemberCheck {
  person: string;
  /** In the chat; not in it; or "unknown" — the member list could not be read, or a member has no known name. */
  in_chat: boolean | 'unknown';
  /** The members that matched. */
  matches?: { mri: string; name?: string }[];
  hint?: string;
}

const isEmail = (s: string) => /^[^@\s]+@[^@\s]+$/.test(s.trim());

/** Whether `person` is among `list`'s members — see the module note. */
export function checkMember(person: string, list: MemberList): MemberCheck {
  if (!list.available) return { person, in_chat: 'unknown', hint: `The member list is not available: ${list.reason}.` };
  const shown = (m: ChatMember) => ({ mri: m.mri, ...(m.name !== undefined ? { name: m.name } : {}) });
  const mri = personMri(person);
  if (mri !== undefined) {
    const hit = list.members.filter((m) => m.mri.toLowerCase() === mri.toLowerCase());
    return hit.length > 0 ? { person, in_chat: true, matches: hit.map(shown) } : { person, in_chat: false };
  }
  if (isEmail(person)) {
    const want = person.trim().toLowerCase();
    const hit = list.members.filter((m) => m.email?.toLowerCase() === want);
    if (hit.length > 0) return { person, in_chat: true, matches: hit.map(shown) };
    const noEmail = list.members.filter((m) => !m.you && m.email === undefined).length;
    return noEmail === 0
      ? { person, in_chat: false }
      : {
          person,
          in_chat: 'unknown',
          hint: `${noEmail} member(s) have no known email: pass resolve_names: true, or check by name or MRI.`,
        };
  }
  const q = normaliseName(person);
  const named = list.members.filter((m) => m.name !== undefined);
  const exact = named.filter((m) => normaliseName(m.name as string) === q);
  const hit = exact.length > 0 ? exact : named.filter((m) => normaliseName(m.name as string).includes(q));
  if (hit.length > 0) return { person, in_chat: true, matches: hit.map(shown) };
  const unnamed = list.members.filter((m) => m.name === undefined).length;
  return unnamed === 0
    ? { person, in_chat: false }
    : {
        person,
        in_chat: 'unknown',
        hint:
          `No named member matches, but ${unnamed} member(s) have no known name: pass resolve_names: true (asks the ` +
          "directory) or check the person's MRI (teams_get_profile finds it).",
      };
}

export function registerChatMembersTools(
  server: McpServer,
  { chatsvc, substrate }: Pick<TeamsDeps, 'chatsvc' | 'substrate'>,
): void {
  server.registerTool(
    'teams_get_chat_members',
    {
      title: 'List who is in a Teams chat',
      description:
        "List who is in one chat — a group chat (titled or not), a meeting chat or a 1:1 — from the chat's own " +
        'member list, and optionally check whether given people are in it: do this before a message @-mentions ' +
        'someone. conversation is an id or a name, as teams_list_messages takes it. The result is { conversation ' +
        '(id, kind, title, team), participants_available, members: [{ mri, role, name, email, you }] (named members ' +
        'by name, then unnamed ones; you marks the signed-in user), member_count, participants (everyone but the ' +
        'user with a known name), participants_unnamed, checks, fetched_at }. Names come from the chat\'s recent ' +
        "senders and the user's 1:1s; a member none of them names has an mri only. resolve_names: true also asks " +
        `the organisation's directory for every unnamed member (up to ${MAX_PROFILES}; it needs the Substrate ` +
        'search token — if none is held, run any search in the Teams search box and retry), and adds emails. person ' +
        `(one or up to ${MAX_CHECKS}) is an MRI, an email or a name ("Last, First" or "First Last"); each check says ` +
        'in_chat: true (with the matching members), false, or "unknown" (with a hint) when the member list is not ' +
        'available or a member has no known name — never a guessed false. A channel\'s members are its team\'s ' +
        'roster, which cannot be listed: participants_available: false with participants_reason. An ambiguous ' +
        'name returns { ambiguous: true, candidates, ... } as teams_list_messages does. Read-only.' +
        UNTRUSTED_DESCRIPTION_SUFFIX,
      annotations: toolAnnotations({ readOnly: true, openWorld: true }),
      _meta: workMeta('lookup', { aliases: ['chat members', 'who is in the chat', 'roster', 'is in this chat'] }),
      inputSchema: {
        conversation: z
          .string()
          .min(1)
          .describe(
            "The chat's id (from teams_list_conversations), or a case-insensitive substring of its title or an " +
              "untitled chat's participant names.",
          ),
        person: z
          .union([z.string().trim().min(1), z.array(z.string().trim().min(1)).min(1).max(MAX_CHECKS)])
          .optional()
          .describe(`Who to check: an MRI (8:orgid:…), an email or a name, or an array of up to ${MAX_CHECKS}.`),
        resolve_names: z
          .boolean()
          .optional()
          .describe(
            'Also ask the directory for members with no known name (and, to check an email, every member\'s email) ' +
              '(default false).',
          ),
      },
    },
    async ({ conversation, person, resolve_names }) => {
      try {
        const fetched_at = new Date().toISOString();
        const [raw, me] = await Promise.all([chatsvc.listConversations(), chatsvc.meMri()]);
        const summary = await resolveListed(chatsvc, raw, me, conversation, 'list the members of');
        const shown = {
          id: summary.id,
          kind: summary.kind,
          title: summary.title,
          ...(summary.team !== undefined ? { team: summary.team } : {}),
        };
        const people = person === undefined ? [] : Array.isArray(person) ? person : [person];

        if (summary.kind === 'channel') {
          return untrustedResult({
            conversation: shown,
            participants_available: false,
            participants_reason: CHANNEL_REASON,
            ...(people.length > 0 ? { checks: people.map((p) => checkMember(p, { available: false, reason: CHANNEL_REASON })) } : {}),
            fetched_at,
          });
        }

        const known = new Map((await knownPeople(chatsvc, me, summary.id)).map((k) => [k.mri.toLowerCase(), k.name]));
        let list = await namedMemberList(chatsvc, me, summary, known, namesFromListing(raw, me, [summary]));
        let directory_error: string | undefined;
        if (resolve_names && list.available) {
          const wantEmail = people.some(isEmail);
          const ask = list.members.filter((m) => !m.you && (m.name === undefined || (wantEmail && m.email === undefined)));
          const asked = ask.slice(0, MAX_PROFILES);
          if (asked.length > 0) {
            try {
              const found = new Map<string, { name: string; email?: string }>();
              for (const r of await lookupProfiles(asked.map((m) => m.mri), substrate)) {
                if (r.status === 'found') found.set(r.profile.mri.toLowerCase(), { name: r.profile.displayName, email: r.profile.email });
              }
              list = {
                available: true,
                members: list.members.map((m) => {
                  const hit = found.get(m.mri.toLowerCase());
                  if (hit === undefined) return m;
                  return { ...m, name: m.name ?? hit.name, ...(hit.email !== undefined ? { email: hit.email } : {}) };
                }),
              };
            } catch (err) {
              directory_error = err instanceof Error ? err.message : String(err);
            }
          }
        }

        const { participants_source: _source, ...fields } = participantFields(list);
        return untrustedResult({
          conversation: shown,
          ...fields,
          ...(list.available ? { members: sortMembers(list.members) } : {}),
          ...(people.length > 0 ? { checks: people.map((p) => checkMember(p, list)) } : {}),
          ...(directory_error !== undefined ? { directory_error } : {}),
          fetched_at,
        });
      } catch (err) {
        if (err instanceof AmbiguousConversationError) return untrustedResult(ambiguousResult(err));
        throw wrapApiError(err, 'list the chat members');
      }
    },
  );
}
