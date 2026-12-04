/**
 * `teams_find_meeting_chat` — from an Outlook calendar event to its Teams
 * meeting chat, so the chat can be read or posted in, or its recap and
 * transcript fetched.
 *
 * The Teams calendar is Outlook's calendar (the new Teams client embeds
 * outlook.office.com's), so creating or changing a meeting belongs to the
 * Outlook MCP; this server only finds the chat. Resolution order:
 *
 *   1. a classic join link carries the chat's thread id: that thread is read
 *      (`getThread`) to confirm the user is in it and to return its meeting —
 *      a 403/404 means they are not;
 *   2. otherwise the meeting chats in the listing are matched, newest activity
 *      first, on the meeting their thread describes (`parseMeetingInfo`): from
 *      a `meeting` JSON the listing's `threadProperties` carries, when it does
 *      (no extra call), else by reading up to {@link MAX_THREAD_READS} threads,
 *      {@link THREAD_READ_CONCURRENCY} at a time, within `since_days`;
 *   3. an id match — the short join link's id, then the iCalUId exactly, then
 *      its series (`meeting-chat.ts`) — wins; `subject` (+ `date`) is only the
 *      fallback, and several matches are returned as candidates, never guessed.
 */
import type { McpServer } from '@modelcontextprotocol/server';
import { z } from 'zod';
import { errorStatusOf, McpToolError, toolAnnotations } from '@chrischall/mcp-utils';
import type { ChatServiceClient, RawConversation, RawThread } from '../chatsvc.js';
import type { TeamsDeps } from '../deps.js';
import { cleanGoid, isGoid, joinUrlKey, matchGoid, parseJoinUrl, type JoinUrl } from '../meeting-chat.js';
import { conversationKind, conversationSummary, lastChangeMs, type ConversationKind } from '../model.js';
import { isOccurrenceDate, parseMeetingInfo, type MeetingInfo } from '../recap.js';
import { wrapApiError } from './errors.js';
import { workMeta } from './hints.js';
import { untrustedResult, UNTRUSTED_DESCRIPTION_SUFFIX } from './untrusted.js';

/** Meeting-chat threads read at most in one search. */
export const MAX_THREAD_READS = 100;

/** Threads read at once. */
export const THREAD_READ_CONCURRENCY = 4;

/** Meeting chats searched by default: those with activity in this many days. */
export const DEFAULT_SINCE_DAYS = 180;

const MAX_SINCE_DAYS = 3650;
const MAX_CANDIDATES = 10;
const DAY_MS = 86_400_000;

/** Where calendar changes go, for every meeting tool's description and the README. */
export const OUTLOOK_CALENDAR_NOTE =
  'Creating, moving or editing meetings (time, attendees, show-as, reminders, recurrence) is done in Outlook — the ' +
  "Teams calendar is Outlook's calendar — with the Outlook MCP's outlook_create_event (teamsMeeting: true) / " +
  'outlook_update_event; this server has no calendar tools.';

/** {@link OUTLOOK_CALENDAR_NOTE} plus the way from an event to its chat. */
export const OUTLOOK_CALENDAR_POINTER = `${OUTLOOK_CALENDAR_NOTE} Use teams_find_meeting_chat to go from an event to its chat.`;

const NOT_A_MEMBER_HINT =
  'A meeting chat exists only once someone joins the meeting or posts in its chat, and an invitee who never opened ' +
  'it may not be a member. Open the meeting chat in Teams (or join the meeting) and retry.';

type MatchedBy = 'join_url_thread_id' | 'join_url' | 'ical_uid_exact' | 'ical_uid_series' | 'subject';
type IdMatch = Exclude<MatchedBy, 'join_url_thread_id' | 'subject'>;
const ID_RANK: Record<IdMatch, number> = { join_url: 0, ical_uid_exact: 1, ical_uid_series: 2 };

interface Query {
  join?: JoinUrl;
  icalUid?: string;
  subject?: string;
  date?: string;
}

interface Candidate {
  conv: { id: string; kind: ConversationKind; title: string };
  meeting: MeetingInfo;
  idMatch?: IdMatch;
  subjectMatch: boolean;
}

function meetingOut(m: MeetingInfo | undefined): Record<string, unknown> | null {
  if (m === undefined) return null;
  return {
    ...(m.subject !== undefined ? { subject: m.subject } : {}),
    recurring: m.recurring,
    ...(m.seriesStart !== undefined ? { seriesStart: m.seriesStart } : {}),
    ...(m.joinUrl !== undefined ? { joinUrl: m.joinUrl } : {}),
    iCalUid: m.iCalUid,
  };
}

function nextSteps(id: string, recurring: boolean): string[] {
  const c = JSON.stringify(id);
  return [
    `teams_list_messages { conversation: ${c} } — read the meeting chat`,
    `teams_send_message { conversation: ${c}, … } — post in it`,
    `teams_get_meeting_recap { conversation: ${c}${recurring ? ', date: "YYYY-MM-DD"' : ''} } — recordings, notes, attendance, shared files`,
    `teams_get_transcript { conversation: ${c} } — a recorded meeting's transcript text`,
  ];
}

const norm = (s: string) => s.toLowerCase().replace(/\s+/g, ' ').trim();

/** Whether a meeting plausibly met on `date` (YYYY-MM-DD), a day either way for time zones. */
function onDate(m: MeetingInfo, date: string): boolean {
  if (m.seriesStart === undefined) return true;
  const start = Date.parse(m.seriesStart.slice(0, 10));
  const day = Date.parse(date);
  return m.recurring ? start <= day + DAY_MS : Math.abs(start - day) <= DAY_MS;
}

function matchIds(q: Query, m: MeetingInfo): IdMatch | undefined {
  if (q.join?.kind === 'meet' && m.joinUrl !== undefined && joinUrlKey(m.joinUrl) === q.join.key) return 'join_url';
  if (q.icalUid !== undefined) {
    const g = matchGoid(q.icalUid, m.iCalUid);
    if (g !== undefined) return g === 'exact' ? 'ical_uid_exact' : 'ical_uid_series';
  }
  return undefined;
}

/**
 * The best id match this query can produce, so the thread scan stops early only
 * on a match nothing later could beat (#170). A /meet/ link is matched as
 * itself. An occurrence's iCalUId (instance-date bytes set) is expected to land
 * on its series' chat, since Teams keeps one chat per series. Any other iCalUId
 * stops only on an exact match.
 */
function bestPossible(q: Query): IdMatch | undefined {
  if (q.join?.kind === 'meet') return 'join_url';
  if (q.icalUid === undefined) return undefined;
  return cleanGoid(q.icalUid) === q.icalUid.toUpperCase() ? 'ical_uid_exact' : 'ical_uid_series';
}

function matchSubject(q: Query, m: MeetingInfo, title: string): boolean {
  if (q.subject === undefined) return false;
  const want = norm(q.subject);
  const hit = [m.subject, title].some((s) => s !== undefined && norm(s).includes(want));
  return hit && (q.date === undefined || onDate(m, q.date));
}

function parseQuery(args: { join_url?: string; ical_uid?: string; subject?: string; date?: string }): Query {
  const subject = args.subject?.trim() || undefined;
  if (args.join_url === undefined && args.ical_uid === undefined && subject === undefined) {
    throw new McpToolError('Pass at least one of join_url, ical_uid or subject.', {
      hint: "From the Outlook event (outlook_get_event / outlook_list_events): its onlineMeeting join link as join_url, or its iCalUId as ical_uid; subject (+ date) is a fallback.",
    });
  }
  if (args.date !== undefined && subject === undefined) {
    throw new McpToolError('date narrows a subject match: pass subject too.');
  }
  const icalUid = args.ical_uid?.trim();
  if (icalUid !== undefined && !isGoid(icalUid)) {
    throw new McpToolError('ical_uid is not an Outlook iCalUId (a hex GlobalObjectId such as 040000008200E00074C5B7101A82E008…).', {
      hint: "Pass the event's iCalUId as Outlook returns it, or its join link as join_url.",
    });
  }
  return {
    ...(args.join_url !== undefined ? { join: parseJoinUrl(args.join_url) } : {}),
    ...(icalUid !== undefined ? { icalUid } : {}),
    ...(subject !== undefined ? { subject } : {}),
    ...(args.date !== undefined ? { date: args.date } : {}),
  };
}

const isNoAccess = (e: unknown) => {
  const s = errorStatusOf(e);
  return s === 403 || s === 404;
};

/** The listing's own copy of a chat's meeting, when its threadProperties carry one. */
function listedMeeting(c: RawConversation): MeetingInfo | undefined {
  if (c.threadProperties?.meeting === undefined) return undefined;
  return parseMeetingInfo({ id: c.id, properties: c.threadProperties } as RawThread);
}

async function direct(
  chatsvc: ChatServiceClient,
  raw: readonly RawConversation[],
  me: string,
  threadId: string,
): Promise<Record<string, unknown>> {
  let thread: RawThread;
  try {
    thread = await chatsvc.getThread(threadId);
  } catch (e) {
    if (!isNoAccess(e)) throw e;
    return {
      found: false,
      conversation_id: threadId,
      reason: `You are not in this meeting's chat: Teams answered ${errorStatusOf(e)} for it.`,
      hint: NOT_A_MEMBER_HINT,
    };
  }
  const meeting = parseMeetingInfo(thread);
  const listed = raw.find((c) => c.id === threadId);
  const topic = typeof thread.properties?.topic === 'string' && thread.properties.topic.trim() !== '' ? thread.properties.topic.trim() : undefined;
  const conversation = listed
    ? (({ id, kind, title }) => ({ id, kind, title }))(conversationSummary(listed, me, raw))
    : { id: threadId, kind: 'meeting' as const, title: topic ?? meeting?.subject ?? '(untitled chat)' };
  return {
    found: true,
    conversation,
    meeting: meetingOut(meeting),
    matched_by: 'join_url_thread_id' satisfies MatchedBy,
    next: nextSteps(threadId, meeting?.recurring ?? false),
  };
}

export function registerMeetingChatTools(server: McpServer, { chatsvc }: Pick<TeamsDeps, 'chatsvc'>): void {
  server.registerTool(
    'teams_find_meeting_chat',
    {
      title: "Find a meeting's Teams chat from its Outlook event",
      description:
        "Find the Teams meeting chat of an Outlook calendar event, so it can be read or posted in (teams_list_messages, " +
        'teams_send_message) or its recap and transcript fetched (teams_get_meeting_recap, teams_get_transcript). Pass ' +
        "the event's Teams join link as join_url (a classic meetup-join link names the chat directly; a short /meet/ link " +
        'is matched against meeting chats), its iCalUId as ical_uid (an occurrence of a recurring meeting matches its ' +
        "series' chat: matched_by ical_uid_series), or as a fallback subject (+ date, YYYY-MM-DD): several matches are " +
        `returned as candidates, never guessed. Without a classic link, meeting chats active within since_days (default ` +
        `${DEFAULT_SINCE_DAYS}) are searched, newest first, reading up to ${MAX_THREAD_READS} of them; the result says how ` +
        'many and whether that cut it short. found: false when no chat matches — a meeting chat exists only once someone ' +
        `joins or posts, and you may not be a member of it. ${OUTLOOK_CALENDAR_NOTE} Read-only.` +
        UNTRUSTED_DESCRIPTION_SUFFIX,
      _meta: workMeta('lookup', {
        aliases: ['meeting chat', 'find meeting chat', 'chat for meeting', 'calendar event chat', 'join link', 'meeting from calendar'],
      }),
      annotations: toolAnnotations({ readOnly: true, openWorld: true }),
      inputSchema: {
        join_url: z
          .string()
          .min(1)
          .optional()
          .describe("The event's Teams join link (Outlook onlineMeeting.joinUrl): https://teams.microsoft.com/l/meetup-join/… or …/meet/<id>?p=…"),
        ical_uid: z.string().min(1).optional().describe("The event's iCalUId (hex, 040000008200E00074C5B7101A82E008…)."),
        subject: z.string().min(1).optional().describe('Fallback: a case-insensitive substring of the meeting subject or chat title.'),
        date: z
          .string()
          .refine(isOccurrenceDate, 'date must be a real day, YYYY-MM-DD')
          .optional()
          .describe('With subject: the day the meeting is on (YYYY-MM-DD); a recurring series matches any day from its start.'),
        since_days: z
          .number()
          .int()
          .min(1)
          .max(MAX_SINCE_DAYS)
          .optional()
          .describe(`Search meeting chats with activity in this many days (default ${DEFAULT_SINCE_DAYS}).`),
      },
    },
    async (args) => {
      try {
        const q = parseQuery(args);
        const [raw, me] = await Promise.all([chatsvc.listConversations(), chatsvc.meMri()]);
        if (q.join?.kind === 'thread') return untrustedResult(await direct(chatsvc, raw, me, q.join.threadId));

        const sinceDays = args.since_days ?? DEFAULT_SINCE_DAYS;
        const cutoff = Date.now() - sinceDays * DAY_MS;
        const meetings = raw.filter((c) => conversationKind(c) === 'meeting');
        const inWindow = meetings
          .filter((c) => {
            const at = lastChangeMs(c);
            return at === undefined || at >= cutoff;
          })
          .sort((a, b) => (lastChangeMs(b) ?? 0) - (lastChangeMs(a) ?? 0));

        const candidates: Candidate[] = [];
        const consider = (c: RawConversation, m: MeetingInfo | undefined) => {
          if (m === undefined) return;
          const { id, kind, title } = conversationSummary(c, me, raw);
          const idMatch = matchIds(q, m);
          const subjectMatch = matchSubject(q, m, title);
          if (idMatch !== undefined || subjectMatch) candidates.push({ conv: { id, kind, title }, meeting: m, idMatch, subjectMatch });
        };
        const target = bestPossible(q);
        // Stop reading once a match ranks as well as this query allows; a weaker
        // one keeps the scan going, so a better chat in a later batch still wins.
        const bestFound = () =>
          target !== undefined && candidates.some((c) => c.idMatch !== undefined && ID_RANK[c.idMatch] <= ID_RANK[target]);

        // The listing's own meeting JSON first: no calls.
        const toRead: RawConversation[] = [];
        let fromListing = 0;
        for (const c of inWindow) {
          const m = listedMeeting(c);
          if (m !== undefined) {
            fromListing++;
            consider(c, m);
          } else {
            toRead.push(c);
          }
        }

        let threadReads = 0;
        let unreadable = 0;
        const bounded = toRead.slice(0, MAX_THREAD_READS);
        for (let i = 0; i < bounded.length && !bestFound(); i += THREAD_READ_CONCURRENCY) {
          const batch = bounded.slice(i, i + THREAD_READ_CONCURRENCY);
          const threads = await Promise.all(
            batch.map(async (c) => {
              try {
                return await chatsvc.getThread(c.id);
              } catch (e) {
                if (!isNoAccess(e)) throw e;
                unreadable++;
                return undefined;
              } finally {
                threadReads++;
              }
            }),
          );
          batch.forEach((c, j) => consider(c, threads[j] && parseMeetingInfo(threads[j])));
        }

        const capped = !bestFound() && toRead.length > MAX_THREAD_READS;
        const scanned = {
          meeting_chats: inWindow.length,
          from_listing: fromListing,
          thread_reads: threadReads,
          unreadable,
          outside_window: meetings.length - inWindow.length,
          since_days: sinceDays,
          capped,
        };

        const idMatches = candidates.filter((c) => c.idMatch !== undefined);
        let matches: Candidate[];
        let matchedBy: MatchedBy;
        if (idMatches.length > 0) {
          const best = Math.min(...idMatches.map((c) => ID_RANK[c.idMatch!]));
          matches = idMatches.filter((c) => ID_RANK[c.idMatch!] === best);
          matchedBy = matches[0].idMatch!;
        } else {
          matches = candidates.filter((c) => c.subjectMatch);
          matchedBy = 'subject';
        }

        if (matches.length === 1) {
          const [m] = matches;
          return untrustedResult({
            found: true,
            conversation: m.conv,
            meeting: meetingOut(m.meeting),
            matched_by: matchedBy,
            next: nextSteps(m.conv.id, m.meeting.recurring),
            scanned,
          });
        }
        if (matches.length > 1) {
          return untrustedResult({
            found: false,
            ambiguous: true,
            match_count: matches.length,
            matched_by: matchedBy,
            candidates: matches.slice(0, MAX_CANDIDATES).map((m) => ({ conversation: m.conv, meeting: meetingOut(m.meeting) })),
            scanned,
            hint: "Several meeting chats match: pass date, or the event's ical_uid or join_url, or pick one id as conversation.",
          });
        }
        const widen = capped
          ? `The search stopped after reading ${MAX_THREAD_READS} meeting chats; ${toRead.length - MAX_THREAD_READS} older ones were not read (a classic meetup-join join_url needs no search). `
          : sinceDays < MAX_SINCE_DAYS && scanned.outside_window > 0
            ? `${scanned.outside_window} older meeting chats were outside since_days (${sinceDays}). `
            : '';
        return untrustedResult({
          found: false,
          scanned,
          hint: `${widen}No meeting chat you are in matches. ${NOT_A_MEMBER_HINT}`,
        });
      } catch (err) {
        throw wrapApiError(err, 'find the meeting chat');
      }
    },
  );
}
