/**
 * From an Outlook calendar event to its Teams meeting chat: the pure parts.
 *
 * Two keys an event carries can name its chat.
 *
 * The join link (Outlook's `OnlineMeeting.JoinUrl` / `OnlineMeetingUrl`) comes
 * in two shapes:
 *   - classic `https://teams.microsoft.com/l/meetup-join/19%3ameeting_<…>%40thread.v2/0?context=…`,
 *     whose path IS the meeting chat's thread id;
 *   - short `https://teams.microsoft.com/meet/<numeric id>?p=<passcode>`, which
 *     names no thread, so it can only be matched against the join link a
 *     meeting chat's thread stores (`recap.ts` `parseMeetingInfo`).
 *
 * The `iCalUId` is an Outlook GlobalObjectId in hex: a 16-byte class id, then
 * at bytes 16-19 (hex characters 32-39) the instance date — year (2 bytes),
 * month, day — of one occurrence of a recurring series, zeros for the series
 * itself and for a one-off meeting, then the rest. A meeting chat's thread
 * stores the series (or one-off) id, so an occurrence matches its series once
 * those four bytes are zeroed (the "clean" GOID).
 */
import { McpToolError } from '@chrischall/mcp-utils';

/** Hosts a Teams join link is served from. */
const TEAMS_HOSTS = new Set(['teams.microsoft.com', 'teams.cloud.microsoft', 'teams.live.com']);

const MEETING_THREAD = /^19:meeting_[A-Za-z0-9_-]+@thread\.v2$/;
const MEET_ID = /^\d{6,30}$/;
/** An Outlook GlobalObjectId as hex — long enough to hold the instance date. */
const GOID = /^[0-9a-f]{40,256}$/i;
const SAFE_LINKS = /(^|\.)safelinks\.protection\.outlook\.com$/i;

const JOIN_URL_HINT =
  'Pass the Teams join link as Outlook gives it (the event\'s onlineMeeting.joinUrl): ' +
  'https://teams.microsoft.com/l/meetup-join/19%3ameeting_…%40thread.v2/… or https://teams.microsoft.com/meet/<id>?p=…; ' +
  'or pass ical_uid instead.';

export type JoinUrl =
  | { kind: 'thread'; threadId: string; key: string }
  | { kind: 'meet'; meetingId: string; key: string };

function toUrl(raw: string): URL | undefined {
  const s = raw.trim().replace(/^<(.*)>$/, '$1').trim();
  try {
    return new URL(s);
  } catch {
    return undefined;
  }
}

function decode(segment: string): string | undefined {
  try {
    return decodeURIComponent(segment);
  } catch {
    return undefined;
  }
}

/** The path's non-empty segments, decoded (`undefined` for a bad escape). */
function segments(url: URL): (string | undefined)[] {
  return url.pathname.split('/').filter((s) => s !== '').map(decode);
}

/** A Teams join link's shape, or `undefined` when it is not one. Never throws. */
function readJoinUrl(url: URL): JoinUrl | { kind: 'bad_thread' } | undefined {
  if (url.protocol !== 'https:' || !TEAMS_HOSTS.has(url.hostname.toLowerCase())) return undefined;
  const parts = segments(url);
  if (parts[0] === 'l' && parts[1] === 'meetup-join' && parts.length >= 3) {
    const threadId = parts[2];
    if (threadId === undefined || !MEETING_THREAD.test(threadId)) return { kind: 'bad_thread' };
    return { kind: 'thread', threadId, key: `thread:${threadId}` };
  }
  if (parts[0] === 'meet' && parts.length === 2 && parts[1] !== undefined && MEET_ID.test(parts[1])) {
    return { kind: 'meet', meetingId: parts[1], key: `meet:${parts[1]}` };
  }
  return undefined;
}

/**
 * Parse a `join_url` argument. Throws an `McpToolError` with a hint for
 * anything that is not a Teams join link — including a Safe Links wrapper,
 * which is never unwrapped here.
 */
export function parseJoinUrl(raw: string): JoinUrl {
  const url = toUrl(raw);
  if (url !== undefined && SAFE_LINKS.test(url.hostname)) {
    throw new McpToolError('join_url is a Microsoft Defender Safe Links wrapper, not the Teams join link itself.', {
      hint: "Pass the event's own join link (onlineMeeting.joinUrl from the Outlook event), or the decoded url= parameter of this link.",
    });
  }
  if (url !== undefined && url.protocol !== 'https:') {
    throw new McpToolError('join_url must be an https Teams join link.', { hint: JOIN_URL_HINT });
  }
  const parsed = url !== undefined ? readJoinUrl(url) : undefined;
  if (parsed?.kind === 'bad_thread') {
    throw new McpToolError('join_url is a meetup-join link whose path is not a meeting chat id (19:meeting_…@thread.v2).', {
      hint: JOIN_URL_HINT,
    });
  }
  if (parsed === undefined) throw new McpToolError('join_url is not a Teams join link.', { hint: JOIN_URL_HINT });
  return parsed;
}

/**
 * A join link reduced for comparison: a classic link by its thread id, a short
 * one by its numeric id (passcode and host ignored), anything else by its
 * lower-case host and decoded path with no query or trailing slash.
 * `undefined` for what is not a URL. Never throws.
 */
export function joinUrlKey(raw: string): string | undefined {
  const url = toUrl(raw);
  if (url === undefined || !/^https?:$/.test(url.protocol)) return undefined;
  const teams = readJoinUrl(new URL(url.href.replace(/^http:/i, 'https:')));
  if (teams !== undefined && teams.kind !== 'bad_thread') return teams.key;
  const path = decode(url.pathname) ?? url.pathname;
  return `url:${url.hostname.toLowerCase()}${path.replace(/\/+$/, '')}`;
}

/** Whether `s` is a hex GlobalObjectId long enough to carry the instance date. */
export function isGoid(s: string): boolean {
  return GOID.test(s);
}

/** The GOID upper-cased with its instance-date bytes (16-19, hex 32-39) zeroed: the series' id. */
export function cleanGoid(goid: string): string {
  if (!GOID.test(goid)) throw new Error('not a GlobalObjectId');
  const up = goid.toUpperCase();
  return `${up.slice(0, 32)}00000000${up.slice(40)}`;
}

/**
 * How an event's GOID matches a meeting chat's: `exact` (the same id), `series`
 * (they differ only in the instance date — an occurrence and its series), or
 * `undefined`.
 */
export function matchGoid(eventUid: string, meetingUid: string): 'exact' | 'series' | undefined {
  if (!GOID.test(eventUid) || !GOID.test(meetingUid)) return undefined;
  if (eventUid.toUpperCase() === meetingUid.toUpperCase()) return 'exact';
  return cleanGoid(eventUid) === cleanGoid(meetingUid) ? 'series' : undefined;
}
