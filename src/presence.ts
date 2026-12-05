/**
 * Presence for `teams_get_profile`'s opt-in `include_presence`: the "last
 * seen" and "local time" lines of the Teams profile card. Fetched only when
 * asked for, never cached or stored.
 *
 *   POST https://teams.cloud.microsoft/ups/<chat-service region>/v1/presence/getpresence/
 *        [Authorization: Bearer <chat-service token>]  [{ mri }, …]
 *   → [{ mri, presence: { availability, activity, lastActiveTime?,
 *          calendarData?: { workingHours?: { timeZone?: { name } } } } }]
 *
 * NOT verified live (2026-12-02). The URL is the unified presence service
 * (UPS) as the Teams web client proxies it under its own host, and the token
 * is the chat-service one this server already captures — so the bearer only
 * ever goes to the host it was captured on, and no new bridge scope is
 * declared. If UPS refuses that token, presence reports the failure beside
 * the profiles; it never fails the lookup. The response is parsed tolerantly:
 * every field is optional, several spellings are read, and nothing throws on
 * shape.
 */
import { localIsoTime } from './model.js';
import { isValidTimeZone, readEnvVar } from '@chrischall/mcp-utils';

/** The presence region asked when `TEAMS_CHATSVC_REGION` is unset — the chat service's default. */
export const DEFAULT_PRESENCE_REGION = 'amer';

/**
 * The presence URL, in the same region as the chat service
 * (`TEAMS_CHATSVC_REGION`): New Teams proxies both under its own host by
 * region. Not a separate setting, so no new configuration surface for an
 * unverified endpoint.
 */
export function presenceUrl(env: NodeJS.ProcessEnv = process.env): string {
  const region = readEnvVar('TEAMS_CHATSVC_REGION', { env }) ?? DEFAULT_PRESENCE_REGION;
  return `https://teams.cloud.microsoft/ups/${encodeURIComponent(region)}/v1/presence/getpresence/`;
}

/** One person's presence, as the profile card shows it. Every field but the MRI is best-effort. */
export interface PersonPresence {
  mri: string;
  /** `Available`, `Busy`, `Away`, `Offline`, … */
  availability?: string;
  /** `InACall`, `InAMeeting`, `Presenting`, … */
  activity?: string;
  /** When they were last active, UTC ISO 8601. */
  lastSeen?: string;
  /** Their IANA time zone. */
  timeZone?: string;
  /** Their wall-clock time when this was read, ISO 8601 with their offset. */
  localTime?: string;
}

/** Common Windows zone names (what Exchange working hours carry) as IANA zones. */
const WINDOWS_ZONES: Record<string, string> = {
  'utc': 'UTC',
  'coordinated universal time': 'UTC',
  'hawaiian standard time': 'Pacific/Honolulu',
  'alaskan standard time': 'America/Anchorage',
  'pacific standard time': 'America/Los_Angeles',
  'us mountain standard time': 'America/Phoenix',
  'mountain standard time': 'America/Denver',
  'central standard time': 'America/Chicago',
  'eastern standard time': 'America/New_York',
  'atlantic standard time': 'America/Halifax',
  'e. south america standard time': 'America/Sao_Paulo',
  'gmt standard time': 'Europe/London',
  'greenwich standard time': 'Atlantic/Reykjavik',
  'w. europe standard time': 'Europe/Berlin',
  'romance standard time': 'Europe/Paris',
  'central europe standard time': 'Europe/Budapest',
  'central european standard time': 'Europe/Warsaw',
  'e. europe standard time': 'Europe/Chisinau',
  'fle standard time': 'Europe/Kiev',
  'gtb standard time': 'Europe/Bucharest',
  'israel standard time': 'Asia/Jerusalem',
  'south africa standard time': 'Africa/Johannesburg',
  'arabian standard time': 'Asia/Dubai',
  'india standard time': 'Asia/Kolkata',
  'singapore standard time': 'Asia/Singapore',
  'china standard time': 'Asia/Shanghai',
  'tokyo standard time': 'Asia/Tokyo',
  'aus eastern standard time': 'Australia/Sydney',
  'new zealand standard time': 'Pacific/Auckland',
};

/** A time zone as an IANA name: an IANA name as is, a known Windows name mapped, else `undefined`. */
export function zoneOf(name: string | undefined): string | undefined {
  const s = name?.trim();
  if (!s) return undefined;
  const mapped = WINDOWS_ZONES[s.toLowerCase()];
  if (mapped !== undefined) return mapped;
  return s.includes('/') && isValidTimeZone(s) ? s : undefined;
}

type Obj = Record<string, unknown>;
const obj = (v: unknown): Obj | undefined => (v !== null && typeof v === 'object' && !Array.isArray(v) ? (v as Obj) : undefined);
const str = (v: unknown): string | undefined => (typeof v === 'string' && v.trim() !== '' ? v.trim() : undefined);

function isoOf(v: unknown): string | undefined {
  const s = str(v);
  if (s === undefined) return undefined;
  const ms = Date.parse(s);
  // UPS uses 0001-01-01 for "never".
  return Number.isFinite(ms) && ms > 0 ? new Date(ms).toISOString() : undefined;
}

function zoneName(p: Obj): string | undefined {
  const hours = obj(obj(p.calendarData)?.workingHours) ?? obj(p.workingHours);
  const tz = hours?.timeZone ?? p.timeZone ?? p.timezone;
  return str(obj(tz)?.name) ?? str(tz);
}

/**
 * A presence response as one entry per person, with their local time at `now`
 * when their zone is known. A bare array or `{ value: [...] }`; never throws
 * on shape.
 */
export function parsePresenceResponse(body: unknown, now: number): PersonPresence[] {
  const list = Array.isArray(body) ? body : Array.isArray(obj(body)?.value) ? (obj(body)!.value as unknown[]) : [];
  const out: PersonPresence[] = [];
  for (const raw of list) {
    const r = obj(raw);
    const mri = str(r?.mri);
    if (r === undefined || mri === undefined) continue;
    const p = obj(r.presence) ?? {};
    const availability = str(p.availability);
    const activity = str(p.activity);
    const lastSeen = isoOf(p.lastActiveTime) ?? isoOf(p.lastSeenTime) ?? isoOf(p.lastActivityTime);
    const timeZone = zoneOf(zoneName(p));
    const localTime = timeZone !== undefined ? localIsoTime(new Date(now).toISOString(), timeZone) : undefined;
    out.push({
      mri,
      ...(availability !== undefined ? { availability } : {}),
      ...(activity !== undefined ? { activity } : {}),
      ...(lastSeen !== undefined ? { lastSeen } : {}),
      ...(timeZone !== undefined ? { timeZone } : {}),
      ...(localTime !== undefined ? { localTime } : {}),
    });
  }
  return out;
}
