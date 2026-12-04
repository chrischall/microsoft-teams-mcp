import { describe, expect, it } from 'vitest';
import { cleanGoid, isGoid, joinUrlKey, matchGoid, parseJoinUrl } from '../src/meeting-chat.js';

const THREAD = '19:meeting_ZXhhbXBsZTEyMw@thread.v2';
const CLASSIC =
  'https://teams.microsoft.com/l/meetup-join/19%3ameeting_ZXhhbXBsZTEyMw%40thread.v2/0' +
  '?context=%7b%22Tid%22%3a%2200000000-0000-0000-0000-0000000000d4%22%7d';
const SERIES = '040000008200E00074C5B7101A82E00800000000D0D6A79F81A2DC010000000000000000100000002E6B83DFACC35643A5AE3E04B7C84C36';
/** The 2026-11-24 occurrence of SERIES: bytes 16-19 = 07EA 0B 18. */
const OCCURRENCE = SERIES.slice(0, 32) + '07EA0B18' + SERIES.slice(40);

describe('parseJoinUrl', () => {
  it('reads the meeting thread id out of a classic meetup-join link', () => {
    expect(parseJoinUrl(CLASSIC)).toEqual({ kind: 'thread', threadId: THREAD, key: `thread:${THREAD}` });
  });

  it('accepts upper-case escapes, a mixed-case host, and the other Teams hosts', () => {
    const upper = CLASSIC.replace('19%3ameeting', '19%3Ameeting').replace('%40thread', '%40thread').replace('teams.microsoft.com', 'Teams.Microsoft.COM');
    expect(parseJoinUrl(upper)).toMatchObject({ kind: 'thread', threadId: THREAD });
    expect(parseJoinUrl(CLASSIC.replace('teams.microsoft.com', 'teams.cloud.microsoft'))).toMatchObject({ threadId: THREAD });
    expect(parseJoinUrl(CLASSIC.replace('teams.microsoft.com', 'teams.live.com'))).toMatchObject({ threadId: THREAD });
  });

  it('reads the numeric id of a short /meet/ link, ignoring the passcode', () => {
    expect(parseJoinUrl('https://teams.microsoft.com/meet/2468013579123?p=AbCdEf123')).toEqual({
      kind: 'meet',
      meetingId: '2468013579123',
      key: 'meet:2468013579123',
    });
    expect(parseJoinUrl('https://teams.microsoft.com/meet/2468013579123/')).toMatchObject({ meetingId: '2468013579123' });
  });

  it('trims surrounding whitespace and angle brackets an email client adds', () => {
    expect(parseJoinUrl(`  <${CLASSIC}>  `)).toMatchObject({ threadId: THREAD });
  });

  it('refuses a meetup-join link whose path is not a meeting thread id', () => {
    expect(() => parseJoinUrl('https://teams.microsoft.com/l/meetup-join/19%3agroup0001%40thread.v2/0')).toThrow(/meeting chat id/);
    expect(() => parseJoinUrl('https://teams.microsoft.com/l/meetup-join/19%3ameeting_a%2Fb%40thread.v2/0')).toThrow(/meeting chat id/);
  });

  it('refuses a link that is not a Teams join link, naming what is accepted', () => {
    expect(() => parseJoinUrl('http://teams.microsoft.com/meet/123')).toThrow(/https/);
    expect(() => parseJoinUrl('https://evil.example/l/meetup-join/19%3ameeting_x%40thread.v2/0')).toThrow(/Teams join link/);
    expect(() => parseJoinUrl('https://teams.microsoft.com.evil.example/meet/123')).toThrow(/Teams join link/);
    expect(() => parseJoinUrl('https://teams.microsoft.com/l/chat/0/0')).toThrow(/Teams join link/);
    expect(() => parseJoinUrl('not a url')).toThrow(/Teams join link/);
  });

  it('refuses a Safe Links wrapped URL with a hint to unwrap it', () => {
    const wrapped = `https://nam12.safelinks.protection.outlook.com/?url=${encodeURIComponent(CLASSIC)}&data=x`;
    let err: unknown;
    try {
      parseJoinUrl(wrapped);
    } catch (e) {
      err = e;
    }
    expect(String((err as Error).message)).toMatch(/Safe Links/);
    expect((err as { hint?: string }).hint).toMatch(/url=/);
  });
});

describe('joinUrlKey', () => {
  it('keys a classic link by its thread id and a short one by its id, whatever the host or query', () => {
    expect(joinUrlKey(CLASSIC)).toBe(`thread:${THREAD}`);
    expect(joinUrlKey('https://teams.cloud.microsoft/meet/2468013579123?p=other')).toBe('meet:2468013579123');
    expect(joinUrlKey('HTTPS://TEAMS.MICROSOFT.COM/meet/2468013579123/')).toBe('meet:2468013579123');
  });

  it('keys any other https link by lower-case host and decoded path, without query or trailing slash', () => {
    expect(joinUrlKey('https://Example.COM/a%20b/?x=1')).toBe('url:example.com/a b');
    expect(joinUrlKey('https://example.com/a b')).toBe('url:example.com/a b');
  });

  it('is undefined for what is not a URL', () => {
    expect(joinUrlKey('nope')).toBeUndefined();
    expect(joinUrlKey('')).toBeUndefined();
  });
});

describe('GlobalObjectId normalisation', () => {
  it('recognises hex GOIDs only', () => {
    expect(isGoid(SERIES)).toBe(true);
    expect(isGoid(SERIES.toLowerCase())).toBe(true);
    expect(isGoid('040000008200E00074C5B7101A82E008')).toBe(false); // too short to hold the date
    expect(isGoid(`${SERIES}zz`)).toBe(false);
  });

  it('zeroes the instance-date bytes (16-19, hex 32-39) and upper-cases', () => {
    expect(cleanGoid(OCCURRENCE.toLowerCase())).toBe(SERIES);
    expect(cleanGoid(SERIES)).toBe(SERIES);
  });

  it('calls an identical id exact, an occurrence of the series a series match, and anything else no match', () => {
    expect(matchGoid(SERIES, SERIES)).toBe('exact');
    expect(matchGoid(SERIES.toLowerCase(), SERIES)).toBe('exact');
    expect(matchGoid(OCCURRENCE, SERIES)).toBe('series');
    expect(matchGoid(SERIES, OCCURRENCE)).toBe('series');
    expect(matchGoid(SERIES.replace(/C36$/, 'C37'), SERIES)).toBeUndefined();
    expect(matchGoid('not-hex', SERIES)).toBeUndefined();
  });
});
