import { afterEach, describe, expect, it, vi } from 'vitest';
import { McpToolError } from '@chrischall/mcp-utils';
import { createTestHarness, parseToolResult } from '@chrischall/mcp-utils/test';
import type { ChatServiceClient, RawConversation, RawThread } from '../../src/chatsvc.js';
import { MAX_THREAD_READS, registerMeetingChatTools } from '../../src/tools/meeting-chat.js';
import { DAY, fakeChatsvc, pinClock, rawConv } from './fake-chatsvc.js';

const NOW = 1_760_000_000_000;
const ORG = '00000000-0000-0000-0000-0000000000c3';
const TENANT = '00000000-0000-0000-0000-0000000000d4';
const SERIES = '040000008200E00074C5B7101A82E00800000000D0D6A79F81A2DC010000000000000000100000002E6B83DFACC35643A5AE3E04B7C84C36';
const ONE_OFF_UID = '040000008200E00074C5B7101A82E00800000000AAAAAAAAAAAAAAAA0000000000000000100000002E6B83DFACC35643A5AE3E04B7C84C36';
const OTHER_UID = '040000008200E00074C5B7101A82E00800000000BBBBBBBBBBBBBBBB0000000000000000100000002E6B83DFACC35643A5AE3E04B7C84C36';
const occurrenceOf = (uid: string, ymd: string) => uid.slice(0, 32) + ymd + uid.slice(40);

const STANDUP = '19:meeting_c3RhbmR1cA@thread.v2';
const KICKOFF = '19:meeting_a2lja29mZg@thread.v2';
const REVIEW = '19:meeting_cmV2aWV3@thread.v2';
const GROUP = '19:group0001@thread.v2';

const classicUrl = (thread: string) =>
  `https://teams.microsoft.com/l/meetup-join/${encodeURIComponent(thread)}/0?context=%7b%22Tid%22%3a%22${TENANT}%22%7d`;
const SHORT_URL = 'https://teams.microsoft.com/meet/2468013579123?p=AbCdEf123';

const meetingJson = (o: Record<string, unknown>) => ({ organizerId: ORG, tenantId: TENANT, ...o });
const STANDUP_MEETING = meetingJson({
  subject: 'Team Standup',
  iCalUid: SERIES,
  meetingType: 'Recurring',
  startTime: '2025-02-25T15:00:00+00:00',
  meetingJoinUrl: classicUrl(STANDUP),
});
const KICKOFF_MEETING = meetingJson({
  subject: 'Project Kickoff',
  iCalUid: ONE_OFF_UID,
  meetingType: 'Scheduled',
  startTime: '2025-10-08T14:00:00Z',
  meetingJoinUrl: 'https://teams.microsoft.com/meet/2468013579123?p=AbCdEf123',
});
const REVIEW_MEETING = meetingJson({
  subject: 'Project Kickoff',
  iCalUid: OTHER_UID,
  meetingType: 'Scheduled',
  startTime: '2025-09-01T14:00:00Z',
  meetingJoinUrl: classicUrl(REVIEW),
});

/** A meeting chat; with `listed`, the listing carries the meeting JSON in threadProperties. */
function meetingConv(id: string, topic: string, at: number, listed?: Record<string, unknown>): RawConversation {
  const c = rawConv(id, { topic, at });
  return { ...c, threadProperties: { ...c.threadProperties, ...(listed ? { meeting: JSON.stringify(listed) } : {}) } };
}

const thread = (id: string, meeting?: Record<string, unknown>): RawThread => ({
  id,
  properties: { topic: 'x', ...(meeting ? { meeting: JSON.stringify(meeting) } : {}) },
});

function chatsvcWith(convs: RawConversation[], threads: Record<string, RawThread | Error>) {
  const getThread = vi.fn(async (id: string) => {
    const t = threads[id];
    if (t instanceof Error) throw t;
    if (t === undefined) throw new McpToolError('Teams chat service returned HTTP 404.', { status: 404, kind: 'http' });
    return t;
  });
  return { chatsvc: fakeChatsvc(convs, { getThread }), getThread };
}

const DEFAULT_CONVS = () => [
  meetingConv(STANDUP, 'Team Standup', NOW - DAY),
  meetingConv(KICKOFF, 'Project Kickoff', NOW - 2 * DAY),
  meetingConv(REVIEW, 'Project Kickoff', NOW - 3 * DAY),
  rawConv(GROUP, { topic: 'Lunch', at: NOW - DAY }),
];
const DEFAULT_THREADS = () => ({
  [STANDUP]: thread(STANDUP, STANDUP_MEETING),
  [KICKOFF]: thread(KICKOFF, KICKOFF_MEETING),
  [REVIEW]: thread(REVIEW, REVIEW_MEETING),
});

async function call(chatsvc: ChatServiceClient, args: Record<string, unknown>) {
  const harness = await createTestHarness((server) => registerMeetingChatTools(server, { chatsvc }));
  try {
    return await harness.callTool('teams_find_meeting_chat', args);
  } finally {
    await harness.close();
  }
}

const errorText = (r: { content?: unknown[] }) => (r.content?.[0] as { text?: string })?.text ?? '';
type Out = Record<string, any>;

describe('teams_find_meeting_chat', () => {
  afterEach(() => vi.useRealTimers());

  it('resolves a classic join link straight to its thread, reading only that thread', async () => {
    pinClock(NOW);
    const { chatsvc, getThread } = chatsvcWith(DEFAULT_CONVS(), DEFAULT_THREADS());
    const res = await call(chatsvc, { join_url: classicUrl(STANDUP) });
    const out = parseToolResult(res) as Out;

    expect(getThread).toHaveBeenCalledTimes(1);
    expect(getThread).toHaveBeenCalledWith(STANDUP);
    expect(out.found).toBe(true);
    expect(out.matched_by).toBe('join_url_thread_id');
    expect(out.conversation).toEqual({ id: STANDUP, kind: 'meeting', title: 'Team Standup' });
    expect(out.meeting).toEqual({
      subject: 'Team Standup',
      recurring: true,
      seriesStart: '2025-02-25T15:00:00.000Z',
      joinUrl: classicUrl(STANDUP),
      iCalUid: SERIES,
    });
    const next = (out.next as string[]).join('\n');
    for (const tool of ['teams_list_messages', 'teams_send_message', 'teams_get_meeting_recap', 'teams_get_transcript']) {
      expect(next).toContain(tool);
    }
    expect(next).toContain(STANDUP);
    // Third-party text (subjects, titles) is fenced as untrusted.
    expect(errorText(res)).toMatch(/untrusted_content/);
  });

  it('says the user is not in the meeting chat when its thread cannot be read (403/404)', async () => {
    pinClock(NOW);
    const forbidden = new McpToolError('Teams chat service returned HTTP 403.', { status: 403, kind: 'http' });
    const { chatsvc } = chatsvcWith(DEFAULT_CONVS(), { [STANDUP]: forbidden });
    const out = parseToolResult(await call(chatsvc, { join_url: classicUrl(STANDUP) })) as Out;
    expect(out.found).toBe(false);
    expect(out.conversation_id).toBe(STANDUP);
    expect(out.reason).toMatch(/not in this meeting's chat/);
    expect(out.hint).toMatch(/member/);
  });

  it('matches a short /meet/ link from meeting JSON the listing already carries, with no thread reads', async () => {
    pinClock(NOW);
    const convs = [
      meetingConv(STANDUP, 'Team Standup', NOW - DAY, STANDUP_MEETING),
      meetingConv(KICKOFF, 'Project Kickoff', NOW - 2 * DAY, KICKOFF_MEETING),
    ];
    const { chatsvc, getThread } = chatsvcWith(convs, {});
    const out = parseToolResult(await call(chatsvc, { join_url: 'https://teams.cloud.microsoft/meet/2468013579123?p=zzz' })) as Out;

    expect(getThread).not.toHaveBeenCalled();
    expect(out.found).toBe(true);
    expect(out.matched_by).toBe('join_url');
    expect(out.conversation.id).toBe(KICKOFF);
    expect(out.meeting.recurring).toBe(false);
  });

  it('reads meeting chat threads, newest first, when the listing has no meeting JSON', async () => {
    pinClock(NOW);
    const { chatsvc, getThread } = chatsvcWith(DEFAULT_CONVS(), DEFAULT_THREADS());
    const out = parseToolResult(await call(chatsvc, { join_url: SHORT_URL })) as Out;

    expect(out.found).toBe(true);
    expect(out.conversation.id).toBe(KICKOFF);
    expect(out.matched_by).toBe('join_url');
    // Never the group chat: only meeting chats are read.
    expect(getThread.mock.calls.map((c) => c[0])).not.toContain(GROUP);
    expect(getThread.mock.calls[0][0]).toBe(STANDUP);
    expect(out.scanned).toMatchObject({ thread_reads: expect.any(Number), capped: false });
  });

  it("matches an occurrence's iCalUId to its series' chat, saying it was a series match", async () => {
    pinClock(NOW);
    const { chatsvc } = chatsvcWith(DEFAULT_CONVS(), DEFAULT_THREADS());
    const out = parseToolResult(await call(chatsvc, { ical_uid: occurrenceOf(SERIES, '07E90A01').toLowerCase() })) as Out;
    expect(out.found).toBe(true);
    expect(out.conversation.id).toBe(STANDUP);
    expect(out.matched_by).toBe('ical_uid_series');
  });

  // #170: the scan used to stop at the first batch holding ANY id match, so a
  // series-only match in an early batch hid the exact chat in a later one.
  it('keeps reading past a series-only match until it finds the exact chat in a later batch', async () => {
    pinClock(NOW);
    const near = (n: number) => `19:meeting_ZmlsbGVy${n}@thread.v2`;
    const EXACT = '19:meeting_ZXhhY3Q@thread.v2';
    const SERIES_ONLY = '19:meeting_c2VyaWVz@thread.v2';
    const convs = [
      meetingConv(SERIES_ONLY, 'Project Kickoff', NOW - DAY),
      ...[1, 2, 3, 4, 5].map((n) => meetingConv(near(n), `Other ${n}`, NOW - (1 + n / 10) * DAY)),
      meetingConv(EXACT, 'Project Kickoff', NOW - 3 * DAY),
    ];
    const threads: Record<string, RawThread> = {
      [SERIES_ONLY]: thread(SERIES_ONLY, meetingJson({ subject: 'Project Kickoff', iCalUid: occurrenceOf(ONE_OFF_UID, '07E90A01'), meetingType: 'Scheduled' })),
      [EXACT]: thread(EXACT, meetingJson({ subject: 'Project Kickoff', iCalUid: ONE_OFF_UID, meetingType: 'Scheduled' })),
    };
    for (const n of [1, 2, 3, 4, 5]) threads[near(n)] = thread(near(n), meetingJson({ subject: `Other ${n}`, iCalUid: OTHER_UID.replace('BBBB', `BB0${n}`) }));
    const { chatsvc } = chatsvcWith(convs, threads);
    const out = parseToolResult(await call(chatsvc, { ical_uid: ONE_OFF_UID })) as Out;
    expect(out.found).toBe(true);
    expect(out.conversation.id).toBe(EXACT);
    expect(out.matched_by).toBe('ical_uid_exact');
  });

  it("still stops early on an occurrence's series chat: that is the best match it can have", async () => {
    pinClock(NOW);
    const many = Array.from({ length: 20 }, (_, n) => `19:meeting_bWFueQ${n}@thread.v2`);
    const convs = [meetingConv(STANDUP, 'Team Standup', NOW - DAY), ...many.map((id, n) => meetingConv(id, `M${n}`, NOW - (2 + n) * DAY))];
    const threads: Record<string, RawThread> = { [STANDUP]: thread(STANDUP, STANDUP_MEETING) };
    for (const id of many) threads[id] = thread(id, meetingJson({ subject: 'x', iCalUid: OTHER_UID }));
    const { chatsvc, getThread } = chatsvcWith(convs, threads);
    const out = parseToolResult(await call(chatsvc, { ical_uid: occurrenceOf(SERIES, '07E90A01') })) as Out;
    expect(out.conversation.id).toBe(STANDUP);
    expect(out.matched_by).toBe('ical_uid_series');
    expect(getThread.mock.calls.length).toBeLessThanOrEqual(4);
  });

  it('calls an identical iCalUId an exact match', async () => {
    pinClock(NOW);
    const { chatsvc } = chatsvcWith(DEFAULT_CONVS(), DEFAULT_THREADS());
    const out = parseToolResult(await call(chatsvc, { ical_uid: ONE_OFF_UID })) as Out;
    expect(out.conversation.id).toBe(KICKOFF);
    expect(out.matched_by).toBe('ical_uid_exact');
  });

  it('never guesses between meeting chats that share a subject: it returns the candidates', async () => {
    pinClock(NOW);
    const { chatsvc } = chatsvcWith(DEFAULT_CONVS(), DEFAULT_THREADS());
    const out = parseToolResult(await call(chatsvc, { subject: 'project kickoff' })) as Out;
    expect(out.found).toBe(false);
    expect(out.ambiguous).toBe(true);
    expect(out.match_count).toBe(2);
    expect(out.candidates.map((c: Out) => c.conversation.id).sort()).toEqual([KICKOFF, REVIEW].sort());
    expect(out.hint).toMatch(/ical_uid|join_url/);
  });

  it('narrows a subject match by date: a one-off meeting must be on (about) that day', async () => {
    pinClock(NOW);
    const { chatsvc } = chatsvcWith(DEFAULT_CONVS(), DEFAULT_THREADS());
    const out = parseToolResult(await call(chatsvc, { subject: 'Project Kickoff', date: '2025-10-08' })) as Out;
    expect(out.found).toBe(true);
    expect(out.conversation.id).toBe(KICKOFF);
    expect(out.matched_by).toBe('subject');
  });

  it('a recurring series matches any date on or after it started', async () => {
    pinClock(NOW);
    const { chatsvc } = chatsvcWith(DEFAULT_CONVS(), DEFAULT_THREADS());
    const later = parseToolResult(await call(chatsvc, { subject: 'standup', date: '2025-10-01' })) as Out;
    expect(later.found).toBe(true);
    const before = parseToolResult(await call(chatsvc, { subject: 'standup', date: '2024-10-01' })) as Out;
    expect(before.found).toBe(false);
  });

  it('prefers an id match over a subject match when both are given', async () => {
    pinClock(NOW);
    const { chatsvc } = chatsvcWith(DEFAULT_CONVS(), DEFAULT_THREADS());
    const out = parseToolResult(await call(chatsvc, { ical_uid: SERIES, subject: 'Project Kickoff' })) as Out;
    expect(out.conversation.id).toBe(STANDUP);
    expect(out.matched_by).toBe('ical_uid_exact');
  });

  it('reports what was scanned, and why the chat may not exist, when nothing matches', async () => {
    pinClock(NOW);
    const { chatsvc } = chatsvcWith(DEFAULT_CONVS(), DEFAULT_THREADS());
    const out = parseToolResult(await call(chatsvc, { ical_uid: occurrenceOf(SERIES, '00000000').replace(/C36$/, 'C99') })) as Out;
    expect(out.found).toBe(false);
    expect(out.scanned).toEqual(expect.objectContaining({ meeting_chats: 3, thread_reads: 3, from_listing: 0, capped: false }));
    expect(out.hint).toMatch(/joins or posts|member/);
  });

  it(`reads at most ${MAX_THREAD_READS} threads and says the bound cut the scan short`, async () => {
    pinClock(NOW);
    const convs = Array.from({ length: MAX_THREAD_READS + 5 }, (_, i) =>
      meetingConv(`19:meeting_bWVldGluZw${i}@thread.v2`, `Meeting ${i}`, NOW - (i + 1) * 60_000),
    );
    const threads = Object.fromEntries(convs.map((c, i) => [c.id, thread(c.id, meetingJson({ subject: `Meeting ${i}`, iCalUid: OTHER_UID }))]));
    const { chatsvc, getThread } = chatsvcWith(convs, threads);
    const out = parseToolResult(await call(chatsvc, { join_url: SHORT_URL })) as Out;
    expect(getThread).toHaveBeenCalledTimes(MAX_THREAD_READS);
    expect(out.found).toBe(false);
    expect(out.scanned).toMatchObject({ thread_reads: MAX_THREAD_READS, capped: true });
    expect(out.hint).toMatch(/since_days|ical_uid|older/);
  });

  it('skips meeting chats with no activity inside since_days', async () => {
    pinClock(NOW);
    const convs = [meetingConv(KICKOFF, 'Project Kickoff', NOW - 400 * DAY)];
    const { chatsvc, getThread } = chatsvcWith(convs, { [KICKOFF]: thread(KICKOFF, KICKOFF_MEETING) });
    const out = parseToolResult(await call(chatsvc, { join_url: SHORT_URL })) as Out;
    expect(getThread).not.toHaveBeenCalled();
    expect(out.found).toBe(false);
    expect(out.scanned).toMatchObject({ outside_window: 1 });

    const wide = parseToolResult(await call(chatsvc, { join_url: SHORT_URL, since_days: 500 })) as Out;
    expect(wide.found).toBe(true);
  });

  it('skips a meeting chat whose thread cannot be read, and counts it', async () => {
    pinClock(NOW);
    const threads = { ...DEFAULT_THREADS(), [STANDUP]: new McpToolError('HTTP 403', { status: 403, kind: 'http' }) };
    const { chatsvc } = chatsvcWith(DEFAULT_CONVS(), threads);
    const out = parseToolResult(await call(chatsvc, { join_url: SHORT_URL })) as Out;
    expect(out.found).toBe(true);
    expect(out.scanned.unreadable).toBe(1);
  });

  it('needs at least one of join_url, ical_uid or subject', async () => {
    const { chatsvc } = chatsvcWith([], {});
    const res = await call(chatsvc, {});
    expect(res.isError).toBe(true);
    expect(errorText(res)).toMatch(/join_url|ical_uid|subject/);
  });

  it('refuses an iCalUId that is not a hex GlobalObjectId, and a join link that is not one', async () => {
    const { chatsvc } = chatsvcWith([], {});
    const bad = await call(chatsvc, { ical_uid: 'abc@example.com' });
    expect(bad.isError).toBe(true);
    expect(errorText(bad)).toMatch(/ical_uid/);
    const link = await call(chatsvc, { join_url: 'https://example.com/meet/1' });
    expect(link.isError).toBe(true);
  });

  it('only accepts date with subject, as a real day', async () => {
    const { chatsvc } = chatsvcWith([], {});
    expect((await call(chatsvc, { subject: 'x', date: '2025-02-30' })).isError).toBe(true);
  });
});
