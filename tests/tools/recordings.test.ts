import { describe, expect, it, vi } from 'vitest';
import { createTestHarness, parseToolResult } from '@chrischall/mcp-utils/test';
import { McpToolError } from '@chrischall/mcp-utils';
import type { ChatServiceClient, GetMessagesOptions, RawConversation, RawMessage } from '../../src/chatsvc.js';
import { registerRecordingsTools } from '../../src/tools/recordings.js';
import { registerTranscriptTools } from '../../src/tools/transcript.js';
import { fakeChatsvc, messagesFrom, rawConv, rawMsg } from './fake-chatsvc.js';

const SINCE = 1_797_000_000_000;
const HOUR = 3_600_000;
const iso = (ms: number) => new Date(ms).toISOString();

const MEETING = '19:meeting_abc0001@thread.v2';
const ADHOC = '19:aaaa_bbbb@unq.gbl.spaces';
const CHANNEL = '19:chan0001@thread.tacv2';
const TEAM = '19:team0001@thread.tacv2';
const QUIET = '19:group0001@thread.v2';
const OLD = '19:group0002@thread.v2';

const obj = (n: number) => `0-wus-d1-${n.toString(16).padStart(32, '0')}`;

function recording(
  at: number,
  n: number,
  opts: { conv?: string; rootId?: number; transcript?: boolean; version?: number } = {},
): RawMessage {
  return {
    ...rawMsg(at, { conv: opts.conv ?? MEETING, rootId: opts.rootId, version: opts.version }),
    messagetype: 'RichText/Media_CallRecording',
    composetime: iso(at),
    content:
      '<URIObject type="Video.2/CallRecording.1"><RecordingStatus status="Success" code="200" />' +
      `<Title>Recording ${n}</Title><Identifiers><Id type="AMSDocumentID" value="${obj(n)}" /></Identifiers>` +
      '<RecordingContent duration="0:12:18.02">' +
      (opts.transcript === false ? '' : '<item type="amsTranscript" uri="https://example.invalid/transcript" />') +
      `<item type="onedriveForBusinessVideo" uri="https://contoso-my.sharepoint.com/play/${n}" />` +
      '</RecordingContent></URIObject>',
  };
}

function serve(convs: RawConversation[], byId: Record<string, RawMessage[] | Error>, overrides = {}): ChatServiceClient {
  return fakeChatsvc(convs, {
    getMessages: vi.fn(async (id: string, opts: GetMessagesOptions) => {
      const m = byId[id] ?? [];
      if (m instanceof Error) throw m;
      return messagesFrom(m)(id, opts);
    }),
    ...overrides,
  });
}

async function raw(chatsvc: ChatServiceClient, args: Record<string, unknown> = {}) {
  const h = await createTestHarness((server) => registerRecordingsTools(server, { chatsvc }));
  try {
    return await h.callTool('teams_list_recordings', { since: iso(SINCE), ...args });
  } finally {
    await h.close();
  }
}
const list = async (chatsvc: ChatServiceClient, args: Record<string, unknown> = {}) =>
  parseToolResult(await raw(chatsvc, args)) as Record<string, any>;

const meeting = (at = SINCE + 5 * HOUR) => rawConv(MEETING, { topic: 'Weekly sync', at });

describe('teams_list_recordings', () => {
  it('lists recordings of chats, channels and unscheduled calls, oldest first', async () => {
    const chatsvc = serve(
      [
        meeting(),
        rawConv(ADHOC, { at: SINCE + 2 * HOUR, sender: 'Example Friend' }),
        // A recording posted as a channel reply moves only lastUpdatedMessageId.
        {
          ...rawConv(CHANNEL, { topic: 'Design', at: SINCE - 48 * HOUR, spaceId: TEAM }),
          lastUpdatedMessageId: SINCE + 3 * HOUR,
        },
        rawConv(TEAM, { topic: 'Platform Team', at: SINCE - 48 * HOUR }),
        rawConv(QUIET, { topic: 'Lunch', at: SINCE + HOUR }),
        rawConv(OLD, { topic: 'Old', at: SINCE - HOUR }),
      ],
      {
        [MEETING]: [recording(SINCE + 5 * HOUR, 1), recording(SINCE - 5 * HOUR, 9)],
        [ADHOC]: [recording(SINCE + 2 * HOUR, 2, { conv: ADHOC })],
        [CHANNEL]: [recording(SINCE + 3 * HOUR, 3, { conv: CHANNEL, rootId: SINCE - 48 * HOUR })],
        [QUIET]: [rawMsg(SINCE + HOUR, { conv: QUIET })],
      },
    );
    const out = await list(chatsvc);
    expect(out.untrusted_content).toBe(true);
    expect(out.recordings.map((r: any) => [r.conversation, r.kind])).toEqual([
      [ADHOC, 'oneOnOne'],
      [CHANNEL, 'channel'],
      [MEETING, 'meeting'],
    ]);
    expect(out.recordings[2]).toEqual({
      conversation: MEETING,
      title: 'Weekly sync',
      kind: 'meeting',
      recording_id: String(SINCE + 5 * HOUR),
      time: iso(SINCE + 5 * HOUR),
      recording_title: 'Recording 1',
      duration: '0:12:18',
      play_url: 'https://contoso-my.sharepoint.com/play/1',
    });
    expect(out.recordings[1].team).toBe('Platform Team');
    // A chat with no recording is no error, and an inactive one is not read.
    expect(out.errors).toBeUndefined();
    expect(out.conversations_read).toBe(4);
    expect(chatsvc.getMessages).not.toHaveBeenCalledWith(OLD, expect.anything());
  });

  it('keeps going past a conversation that fails, naming it, and counts an unreachable one', async () => {
    const out = await list(
      serve(
        [meeting(), rawConv(QUIET, { topic: 'Broken', at: SINCE + HOUR }), rawConv(OLD, { topic: 'Gone', at: SINCE + HOUR })],
        {
          [MEETING]: [recording(SINCE + HOUR, 1)],
          [QUIET]: new McpToolError('Teams answered 500.', { status: 500 }),
          [OLD]: new McpToolError('Gone.', { status: 404 }),
        },
      ),
    );
    expect(out.recordings).toHaveLength(1);
    expect(out.errors).toEqual([{ conversation: QUIET, title: 'Broken', kind: 'group', error: 'Teams answered 500.' }]);
    expect(out.skipped_unreachable).toBe(1);
  });

  it('fails the call when every read failed', async () => {
    const r = await raw(serve([meeting()], { [MEETING]: new McpToolError('Teams answered 500.', { status: 500 }) }));
    expect(r.isError).toBe(true);
  });

  it('lists every recording of one chat, past the 20 teams_get_transcript lists', async () => {
    const msgs = Array.from({ length: 30 }, (_, i) => recording(SINCE + (i + 1) * 1000, i + 1));
    const out = await list(serve([meeting()], { [MEETING]: msgs }));
    expect(out.recordings).toHaveLength(30);
    expect(out.truncated).toBeUndefined();
  });

  it('includes both bounds and nothing outside them', async () => {
    const until = SINCE + 2 * HOUR;
    const msgs = [SINCE - 1, SINCE, until, until + 1].map((t, i) => recording(t, i + 1));
    const out = await list(serve([meeting()], { [MEETING]: msgs }), { until: iso(until) });
    expect(out.recordings.map((r: any) => r.recording_id)).toEqual([String(SINCE), String(until)]);
    expect(out.until).toBe(iso(until));
  });

  it('reads a time with no zone as UTC, and refuses a bad time or until before since', async () => {
    const chatsvc = serve([], {});
    expect((await list(chatsvc, { since: '2026-12-01T00:00:00' })).since).toBe('2026-12-01T00:00:00.000Z');
    expect((await raw(chatsvc, { since: 'yesterday' })).isError).toBe(true);
    expect((await raw(chatsvc, { until: iso(SINCE - 1) })).isError).toBe(true);
  });

  it('lists a recording posted before since but changed after it, marked, as its transcript may be new', async () => {
    const out = await list(
      serve([meeting()], { [MEETING]: [recording(SINCE - HOUR, 1, { version: SINCE + HOUR }), recording(SINCE - HOUR + 1, 2)] }),
    );
    expect(out.recordings).toHaveLength(1);
    expect(out.recordings[0]).toMatchObject({
      recording_id: String(SINCE - HOUR),
      posted_before_since: true,
      changed_time: iso(SINCE + HOUR),
    });
  });

  it('leaves out a recording with no transcript', async () => {
    const out = await list(serve([meeting()], { [MEETING]: [recording(SINCE + HOUR, 1, { transcript: false })] }));
    expect(out.recordings).toEqual([]);
  });

  it('says how many a limit left out, and of which conversations', async () => {
    const msgs = [1, 2, 3].map((n) => recording(SINCE + n * HOUR, n));
    const out = await list(serve([meeting()], { [MEETING]: msgs }), { limit: 1 });
    expect(out.recordings.map((r: any) => r.recording_id)).toEqual([String(SINCE + HOUR)]);
    expect(out.truncated).toMatchObject({
      total: 3,
      returned: 1,
      conversations: [{ conversation: MEETING, title: 'Weekly sync', kind: 'meeting', omitted: 2 }],
    });
  });

  it('names a conversation too busy to read back to since', async () => {
    const getMessages = vi.fn(async (_id: string, opts: GetMessagesOptions) => {
      opts.onCapped?.();
      return [recording(SINCE + 3 * HOUR, 1)];
    });
    const out = await list(fakeChatsvc([meeting()], { getMessages }));
    expect(out.recordings).toHaveLength(1);
    expect(out.incomplete).toEqual([
      { conversation: MEETING, title: 'Weekly sync', kind: 'meeting', read_back_to: iso(SINCE + 3 * HOUR) },
    ]);
  });

  it('says how many hidden channels it did not read, and reads them with include_hidden', async () => {
    const convs = [rawConv(CHANNEL, { topic: 'Hidden', at: SINCE - HOUR, spaceId: TEAM, interest: 'NotInterested' })];
    const chatsvc = serve(convs, { [CHANNEL]: [recording(SINCE + HOUR, 1, { conv: CHANNEL })] });
    const out = await list(chatsvc);
    expect(out.recordings).toEqual([]);
    expect(out.hidden_channels_not_read).toBe(1);
    const all = await list(chatsvc, { include_hidden: true });
    expect(all.recordings).toHaveLength(1);
    expect(all.hidden_channels_not_read).toBeUndefined();
  });
});

describe('teams_get_transcript with a listed recording_id', () => {
  const VTT = 'WEBVTT\n\n00:00:01.000 --> 00:00:02.000\n<v Lee, Ana>Morning.</v>\n';
  async function transcript(overrides: Record<string, unknown>, newer: RawMessage = rawMsg(SINCE + 9 * HOUR, { conv: MEETING })) {
    const fetchTranscript = vi.fn().mockResolvedValue(VTT);
    // The newest messages do not hold the message asked for: it is further back.
    const chatsvc = serve([meeting()], { [MEETING]: [newer] }, { fetchTranscript, ...overrides });
    const h = await createTestHarness((server) => registerTranscriptTools(server, { chatsvc }));
    try {
      const r = await h.callTool('teams_get_transcript', { conversation: MEETING, recording_id: String(SINCE) });
      return { r, fetchTranscript };
    } finally {
      await h.close();
    }
  }

  it('reaches a recording older than the messages it scans', async () => {
    const { r, fetchTranscript } = await transcript({ getMessage: vi.fn().mockResolvedValue(recording(SINCE, 7)) });
    expect(r.isError).toBeFalsy();
    expect(fetchTranscript).toHaveBeenCalledWith(obj(7));
  });

  it('takes an older message of a recording whose newer message it scanned', async () => {
    const { r, fetchTranscript } = await transcript(
      { getMessage: vi.fn().mockResolvedValue(recording(SINCE, 7)) },
      recording(SINCE + HOUR, 7),
    );
    expect(r.isError).toBeFalsy();
    expect(fetchTranscript).toHaveBeenCalledWith(obj(7));
  });

  it('still says there is none when the chat does not hold that id (403)', async () => {
    const { r } = await transcript({ getMessage: vi.fn().mockRejectedValue(new McpToolError('No.', { status: 403 })) });
    expect(r.isError).toBe(true);
    expect(JSON.stringify(r.content)).toMatch(/No meeting transcript/);
  });
});
