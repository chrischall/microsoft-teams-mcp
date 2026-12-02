// Mention checks in the send/edit previews: plain-text "@names" that no mention
// entry covers, channel mentions, and whether each mentioned person is in the
// conversation. Invented names and ids only; no network.
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createTestHarness, parseToolResult } from '@chrischall/mcp-utils/test';
import { registerSendTools } from '../../src/tools/send.js';
import { registerEditTools } from '../../src/tools/edit.js';
import { unmatchedMentions } from '../../src/tools/mention-check.js';
import { mentionRanges } from '../../src/compose.js';
import { UNTRUSTED_CONTENT_NOTE } from '../../src/tools/untrusted.js';
import type { ChatServiceClient, RawMessage } from '../../src/chatsvc.js';
import { ME, OTHER, fakeChatsvc, messagesFrom, rawConv, rawMsg } from './fake-chatsvc.js';

const T0 = 1_760_000_000_000;
const MIN = 60_000;
const CHANNEL = '19:chan0001@thread.tacv2';
const OTHER_CHANNEL = '19:chan0002@thread.tacv2';
const TEAM = '19:team0001@thread.tacv2';
const GROUP = '19:group0001@thread.v2';
const ALICE = '8:orgid:00000000-0000-0000-0000-00000000a11c';
const OUTSIDER_GUID = '00000000-0000-0000-0000-0000000000f6';
const OUTSIDER = `8:orgid:${OUTSIDER_GUID}`;
const FROM = (mri: string) => `https://teams.cloud.microsoft/api/chatsvc/amer/v1/users/ME/contacts/${mri}`;

const CONVS = [
  rawConv(CHANNEL, { topic: 'Platform Ops', at: T0 + 4 * MIN, spaceId: TEAM }),
  rawConv(OTHER_CHANNEL, { topic: 'Release Train', at: T0, spaceId: TEAM }),
  rawConv(TEAM, { topic: 'Example Team', at: T0 }),
  rawConv(GROUP, { topic: 'Project Falcon', at: T0 + 4 * MIN }),
];

function history(conv: string): RawMessage[] {
  return [
    { ...rawMsg(T0 + MIN, { text: 'morning', conv }), from: FROM(ALICE), imdisplayname: 'Alice Example' },
    rawMsg(T0 + 2 * MIN, { text: 'question', sender: 'Bea Example', conv }),
    rawMsg(T0 + 3 * MIN, { text: 'mine', fromMe: true, conv }),
  ];
}

function fakeWith(overrides: Record<string, unknown> = {}) {
  const stored: Record<string, RawMessage[]> = { [CHANNEL]: history(CHANNEL), [GROUP]: history(GROUP) };
  const sendMessage = vi.fn(async (conv: string, body: { content: string; clientmessageid: string; properties: { mentions: string } }) => {
    const id = conv.split(';')[0];
    stored[id]!.push({ ...rawMsg(T0 + 10 * MIN, { text: body.content, fromMe: true, conv: id }), clientmessageid: body.clientmessageid });
    return { id: String(T0 + 10 * MIN) };
  });
  const getMessages = vi.fn(async (id: string, o: Parameters<ChatServiceClient['getMessages']>[1]) =>
    messagesFrom(stored[id] ?? [])(id, o),
  );
  const chatsvc = fakeChatsvc(CONVS, {
    meDisplayName: vi.fn().mockResolvedValue('Me Myself'),
    sendMessage,
    getMessages,
    getThread: vi.fn(async (id: string) => ({ id, members: [{ id: ME }, { id: ALICE }, { id: OTHER }] })),
    ...overrides,
  });
  return { chatsvc, sendMessage, getMessages };
}

type Preview = Record<string, unknown> & { mentions?: Record<string, unknown> };
type PhaseOne = { confirmToken?: string; preview?: Preview };

async function sendBoth(chatsvc: ChatServiceClient, args: Record<string, unknown>) {
  const h = await createTestHarness((server) => registerSendTools(server, { chatsvc }));
  try {
    const first = await h.callTool('teams_send_message', args);
    if (first.isError) throw new Error((first.content?.[0] as { text?: string })?.text);
    const one = parseToolResult<PhaseOne>(first);
    const second = await h.callTool('teams_send_message', { ...args, confirmToken: one.confirmToken });
    return { preview: one.preview!, token: one.confirmToken, second };
  } finally {
    await h.close();
  }
}

/** A fenced preview field's content. */
function fenced(field: unknown): unknown {
  const f = field as Record<string, unknown> | undefined;
  expect(f?.untrusted_content).toBe(true);
  expect(f?.note).toBe(UNTRUSTED_CONTENT_NOTE);
  const { untrusted_content: _u, note: _n, ...rest } = f ?? {};
  return 'data' in rest ? rest.data : rest;
}

const ENV_KEYS = ['MCP_CONFIRM_MODE', 'MCP_CONFIRM_TTL_SECONDS', 'MCP_CONFIRM_SECRET'] as const;
let savedEnv: Record<string, string | undefined>;
beforeEach(() => {
  savedEnv = Object.fromEntries(ENV_KEYS.map((k) => [k, process.env[k]]));
  for (const k of ENV_KEYS) delete process.env[k];
});
afterEach(() => {
  for (const k of ENV_KEYS) {
    if (savedEnv[k] === undefined) delete process.env[k];
    else process.env[k] = savedEnv[k];
  }
});

describe('unmatchedMentions — the heuristic', () => {
  const none: [number, number][] = [];

  it('ignores emails, URLs, inline code and fenced code', () => {
    const text = 'mail a@b.example, see https://x.example/@foo or www.example.com/@bar, `@code` and\n```\n@block\n```';
    expect(unmatchedMentions(text, none, [])).toEqual([]);
  });

  it('skips @names a mention entry covers and reports the rest, once each', () => {
    const text = 'Hi @Alice and @Bob, and @bob again';
    expect(unmatchedMentions(text, mentionRanges(text, [{ text: 'Alice', mri: ALICE }]), [])).toEqual(['@Bob']);
  });

  it('takes the longest known name after the @, else one word', () => {
    expect(unmatchedMentions('Hi @Platform Ops team', none, ['Platform', 'Platform Ops'])).toEqual(['@Platform Ops']);
    expect(unmatchedMentions('Hi @platform ops team', none, ['Platform Ops'])).toEqual(['@platform ops']);
    expect(unmatchedMentions('Hi @Platform Ops team', none, [])).toEqual(['@Platform']);
    // A known name must end at a word boundary: "Al" is not taken from "@Alice".
    expect(unmatchedMentions('ask @Alice', none, ['Al'])).toEqual(['@Alice']);
  });

  it('stops a single word at an apostrophe and skips an @ before a digit', () => {
    expect(unmatchedMentions("@Alice's idea at @3pm", none, [])).toEqual(['@Alice']);
    expect(unmatchedMentions('ping @jo.doe and @ann-marie.', none, [])).toEqual(['@jo.doe', '@ann-marie']);
  });
});

describe('teams_send_message — mention checks in the preview', () => {
  it('lists an @name with no mention entry as unmatched_mentions, above the text, and still sends once confirmed', async () => {
    const { chatsvc, sendMessage } = fakeWith();
    const text = 'Hi @Platform Ops team and @Alice';
    const { preview, second } = await sendBoth(chatsvc, {
      conversation: CHANNEL,
      text,
      mentions: [{ name_in_text: 'Alice', person: 'Alice Example' }],
    });

    expect(preview.unmatched_mentions).toEqual(['@Platform Ops']);
    expect(String(preview.mention_warning)).toMatch(/plain text/);
    const keys = Object.keys(preview);
    expect(keys.indexOf('unmatched_mentions')).toBeLessThan(keys.indexOf('text'));
    expect(preview.mentions_summary).toBe('Mentions: "Alice Example"');
    expect(String(preview.action)).toMatch(/1 @name that is not a mention/);
    // Not a block: confirming sends it, the unmatched name as plain text.
    expect(second.isError).toBeFalsy();
    expect(sendMessage).toHaveBeenCalledTimes(1);
    const body = sendMessage.mock.calls[0]![1];
    expect(JSON.parse(body.properties.mentions)).toEqual([expect.objectContaining({ mri: ALICE })]);
  });

  it('mentions a person and the channel (by its id) with no warning', async () => {
    const { chatsvc, sendMessage } = fakeWith();
    const { preview } = await sendBoth(chatsvc, {
      conversation: CHANNEL,
      text: 'Hi @Platform Ops team and @Alice',
      mentions: [
        { name_in_text: 'Platform Ops', person: CHANNEL },
        { name_in_text: 'Alice', person: ALICE },
      ],
    });

    expect(preview).not.toHaveProperty('unmatched_mentions');
    expect(preview).not.toHaveProperty('mention_warning');
    expect(preview).not.toHaveProperty('mention_notes');
    expect(preview.mentions_summary).toBe('Mentions: "Platform Ops" (channel), "Alice Example"');
    expect(fenced(preview.mentions)).toEqual([
      { name_in_text: 'Platform Ops', person: CHANNEL, mri: CHANNEL, mention_type: 'channel', name: 'Platform Ops' },
      { name_in_text: 'Alice', person: ALICE, mri: ALICE, mention_type: 'person', name: 'Alice Example', in_conversation: true },
    ]);
    const body = sendMessage.mock.calls[0]![1];
    expect(JSON.parse(body.properties.mentions).map((m: { mri: string }) => m.mri)).toEqual([CHANNEL, ALICE]);
  });

  it('takes the channel by its display name, and the team by its name', async () => {
    const { chatsvc, sendMessage } = fakeWith();
    const { preview } = await sendBoth(chatsvc, {
      conversation: CHANNEL,
      text: '@Platform Ops and @Example Team: heads up',
      mentions: [
        { name_in_text: 'Platform Ops', person: 'platform ops' },
        { name_in_text: 'Example Team', person: 'Example Team' },
      ],
    });

    expect(preview.mentions_summary).toBe('Mentions: "Platform Ops" (channel), "Example Team" (team)');
    expect(preview).not.toHaveProperty('unmatched_mentions');
    const body = sendMessage.mock.calls[0]![1];
    expect(JSON.parse(body.properties.mentions).map((m: { mri: string }) => m.mri)).toEqual([CHANNEL, TEAM]);
  });

  it('says so when the channel mentioned is not the one being posted to', async () => {
    const { chatsvc } = fakeWith();
    const { preview } = await sendBoth(chatsvc, {
      conversation: CHANNEL,
      text: 'see @Release Train',
      mentions: [{ name_in_text: 'Release Train', person: OTHER_CHANNEL }],
    });

    expect(fenced(preview.mentions)).toEqual([
      expect.objectContaining({ mri: OTHER_CHANNEL, mention_type: 'channel', name: 'Release Train' }),
    ]);
    expect((preview.mention_notes as string[]).join(' ')).toMatch(/different channel/);
  });

  it('flags a person (given as a bare Entra GUID) who is not a member of the chat', async () => {
    const { chatsvc, sendMessage } = fakeWith();
    const { preview, second } = await sendBoth(chatsvc, {
      conversation: GROUP,
      text: 'welcome @Zed',
      mentions: [{ name_in_text: 'Zed', person: OUTSIDER_GUID }],
    });

    expect(fenced(preview.mentions)).toEqual([
      { name_in_text: 'Zed', person: OUTSIDER_GUID, mri: OUTSIDER, mention_type: 'person', in_conversation: false },
    ]);
    expect((preview.mention_notes as string[]).join(' ')).toMatch(/not a member of this group chat/);
    expect(preview.mentions_summary).toBe('Mentions: "Zed" (not in this conversation)');
    // Still a warning, not a block.
    expect(second.isError).toBeFalsy();
    expect(sendMessage).toHaveBeenCalledTimes(1);
  });

  it('says in_conversation "unknown" when the members cannot be read, with no per-mention lookups', async () => {
    const getThread = vi.fn().mockRejectedValue(new Error('HTTP 500'));
    const { chatsvc } = fakeWith({ getThread });
    const { preview } = await sendBoth(chatsvc, {
      conversation: GROUP,
      text: '@Zed and @Alice',
      mentions: [
        { name_in_text: 'Zed', person: OUTSIDER },
        { name_in_text: 'Alice', person: ALICE },
      ],
    });

    expect((fenced(preview.mentions) as { in_conversation: unknown }[]).map((m) => m.in_conversation)).toEqual(['unknown', 'unknown']);
    expect(preview).not.toHaveProperty('mention_notes');
    // One members read per call (preview + confirm), however many mentions.
    expect(getThread).toHaveBeenCalledTimes(2);
  });

  it('does not read anything extra for a message with no @ at all', async () => {
    const { chatsvc, getMessages } = fakeWith();
    await sendBoth(chatsvc, { conversation: GROUP, text: 'plain hello' });
    // Only the read-back after the send.
    expect(getMessages).toHaveBeenCalledTimes(1);
    expect(chatsvc.getThread).not.toHaveBeenCalled();
  });
});

describe('teams_edit_message — mention checks in the preview', () => {
  it('lists unmatched @names too, and edits once confirmed', async () => {
    const mine = rawMsg(T0 + 5 * MIN, { text: '<p>draft</p>', fromMe: true, conv: GROUP });
    const editMessage = vi.fn(async (_c: string, _id: string, body: { content: string }) => {
      mine.content = body.content;
    });
    const { chatsvc } = fakeWith({
      editMessage,
      getMessage: vi.fn(async () => structuredClone(mine)),
    });
    const h = await createTestHarness((server) => registerEditTools(server, { chatsvc }));
    try {
      const args = { conversation: GROUP, message_id: mine.id, text: 'ping @Alice and @Ops team', mentions: [{ name_in_text: 'Alice', person: ALICE }] };
      const first = parseToolResult<PhaseOne>(await h.callTool('teams_edit_message', args));
      expect(first.preview?.unmatched_mentions).toEqual(['@Ops']);
      expect(first.preview?.mentions_summary).toBe('Mentions: "Alice Example"');
      expect(editMessage).not.toHaveBeenCalled();
      const second = await h.callTool('teams_edit_message', { ...args, confirmToken: first.confirmToken });
      expect(second.isError).toBeFalsy();
      expect(editMessage).toHaveBeenCalledTimes(1);
    } finally {
      await h.close();
    }
  });
});
