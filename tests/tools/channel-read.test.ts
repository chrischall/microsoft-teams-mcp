// A channel read carries a flat, time-ordered `messages` list and a
// `message_count` beside its `threads`, so a caller reading `messages` never
// mistakes a busy channel for an empty one. Invented names and ids only.
import { describe, expect, it, vi } from 'vitest';
import { createTestHarness, parseToolResult } from '@chrischall/mcp-utils/test';
import { registerConversationTools } from '../../src/tools/conversation.js';
import { formatBody } from '../../src/tools/format.js';
import type { ChatServiceClient, RawMessage } from '../../src/chatsvc.js';
import type { NormalisedMessage } from '../../src/model.js';
import { fakeChatsvc, messagesFrom, rawConv, rawMsg } from './fake-chatsvc.js';

const T0 = 1_760_000_000_000;
const MIN = 60_000;
const CHANNEL = '19:chan0001@thread.tacv2';
const TEAM = '19:team0001@thread.tacv2';
const GROUP = '19:group0001@thread.v2';
const ALICE = '8:orgid:00000000-0000-0000-0000-00000000a11c';

const CONVS = [
  rawConv(CHANNEL, { topic: 'Platform Ops', at: T0 + 4 * MIN, spaceId: TEAM }),
  rawConv(TEAM, { topic: 'Example Team', at: T0 }),
  rawConv(GROUP, { topic: 'Project Falcon', at: T0 + 4 * MIN }),
];

/** A post mentioning two people (a person and the channel), as Teams stores it. */
function twoMentionPost(at: number): RawMessage {
  return {
    ...rawMsg(at, { conv: CHANNEL, rootId: at, sender: 'Bea Example' }),
    content:
      '<p>Hi <span itemscope itemtype="http://schema.skype.com/Mention" itemid="0">Alice</span> and ' +
      '<span itemscope itemtype="http://schema.skype.com/Mention" itemid="1">Platform Ops</span></p>',
    properties: {
      mentions: JSON.stringify([
        { itemid: '0', mri: ALICE, mentionType: 'person', displayName: 'Alice' },
        { itemid: '1', mri: CHANNEL, mentionType: 'person', displayName: 'Platform Ops' },
      ]),
    },
  };
}

async function read(chatsvc: ChatServiceClient, args: Record<string, unknown>) {
  const harness = await createTestHarness((server) => registerConversationTools(server, { chatsvc }));
  try {
    const result = await harness.callTool('teams_list_messages', args);
    const text = (result.content?.[0] as { text?: string })?.text ?? '';
    return { result, raw: JSON.parse(text) as Record<string, unknown>, data: parseToolResult(result) as Record<string, unknown> };
  } finally {
    await harness.close();
  }
}

type Flat = { id: string; text: string; thread_root_id: string; sender: string };

describe('teams_list_messages — channel reads list every message flat too', () => {
  const oldRoot = T0 - 10 * MIN; // outside the since window
  const newRoot = T0 + 1 * MIN;
  const msgs = [
    rawMsg(oldRoot, { conv: CHANNEL, text: 'old root' }),
    rawMsg(T0 + 0.5 * MIN, { conv: CHANNEL, rootId: oldRoot, text: 'late reply to old root' }),
    twoMentionPost(newRoot),
    rawMsg(T0 + 3 * MIN, { conv: CHANNEL, rootId: newRoot, text: 'reply A' }),
    rawMsg(T0 + 4 * MIN, { conv: CHANNEL, rootId: newRoot, text: 'reply B' }),
  ];

  it('with since and format compact: flat messages in time order, each with thread_root_id, plus threads and message_count', async () => {
    const stored = { ...rawMsg(oldRoot, { conv: CHANNEL, text: 'old root' }) };
    const getMessage = vi.fn(async (_c: string, id: string) => (id === String(oldRoot) ? stored : undefined));
    const chatsvc = fakeChatsvc(CONVS, { getMessages: messagesFrom(msgs), getMessage });
    const { raw, data } = await read(chatsvc, { conversation: CHANNEL, since: new Date(T0).toISOString(), format: 'compact' });

    // The result is still fenced as untrusted content.
    expect(raw).toHaveProperty('untrusted_content', true);
    expect(data.message_count).toBe(4);
    const flat = data.messages as Flat[];
    expect(flat.map((m) => m.text)).toEqual(['late reply to old root', 'Hi Alice and Platform Ops', 'reply A', 'reply B']);
    expect(flat.map((m) => m.thread_root_id)).toEqual([String(oldRoot), String(newRoot), String(newRoot), String(newRoot)]);
    // The outside_window root is context in threads, never counted or listed flat.
    expect(flat.map((m) => m.id)).not.toContain(String(oldRoot));
    const threads = data.threads as { root: { id: string; outside_window?: true }; replies: unknown[] }[];
    expect(threads).toHaveLength(2);
    expect(threads[0].root).toMatchObject({ id: String(oldRoot), outside_window: true });
    expect(threads[1].replies).toHaveLength(2);
    expect(data.message_count).toBe(threads.reduce((n, t) => n + t.replies.length + (t.root.outside_window ? 0 : 1), 0));
  });

  it('keeps the full message (with its mentions) in the flat list in format full', async () => {
    const chatsvc = fakeChatsvc(CONVS, { getMessages: messagesFrom(msgs) });
    const { data } = await read(chatsvc, { conversation: CHANNEL, since: new Date(T0).toISOString() });

    const flat = data.messages as (Flat & { content_html?: string; replyTo?: string })[];
    expect(data.message_count).toBe(4);
    const post = flat.find((m) => m.id === String(newRoot))!;
    expect(post.thread_root_id).toBe(String(newRoot));
    expect(post.content_html).toContain('Platform Ops');
    expect(flat[2]).toMatchObject({ text: 'reply A', replyTo: String(newRoot), thread_root_id: String(newRoot) });
  });

  it('says message_count 0 with an empty messages array for a window with nothing in it', async () => {
    const chatsvc = fakeChatsvc(CONVS, { getMessages: messagesFrom(msgs) });
    for (const format of ['full', 'compact'] as const) {
      const { data } = await read(chatsvc, { conversation: CHANNEL, since: new Date(T0 + 60 * MIN).toISOString(), format });
      expect(data.message_count).toBe(0);
      expect(data.messages).toEqual([]);
      expect(data.threads).toEqual([]);
    }
  });

  it('gives every conversation of a multi-conversation read its own message_count and messages', async () => {
    const getMessages = vi.fn(async (id: string, o: Parameters<ChatServiceClient['getMessages']>[1]) =>
      messagesFrom(id === CHANNEL ? msgs : [rawMsg(T0 + 2 * MIN, { text: 'chat line' })])(id, o),
    );
    const chatsvc = fakeChatsvc(CONVS, { getMessages });
    const { data } = await read(chatsvc, { conversation: [CHANNEL, GROUP], since: new Date(T0).toISOString(), format: 'compact' });

    const convs = data.conversations as Record<string, unknown>[];
    const channel = convs.find((c) => (c.conversation as { id: string }).id === CHANNEL)!;
    const chat = convs.find((c) => (c.conversation as { id: string }).id === GROUP)!;
    expect(channel.message_count).toBe(4);
    expect((channel.messages as unknown[]).length).toBe(4);
    expect(channel.threads).toBeDefined();
    expect(chat.message_count).toBe(1);
    expect((chat.messages as Flat[]).map((m) => m.text)).toEqual(['chat line']);
  });
});

describe('formatBody — message_count and flat messages', () => {
  const msg = (id: number, over: Partial<NormalisedMessage> = {}): NormalisedMessage => ({
    id: String(id),
    time: new Date(id).toISOString(),
    sender: 'Example Person',
    fromMe: false,
    text: `message ${id}`,
    edited: false,
    attachments: { files: [], images: [] },
    ...over,
  });

  it('counts a chat in full and compact too', () => {
    const chat = [msg(T0), msg(T0 + MIN)];
    expect(formatBody('group', chat, 'full')).toMatchObject({ message_count: 2, messages: chat });
    expect(formatBody('group', chat, 'compact')).toMatchObject({ message_count: 2 });
    expect(formatBody('group', [], 'full')).toEqual({ message_count: 0, messages: [] });
  });

  it('lists a channel flat (thread_root_id) beside its threads, not counting a missing root', () => {
    const posts = [msg(T0, { replyTo: String(T0 - MIN) }), msg(T0 + MIN), msg(T0 + 2 * MIN, { replyTo: String(T0 + MIN) })];
    const body = formatBody('channel', posts, 'compact') as { message_count: number; messages: Flat[]; threads: unknown[] };
    expect(body.message_count).toBe(3);
    expect(body.messages.map((m) => [m.id, m.thread_root_id])).toEqual([
      [String(T0), String(T0 - MIN)],
      [String(T0 + MIN), String(T0 + MIN)],
      [String(T0 + 2 * MIN), String(T0 + MIN)],
    ]);
    expect(body.threads).toHaveLength(2);
    expect(formatBody('channel', [], 'full')).toEqual({ message_count: 0, messages: [], threads: [] });
  });
});
