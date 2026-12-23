// Read-side polish: message links in and out, kind/pick disambiguation,
// deleted-message flags, team/channel names on every conversation and error,
// and named chat members. Invented people and ids only.
import { describe, expect, it, vi } from 'vitest';
import { createTestHarness, parseToolResult } from '@chrischall/mcp-utils/test';
import { registerConversationTools } from '../../src/tools/conversation.js';
import { registerChatMembersTools } from '../../src/tools/chat-members.js';
import { parseMessageLink, messageWebUrl } from '../../src/tools/message-link.js';
import { fakeChatsvc, ME, messagesFrom, rawConv, rawMsg } from './fake-chatsvc.js';

const T0 = 1_760_000_000_000;
const MIN = 60_000;
const GROUP = '19:group0001@thread.v2';
const DM = '19:aaaa_bbbb@unq.gbl.spaces';
const DM2 = '19:cccc_dddd@unq.gbl.spaces';
const CHAN_A = '19:chanA@thread.tacv2';
const CHAN_B = '19:chanB@thread.tacv2';
const TEAM_A = '19:teamA@thread.tacv2';
const TEAM_B = '19:teamB@thread.tacv2';

async function read(chatsvc: ReturnType<typeof fakeChatsvc>, args: Record<string, unknown>) {
  const h = await createTestHarness((s) => registerConversationTools(s, { chatsvc }));
  try {
    const result = await h.callTool('teams_list_messages', args);
    return { result, data: result.isError ? undefined : (parseToolResult(result) as Record<string, any>) };
  } finally {
    await h.close();
  }
}

describe('message links', () => {
  it('builds and parses a link, with context variants', () => {
    const url = messageWebUrl(GROUP, '1760000000000');
    // Without the chat context Teams ignores the link and shows whichever chat was last open (seen live 2026-12-23).
    expect(url).toBe('https://teams.microsoft.com/l/message/19%3Agroup0001%40thread.v2/1760000000000?context=%7B%22contextType%22%3A%22chat%22%7D');
    expect(parseMessageLink(url)).toEqual({ conversation: GROUP, messageId: '1760000000000' });
    expect(
      parseMessageLink(`https://teams.microsoft.com/l/message/${GROUP}/1760000000000?tenantId=x&context=%7B%22contextType%22%3A%22chat%22%7D`),
    ).toEqual({ conversation: GROUP, messageId: '1760000000000' });
    expect(parseMessageLink('Project Falcon')).toBeUndefined();
    // The new Teams host has no .com; a made-up teams.cloud.microsoft.com is not a Teams host.
    expect(parseMessageLink(`https://teams.cloud.microsoft/l/message/${GROUP}/1760000000000`)).toEqual({ conversation: GROUP, messageId: '1760000000000' });
    expect(parseMessageLink(`https://teams.cloud.microsoft.com/l/message/${GROUP}/1760000000000`)).toBeUndefined();
  });

  it('gives every kind of chat the chat context, and a channel message its thread root instead', () => {
    const chat = '?context=%7B%22contextType%22%3A%22chat%22%7D';
    for (const id of ['19:meeting_abc@thread.v2', '19:a_b@unq.gbl.spaces', '48:notes']) {
      expect(messageWebUrl(id, '2')).toBe(`https://teams.microsoft.com/l/message/${encodeURIComponent(id)}/2${chat}`);
    }
    const base = `https://teams.microsoft.com/l/message/${encodeURIComponent(CHAN_A)}/2`;
    // A root post names itself, as Teams' own "Copy link" does; a reply names its root.
    expect(messageWebUrl(CHAN_A, '2')).toBe(`${base}?parentMessageId=2`);
    expect(messageWebUrl(CHAN_A, '2', '1')).toBe(`${base}?parentMessageId=1`);
    expect(parseMessageLink(messageWebUrl(CHAN_A, '2', '1'))).toEqual({ conversation: CHAN_A, messageId: '2' });
  });

  it('every message carries webUrl; a channel reply carries replyToId', async () => {
    const root = T0;
    const chatsvc = fakeChatsvc([rawConv(CHAN_A, { topic: 'General', spaceId: TEAM_A }), rawConv(TEAM_A, { topic: 'Alpha Team' })], {
      getMessages: messagesFrom([rawMsg(root, { conv: CHAN_A, rootId: root }), rawMsg(root + MIN, { conv: CHAN_A, rootId: root })]),
    });
    const { data } = await read(chatsvc, { conversation: CHAN_A });
    const msgs = data!.messages as { id: string; webUrl: string; replyToId?: string }[];
    expect(msgs.map((m) => m.webUrl)).toEqual(msgs.map((m) => messageWebUrl(CHAN_A, m.id, String(root))));
    expect(msgs[1].replyToId).toBe(String(root));
    expect(msgs[0].replyToId).toBeUndefined();
  });

  it('accepts a message link as the conversation and reports the linked message', async () => {
    const chatsvc = fakeChatsvc([rawConv(GROUP, { topic: 'Project Falcon' })], {
      getMessages: messagesFrom([rawMsg(T0, { text: 'hi' })]),
    });
    const { data } = await read(chatsvc, { conversation: messageWebUrl(GROUP, String(T0)) });
    expect(data?.conversation).toMatchObject({ id: GROUP });
    expect(data?.linked_message_id).toBe(String(T0));
  });
});

describe('kind and pick', () => {
  const convs = [
    rawConv(DM, { at: T0 + 2 * MIN, sender: 'Durkin, Dennis' }),
    rawConv(DM2, { at: T0 + 5 * MIN, sender: 'Durkin, Dana' }),
    rawConv(GROUP, { topic: 'Durkin project', at: T0 + 9 * MIN }),
  ];
  const make = () => fakeChatsvc(convs, { getMessages: messagesFrom([rawMsg(T0, {})]) });

  it('is ambiguous without them', async () => {
    const { data } = await read(make(), { conversation: 'Durkin' });
    expect(data?.ambiguous).toBe(true);
  });
  it('kind narrows to the 1:1 chats; pick mostRecent resolves to one', async () => {
    const { data } = await read(make(), { conversation: 'Durkin', kind: 'oneOnOne', pick: 'mostRecent' });
    expect(data?.ambiguous).toBeUndefined();
    expect(data?.conversation).toMatchObject({ id: DM2, kind: 'oneOnOne' });
  });
  it('kind alone still lists candidates of that kind only', async () => {
    const { data } = await read(make(), { conversation: 'Durkin', kind: 'oneOnOne' });
    expect(data?.ambiguous).toBe(true);
    expect(data?.candidates.map((c: { id: string }) => c.id).sort()).toEqual([DM, DM2].sort());
  });
});

describe('deleted messages', () => {
  const msgs = [
    rawMsg(T0, { text: 'kept' }),
    rawMsg(T0 + MIN, { text: '', deleted: true }),
    rawMsg(T0 + 2 * MIN, { text: 'old words', deleted: true }),
  ];
  const make = () => fakeChatsvc([rawConv(GROUP, { topic: 'G' })], { getMessages: messagesFrom(msgs) });

  it('hides text-less deleted entries by default and counts them', async () => {
    const { data } = await read(make(), { conversation: GROUP });
    expect((data!.messages as { id: string }[]).map((m) => m.id)).toEqual([String(T0), String(T0 + 2 * MIN)]);
    expect(data?.deleted_hidden).toBe(1);
  });
  it('include_deleted shows them flagged with deletedAt', async () => {
    const { data } = await read(make(), { conversation: GROUP, include_deleted: true });
    const m = (data!.messages as any[]).find((x) => x.id === String(T0 + MIN));
    expect(m).toMatchObject({ deleted: true, text: '' });
    expect(m.deletedAt).toBe(new Date(T0 + MIN + 1).toISOString());
    expect(data).not.toHaveProperty('deleted_hidden');
  });
});

describe('team and channel names', () => {
  const convs = [
    rawConv(CHAN_A, { topic: 'General', spaceId: TEAM_A }),
    rawConv(CHAN_B, { topic: 'General', spaceId: TEAM_B }),
    rawConv(TEAM_A, { topic: 'Alpha Team' }),
    rawConv(TEAM_B, { topic: 'Beta Team' }),
  ];
  it('names team, team id and channel on every conversation, in compact too', async () => {
    const chatsvc = fakeChatsvc(convs, { getMessages: messagesFrom([rawMsg(T0, { conv: CHAN_A, rootId: T0 })]) });
    const { data } = await read(chatsvc, { conversation: CHAN_A, format: 'compact' });
    expect(data?.conversation).toMatchObject({ teamName: 'Alpha Team', teamId: TEAM_A, channelName: 'General' });
  });
  it('puts them on error entries so two Generals can be told apart', async () => {
    const chatsvc = fakeChatsvc(convs, {
      getMessages: vi.fn(async (id: string) => {
        if (id === CHAN_B) throw Object.assign(new Error('403 forbidden'), { status: 403 });
        return [rawMsg(T0, { conv: id, rootId: T0 })];
      }),
    });
    const { data } = await read(chatsvc, { conversation: [CHAN_A, CHAN_B] });
    expect(data?.errors[0]).toMatchObject({ id: CHAN_B, teamName: 'Beta Team', teamId: TEAM_B, channelName: 'General', matched_by: 'id' });
  });
});

describe('teams_get_chat_members names everyone', () => {
  const oid = (n: number) => `00000000-0000-4000-8000-${String(n).padStart(12, '0')}`;
  const P1 = `8:orgid:${oid(1)}`;
  const P2 = `8:orgid:${oid(2)}`;
  const BOT = '28:abcd-bot';
  const chatsvc = () =>
    fakeChatsvc([rawConv(GROUP, { topic: 'Team chat' })], {
      getThread: vi.fn(async (id: string) => ({ id, members: [{ id: ME }, { id: P1 }, { id: P2 }, { id: BOT }] })),
      getMessages: messagesFrom([]),
    });
  const clients = new WeakMap<object, { suggestPeople: unknown }>();
  const run = async (suggestPeople: (t: string) => Promise<any[]>, cs = chatsvc(), args: Record<string, unknown> = {}) => {
    const h = await createTestHarness((s) => registerChatMembersTools(s, { chatsvc: cs, substrate: (clients.get(suggestPeople) ?? clients.set(suggestPeople, { suggestPeople }).get(suggestPeople)) as never }));
    try {
      return parseToolResult(await h.callTool('teams_get_chat_members', { conversation: GROUP, ...args })) as Record<string, any>;
    } finally {
      await h.close();
    }
  };

  it('resolves unnamed MRIs through the directory by default and marks bots', async () => {
    const ask = vi.fn(async (t: string) => (t === oid(1) ? [{ mri: P1, name: 'Pat One' }] : t === oid(2) ? [{ mri: P2, name: 'Quinn Two' }] : []));
    const data = await run(ask);
    const byMri = new Map((data.members as any[]).map((m) => [m.mri, m]));
    expect(byMri.get(P1)).toMatchObject({ name: 'Pat One' });
    expect(byMri.get(P2)).toMatchObject({ name: 'Quinn Two' });
    expect(byMri.get(BOT)).toMatchObject({ bot: true });
    expect(ask).not.toHaveBeenCalledWith(BOT, expect.anything());
    expect(data.participants_unnamed).toBeUndefined();
  });

  it('degrades gracefully when the directory cannot be reached', async () => {
    const data = await run(async () => {
      throw new Error('no substrate token');
    });
    expect(data.directory_error).toMatch(/token|director/i);
    expect(data.participants_unnamed).toBe(2);
    expect((data.members as any[]).find((m) => m.mri === BOT)).toMatchObject({ bot: true });
  });

  it('never forces a token capture on the default naming path, and caches misses', async () => {
    const ask = vi.fn(async (_t: string, _o?: { force?: boolean }) => [] as any[]);
    const cs = chatsvc();
    await run(ask, cs);
    expect(ask).toHaveBeenCalled();
    expect(ask.mock.calls.every(([, o]) => o?.force !== true)).toBe(true);
    const first = ask.mock.calls.length;
    await run(ask, cs);
    expect(ask.mock.calls.length).toBe(first);
  });

  it('caches directory answers across calls', async () => {
    const ask = vi.fn(async (t: string) => [{ mri: `8:orgid:${t}`, name: 'Cached Person' }]);
    const cs = chatsvc();
    await run(ask, cs);
    const first = ask.mock.calls.length;
    await run(ask, cs);
    expect(ask.mock.calls.length).toBe(first);
  });
});
