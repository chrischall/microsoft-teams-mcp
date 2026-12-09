// Chat members as `participants`: read from the chat's own member list (the
// thread read teams_add_chat_members / teams_remove_chat_members use), not
// from its title, so a chat with a custom topic has them too. Invented people
// and ids only.
import { describe, expect, it, vi } from 'vitest';
import { createTestHarness, parseToolResult } from '@chrischall/mcp-utils/test';
import type { ChatServiceClient, GetMessagesOptions, RawMessage, RawThread } from '../../src/chatsvc.js';
import type { DirectoryPerson } from '../../src/substrate.js';
import { registerConversationTools } from '../../src/tools/conversation.js';
import { registerChatTools } from '../../src/tools/chat.js';
import { registerChatMembersTools } from '../../src/tools/chat-members.js';
import { LISTING_MEMBER_READS, participantFields, readMemberList } from '../../src/tools/members.js';
import { fakeChatsvc, ME, messagesFrom, rawConv } from './fake-chatsvc.js';

const T0 = 1_760_000_000_000;
const MIN = 60_000;
const oid = (n: number) => `00000000-0000-4000-8000-${String(n).padStart(12, '0')}`;
const mri = (n: number) => `8:orgid:${oid(n)}`;
const FROM = (m: string) => `https://teams.cloud.microsoft/api/chatsvc/amer/v1/users/ME/contacts/${m}`;

const AVERY = mri(1);
const BLAKE = mri(2);
const CASEY = mri(3);
const DREW = mri(4);

const UNTITLED = '19:untitled0001@thread.v2';
const TITLED = '19:titled0001@thread.v2';
const MEETING = '19:meeting_abc0001@thread.v2';
const CHANNEL = '19:chan0001@thread.tacv2';
const TEAM = '19:team0001@thread.tacv2';
/** A 1:1 with Drew: its id names both people. */
const DM = `19:${oid(4)}_${ME.slice('8:orgid:'.length)}@unq.gbl.spaces`;

/** A message from `who` (an MRI) named `name`, arriving at `at`. */
function msg(at: number, who: string, name: string, conv = TITLED): RawMessage {
  return {
    id: String(at),
    originalarrivaltime: new Date(at).toISOString(),
    content: `message ${at}`,
    messagetype: 'Text',
    from: FROM(who),
    imdisplayname: name,
    conversationLink: `https://teams.cloud.microsoft/api/chatsvc/amer/v1/users/ME/conversations/${conv}`,
  };
}

const CONVS = [
  rawConv(UNTITLED, { at: T0 + 5 * MIN }),
  rawConv(TITLED, { topic: 'Data Migration Utility', at: T0 + 4 * MIN }),
  rawConv(MEETING, { topic: 'Weekly sync', at: T0 + 3 * MIN }),
  rawConv(CHANNEL, { topic: 'Design', at: T0 + 2 * MIN, spaceId: TEAM }),
  rawConv(TEAM, { topic: 'Platform Team', at: T0 }),
  // Drew sent the 1:1's last message, so the listing knows his name without a read.
  { ...rawConv(DM, { at: T0 + MIN }), lastMessage: { ...msg(T0 + MIN, DREW, 'Drew Example', DM) } },
];

/** Who wrote lately in each chat: Avery and Blake (and the user) in the titled chat — Casey never wrote. */
const MESSAGES: Record<string, RawMessage[]> = {
  [UNTITLED]: [msg(T0 + 4 * MIN, AVERY, 'Avery Example', UNTITLED), msg(T0 + 5 * MIN, BLAKE, 'Blake Sample', UNTITLED)],
  [TITLED]: [
    msg(T0 + 1 * MIN, AVERY, 'Avery Example'),
    msg(T0 + 2 * MIN, ME, 'Me Myself'),
    msg(T0 + 4 * MIN, BLAKE, 'Blake Sample'),
  ],
  [MEETING]: [msg(T0 + 3 * MIN, AVERY, 'Avery Example', MEETING)],
  [CHANNEL]: [msg(T0 + 2 * MIN, AVERY, 'Avery Example', CHANNEL)],
};

/** The member lists the thread read returns. Drew is in the titled chat too: he wrote only in the 1:1. */
const THREADS: Record<string, RawThread> = {
  [UNTITLED]: { id: UNTITLED, members: [{ id: ME, role: 'Admin' }, { id: AVERY, role: 'Admin' }, { id: BLAKE, role: 'Admin' }] },
  [TITLED]: {
    id: TITLED,
    members: [
      { id: ME, role: 'Admin' },
      { id: AVERY, role: 'Admin' },
      { id: BLAKE, role: 'Admin' },
      { id: CASEY, role: 'Admin' },
      { id: DREW, role: 'Admin' },
    ],
  },
  [MEETING]: { id: MEETING, members: [{ id: ME, role: 'Admin' }, { id: AVERY, role: 'User' }, { id: CASEY, role: 'User' }] },
};

function perConversation(byId: Record<string, RawMessage[]> = MESSAGES) {
  return vi.fn(async (id: string, opts: GetMessagesOptions) => messagesFrom(byId[id] ?? [])(id, opts));
}

function threadsFrom(byId: Record<string, RawThread | Error> = THREADS) {
  return vi.fn(async (id: string) => {
    const t = byId[id];
    if (t instanceof Error) throw t;
    if (t === undefined) throw Object.assign(new Error('HTTP 404'), { status: 404 });
    return t;
  });
}

function chatsvcWith(overrides: Record<string, unknown> = {}): ChatServiceClient {
  return fakeChatsvc(CONVS, { getMessages: perConversation(), getThread: threadsFrom(), ...overrides });
}

async function callTool(
  register: (server: Parameters<typeof registerChatTools>[0]) => void,
  name: string,
  args: Record<string, unknown>,
) {
  const harness = await createTestHarness(register);
  try {
    const result = await harness.callTool(name, args);
    return { result, data: result.isError ? undefined : (parseToolResult(result) as Record<string, unknown>) };
  } finally {
    await harness.close();
  }
}

const readMessages = (chatsvc: ChatServiceClient, args: Record<string, unknown>) =>
  callTool((s) => registerConversationTools(s, { chatsvc }), 'teams_list_messages', args);
const listChats = (chatsvc: ChatServiceClient, args: Record<string, unknown> = {}) =>
  callTool((s) => registerChatTools(s, { chatsvc }), 'teams_list_conversations', args);

type Conversation = {
  id: string;
  title: string;
  participants?: string[];
  participants_available?: boolean;
  participants_source?: string;
  participants_reason?: string;
  participants_unnamed?: number;
  member_count?: number;
};

describe('readMemberList', () => {
  it('reads a group chat\'s members from its thread', async () => {
    const chatsvc = chatsvcWith();
    const list = await readMemberList(chatsvc, ME, { id: TITLED, kind: 'group' });
    expect(list).toEqual({
      available: true,
      members: [
        { mri: ME, role: 'Admin', you: true },
        { mri: AVERY, role: 'Admin' },
        { mri: BLAKE, role: 'Admin' },
        { mri: CASEY, role: 'Admin' },
        { mri: DREW, role: 'Admin' },
      ],
    });
  });

  it('takes a 1:1\'s two people from its id, without a read', async () => {
    const chatsvc = chatsvcWith();
    const list = await readMemberList(chatsvc, ME, { id: DM, kind: 'oneOnOne' });
    expect(list).toEqual({ available: true, members: [{ mri: ME, you: true }, { mri: DREW }] });
    expect(chatsvc.getThread).not.toHaveBeenCalled();
  });

  it('says a channel\'s members cannot be listed, without a read', async () => {
    const chatsvc = chatsvcWith();
    const list = await readMemberList(chatsvc, ME, { id: CHANNEL, kind: 'channel' });
    expect(list.available).toBe(false);
    expect(list.available === false && list.reason).toMatch(/channel/i);
    expect(chatsvc.getThread).not.toHaveBeenCalled();
  });

  it('says why when the member list cannot be read', async () => {
    const chatsvc = chatsvcWith({ getThread: threadsFrom({ [TITLED]: Object.assign(new Error('HTTP 403'), { status: 403 }) }) });
    const list = await readMemberList(chatsvc, ME, { id: TITLED, kind: 'group' });
    expect(list.available).toBe(false);
    expect(list.available === false && list.reason).toMatch(/member list/i);
  });

  it('says so when Teams returns no members', async () => {
    const chatsvc = chatsvcWith({ getThread: threadsFrom({ [TITLED]: { id: TITLED, members: [] } }) });
    const list = await readMemberList(chatsvc, ME, { id: TITLED, kind: 'group' });
    expect(list).toMatchObject({ available: false, reason: expect.stringMatching(/no members/i) });
  });
});

describe('participantFields', () => {
  it('names everyone but the user, sorted, and counts who has no known name', () => {
    const fields = participantFields({
      available: true,
      members: [
        { mri: ME, you: true, name: 'Me Myself' },
        { mri: BLAKE, name: 'Blake Sample' },
        { mri: AVERY, name: 'Avery Example' },
        { mri: CASEY },
      ],
    });
    expect(fields).toEqual({
      participants: ['Avery Example', 'Blake Sample'],
      participants_available: true,
      participants_source: 'members',
      member_count: 4,
      participants_unnamed: 1,
    });
  });

  it('flags missing data with a reason, keeping recent senders as a labelled fallback', () => {
    expect(participantFields({ available: false, reason: 'why' })).toEqual({ participants_available: false, participants_reason: 'why' });
    expect(participantFields({ available: false, reason: 'why' }, ['Avery Example'])).toEqual({
      participants: ['Avery Example'],
      participants_available: false,
      participants_source: 'recent_senders',
      participants_reason: 'why',
    });
  });
});

describe('teams_list_messages participants', () => {
  it('an untitled group chat lists its members', async () => {
    const { data } = await readMessages(chatsvcWith(), { conversation: UNTITLED, limit: 1 });
    const c = data?.conversation as Conversation;
    expect(c.participants).toEqual(['Avery Example', 'Blake Sample']);
    expect(c.participants_available).toBe(true);
    expect(c.participants_source).toBe('members');
    expect(c.member_count).toBe(3);
  });

  it('a custom-titled group chat lists its members too — named from its senders and the user\'s 1:1s', async () => {
    const { data } = await readMessages(chatsvcWith(), { conversation: TITLED, limit: 1 });
    const c = data?.conversation as Conversation;
    expect(c.title).toBe('Data Migration Utility');
    // Casey is a member who never wrote and has no 1:1: counted, not named.
    expect(c).toMatchObject({
      participants: ['Avery Example', 'Blake Sample', 'Drew Example'],
      participants_available: true,
      participants_source: 'members',
      member_count: 5,
      participants_unnamed: 1,
    });
  });

  it('a meeting chat lists its members', async () => {
    const { data } = await readMessages(chatsvcWith(), { conversation: MEETING, limit: 1 });
    expect(data?.conversation).toMatchObject({
      participants: ['Avery Example'],
      participants_available: true,
      member_count: 3,
      participants_unnamed: 1,
    });
  });

  it('a channel says its participants are not available, and why', async () => {
    const chatsvc = chatsvcWith();
    const { data } = await readMessages(chatsvc, { conversation: CHANNEL, limit: 1 });
    const c = data?.conversation as Conversation;
    expect(c.participants_available).toBe(false);
    expect(c.participants_reason).toMatch(/channel/i);
    expect(chatsvc.getThread).not.toHaveBeenCalled();
  });

  it('a chat whose member list cannot be read says so instead of dropping the key', async () => {
    const chatsvc = chatsvcWith({ getThread: threadsFrom({}) });
    const { data } = await readMessages(chatsvc, { conversation: TITLED, limit: 1 });
    const c = data?.conversation as Conversation;
    expect(c.participants_available).toBe(false);
    expect(c.participants_reason).toMatch(/member list/i);
  });
});

describe('teams_list_conversations participants', () => {
  it('reads the members of titled group chats and meeting chats, not just untitled ones', async () => {
    const { data } = await listChats(chatsvcWith());
    const byId = new Map((data?.chats as Conversation[]).map((c) => [c.id, c]));
    expect(byId.get(UNTITLED)).toMatchObject({ participants: ['Avery Example', 'Blake Sample'], participants_available: true });
    expect(byId.get(TITLED)).toMatchObject({
      title: 'Data Migration Utility',
      participants: ['Avery Example', 'Blake Sample', 'Drew Example'],
      participants_available: true,
      member_count: 5,
      participants_unnamed: 1,
    });
    expect(byId.get(MEETING)).toMatchObject({ participants: ['Avery Example'], participants_available: true });
    expect(byId.get(DM)).toMatchObject({ participants: ['Drew Example'], participants_available: true, member_count: 2 });
  });

  it('participants: false skips the member reads and says so on every row', async () => {
    const chatsvc = chatsvcWith();
    const { data } = await listChats(chatsvc, { participants: false });
    expect(chatsvc.getThread).not.toHaveBeenCalled();
    const titled = (data?.chats as Conversation[]).find((c) => c.id === TITLED);
    expect(titled).toMatchObject({ participants_available: false, participants_reason: expect.stringMatching(/participants: false/) });
  });

  it(`reads at most ${LISTING_MEMBER_READS} member lists per call; the rest say why and how to get them`, async () => {
    const many = Array.from({ length: LISTING_MEMBER_READS + 3 }, (_, i) =>
      rawConv(`19:many${String(i).padStart(4, '0')}@thread.v2`, { topic: `Chat ${i}`, at: T0 + i * MIN }),
    );
    const getThread = vi.fn(async (id: string) => ({ id, members: [{ id: ME }, { id: AVERY }] }));
    const chatsvc = fakeChatsvc(many, { getThread, getMessages: perConversation() });
    const { data } = await listChats(chatsvc);
    expect(getThread).toHaveBeenCalledTimes(LISTING_MEMBER_READS);
    const rows = data?.chats as Conversation[];
    expect(rows.filter((r) => r.participants_available === true)).toHaveLength(LISTING_MEMBER_READS);
    const skipped = rows.filter((r) => r.participants_available === false);
    expect(skipped).toHaveLength(3);
    expect(skipped[0].participants_reason).toMatch(/teams_get_chat_members/);
  });

  it('a second listing reuses the member lists of chats with no new message', async () => {
    const chatsvc = chatsvcWith();
    await listChats(chatsvc);
    const first = (chatsvc.getThread as ReturnType<typeof vi.fn>).mock.calls.length;
    await listChats(chatsvc);
    expect((chatsvc.getThread as ReturnType<typeof vi.fn>).mock.calls.length).toBe(first);
  });
});

describe('teams_get_chat_members', () => {
  const PEOPLE: Record<string, DirectoryPerson> = {
    [oid(3)]: { mri: CASEY, name: 'Casey Tester', email: 'casey.tester@contoso.test' },
  };
  const substrate = {
    suggestPeople: vi.fn(async (text: string) => (PEOPLE[text] ? [PEOPLE[text]] : [])),
  };
  const getMembers = (chatsvc: ChatServiceClient, args: Record<string, unknown>) =>
    callTool((s) => registerChatMembersTools(s, { chatsvc, substrate: substrate as never }), 'teams_get_chat_members', args);

  it('lists a titled group chat\'s members by MRI and name, the user marked', async () => {
    const { data } = await getMembers(chatsvcWith(), { conversation: 'Data Migration', resolve_names: false });
    expect(data?.conversation).toMatchObject({ id: TITLED, title: 'Data Migration Utility', kind: 'group' });
    expect(data?.participants_available).toBe(true);
    expect(data?.members).toEqual([
      { mri: AVERY, role: 'Admin', name: 'Avery Example' },
      { mri: BLAKE, role: 'Admin', name: 'Blake Sample' },
      { mri: DREW, role: 'Admin', name: 'Drew Example' },
      { mri: ME, role: 'Admin', name: 'Me Myself', you: true },
      { mri: CASEY, role: 'Admin' },
    ]);
    expect(data?.participants_unnamed).toBe(1);
  });

  it('checks named people: in the chat, not in it, or unknown while someone is unnamed', async () => {
    const { data } = await getMembers(chatsvcWith(), {
      conversation: TITLED,
      person: ['Example, Avery', 'Nobody Here', CASEY, mri(99)],
      resolve_names: false,
    });
    expect(data?.checks).toEqual([
      { person: 'Example, Avery', in_chat: true, matches: [{ mri: AVERY, name: 'Avery Example' }] },
      expect.objectContaining({ person: 'Nobody Here', in_chat: 'unknown', hint: expect.stringMatching(/resolve_names/) }),
      { person: CASEY, in_chat: true, matches: [{ mri: CASEY }] },
      { person: mri(99), in_chat: false },
    ]);
  });

  it('resolve_names names the rest from the directory, so a name check is definite', async () => {
    const { data } = await getMembers(chatsvcWith(), { conversation: TITLED, person: ['Casey Tester', 'Nobody Here'], resolve_names: true });
    expect(data?.participants_unnamed).toBeUndefined();
    expect((data?.members as { mri: string; name?: string }[]).find((m) => m.mri === CASEY)).toMatchObject({
      name: 'Casey Tester',
      email: 'casey.tester@contoso.test',
    });
    expect(data?.checks).toEqual([
      { person: 'Casey Tester', in_chat: true, matches: [{ mri: CASEY, name: 'Casey Tester' }] },
      { person: 'Nobody Here', in_chat: false },
    ]);
  });

  it('a channel says its members are not available, and every check is unknown', async () => {
    const { data } = await getMembers(chatsvcWith(), { conversation: CHANNEL, person: 'Avery Example' });
    expect(data?.participants_available).toBe(false);
    expect(data?.participants_reason).toMatch(/channel/i);
    expect(data?.checks).toEqual([expect.objectContaining({ person: 'Avery Example', in_chat: 'unknown' })]);
  });
});
