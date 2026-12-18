import { describe, it, expect, vi, afterEach } from 'vitest';
import { createTestHarness, parseToolResult } from '@chrischall/mcp-utils/test';
import { McpToolError } from '@chrischall/mcp-utils';
import { registerSearchTools, matchesQuery } from '../../src/tools/search.js';
import type { ChatServiceClient, GetMessagesOptions, RawMessage } from '../../src/chatsvc.js';
import { UNTRUSTED_CONTENT_NOTE, UNTRUSTED_DESCRIPTION_SUFFIX } from '../../src/tools/untrusted.js';
import { DAY, fakeChatsvc, ME, pinClock, rawConv, rawMsg } from './fake-chatsvc.js';
import { messageWebUrl, parseMessageLink } from '../../src/tools/message-link.js';
import { parseSearchQuery } from '../../src/tools/search-query.js';
import type { SubstrateMessage, SubstratePage, SubstrateSearch, SubstrateSearchRequest } from '../../src/substrate.js';

const NOW = 1_760_000_000_000;
const MIN = 60_000;

const GROUP = '19:group0001@thread.v2';
const OTHER_GROUP = '19:group0002@thread.v2';
const CHANNEL = '19:chan0001@thread.tacv2';
const TEAM = '19:team0001@thread.tacv2';
const OLD = '19:group0003@thread.v2';

const CONVS = [
  rawConv(GROUP, { topic: 'Project Falcon', at: NOW - 1 * MIN }),
  rawConv(OTHER_GROUP, { topic: 'Launch party', at: NOW - 2 * DAY }),
  rawConv(CHANNEL, { topic: 'Design', at: NOW - 3 * DAY, spaceId: TEAM }),
  rawConv(TEAM, { topic: 'Platform Team', at: NOW - 400 * DAY }),
  rawConv(OLD, { topic: 'Ancient history', at: NOW - 90 * DAY }),
];

/** Every conversation's messages, keyed by id. */
const MESSAGES: Record<string, RawMessage[]> = {
  [GROUP]: [
    rawMsg(NOW - 10 * MIN, { text: '<p>The <b>deploy</b> is done</p>', sender: 'Ada Example', conv: GROUP }),
    rawMsg(NOW - 5 * MIN, { text: 'lunch?', sender: 'Bob Example', conv: GROUP }),
    rawMsg(NOW - 4 * MIN, { text: 'Deploy again tomorrow', fromMe: true, conv: GROUP }),
    rawMsg(NOW - 3 * MIN, { text: 'deploy deleted', deleted: true, conv: GROUP }),
    rawMsg(NOW - 2 * MIN, { type: 'ThreadActivity/AddMember', text: '<addmember>deploy</addmember>', conv: GROUP }),
  ],
  [OTHER_GROUP]: [rawMsg(NOW - 2 * DAY, { text: 'party deploy plan', sender: 'Cy Example', conv: OTHER_GROUP })],
  [CHANNEL]: [
    rawMsg(NOW - 40 * DAY, { text: 'deploy, but too old', conv: CHANNEL }),
    rawMsg(NOW - 3 * DAY, { text: 'channel DEPLOY reply', sender: 'Ada Example', conv: CHANNEL, rootId: NOW - 4 * DAY }),
  ],
  [TEAM]: [],
  [OLD]: [rawMsg(NOW - 90 * DAY, { text: 'deploy from long ago', conv: OLD })],
};

/** A `getMessages` that pages each conversation's own messages, newest first, like the real client. */
function perConversation(byId: Record<string, RawMessage[]> = MESSAGES) {
  return vi.fn(async (id: string, opts: GetMessagesOptions) => {
    const newestFirst = [...(byId[id] ?? [])].sort((a, b) => Number(b.id) - Number(a.id));
    const out: RawMessage[] = [];
    for (const m of newestFirst) {
      if (opts.stopAt?.(m)) return out;
      out.push(m);
      if (out.length >= opts.max) {
        opts.onCapped?.();
        return out;
      }
    }
    return out;
  });
}

function chatsvcWith(overrides: Record<string, unknown> = {}): ChatServiceClient {
  return fakeChatsvc(CONVS, { getMessages: perConversation(), ...overrides });
}

async function call(chatsvc: ChatServiceClient, args: Record<string, unknown>, substrate?: SubstrateSearch) {
  const harness = await createTestHarness((server) => registerSearchTools(server, { chatsvc, ...(substrate ? { substrate } : {}) }));
  try {
    const result = await harness.callTool('teams_search_messages', args);
    return { result, data: result.isError ? undefined : (parseToolResult(result) as Record<string, unknown>) };
  } finally {
    await harness.close();
  }
}

function errorText(result: { content?: unknown[] }): string {
  return (result.content?.[0] as { text?: string })?.text ?? '';
}

type Hit = {
  conversation: { id: string; title: string; kind: string; team?: string };
  message: { id: string; time: string; sender: string; fromMe: boolean; text: string; replyTo?: string };
};

afterEach(() => vi.useRealTimers());

describe('matchesQuery', () => {
  it('matches a case-insensitive substring', () => {
    expect(matchesQuery('The Deploy is done', 'deploy')).toBe(true);
    expect(matchesQuery('nothing here', 'deploy')).toBe(false);
  });

  it('requires every whitespace-separated word, in any order', () => {
    expect(matchesQuery('party deploy plan', 'plan deploy')).toBe(true);
    expect(matchesQuery('party deploy plan', 'deploy budget')).toBe(false);
  });

  it('matches a quoted phrase as one term', () => {
    expect(matchesQuery('the deploy plan', '"deploy plan"')).toBe(true);
    expect(matchesQuery('plan the deploy', '"deploy plan"')).toBe(false);
  });

  it('matches nothing for a query of only whitespace or quotes', () => {
    expect(matchesQuery('anything', '  ""  ')).toBe(false);
  });
});

describe('teams_search_messages', () => {
  it('names an untitled group chat in a hit by its participants, as the listing tools do', async () => {
    pinClock(NOW);
    const UNTITLED = '19:untitled0001@thread.v2';
    const convs = [rawConv(UNTITLED, { at: NOW - MIN, sender: 'Bob Example' })];
    const msgs = {
      [UNTITLED]: [
        { ...rawMsg(NOW - 10 * MIN, { text: 'deploy done', sender: 'Ada Example', conv: UNTITLED }), from: 'https://x/contacts/8:orgid:ada' },
        rawMsg(NOW - MIN, { text: 'ok', sender: 'Bob Example', conv: UNTITLED }),
      ],
    };
    const { data } = await call(fakeChatsvc(convs, { getMessages: perConversation(msgs) }), { query: 'deploy' });
    expect((data?.hits as Hit[])[0].conversation).toEqual({
      id: UNTITLED,
      title: 'Group chat: Ada Example; Bob Example',
      kind: 'group',
      participants: ['Ada Example', 'Bob Example'],
    });
  });

  it('finds matching user messages across conversations, newest first, from the last 30 days', async () => {
    pinClock(NOW);
    const { data } = await call(chatsvcWith(), { query: 'deploy' });
    const hits = data?.hits as Hit[];

    expect(hits.map((h) => h.message.text)).toEqual([
      'Deploy again tomorrow',
      'The deploy is done',
      'party deploy plan',
      'channel DEPLOY reply',
    ]);
    expect(hits[0]).toMatchObject({
      conversation: { id: GROUP, title: 'Project Falcon', kind: 'group' },
      message: { fromMe: true, time: new Date(NOW - 4 * MIN).toISOString() },
    });
    expect(hits[3]).toMatchObject({
      conversation: { id: CHANNEL, kind: 'channel', team: 'Platform Team' },
      message: { sender: 'Ada Example', replyTo: String(NOW - 4 * DAY) },
    });
    expect(data?.total_hits).toBe(4);
    expect(data).not.toHaveProperty('truncated');
  });

  it('never returns deleted messages or system events, even when their content matches', async () => {
    pinClock(NOW);
    const { data } = await call(chatsvcWith(), { query: 'deploy', conversation: GROUP });
    expect((data?.hits as Hit[]).map((h) => h.message.text)).toEqual(['Deploy again tomorrow', 'The deploy is done']);
  });

  it('returns no attachments or reactions noise — just the message fields a hit needs', async () => {
    pinClock(NOW);
    const { data } = await call(chatsvcWith(), { query: 'lunch' });
    const [hit] = data?.hits as Hit[];
    expect(Object.keys(hit.message).sort()).toEqual(['edited', 'fromMe', 'id', 'sender', 'senderMri', 'text', 'time', 'webUrl']);
  });

  it('does not read a conversation whose newest activity is older than the window', async () => {
    pinClock(NOW);
    const chatsvc = chatsvcWith();
    const { data } = await call(chatsvc, { query: 'deploy' });
    const read = vi.mocked(chatsvc.getMessages).mock.calls.map(([id]) => id);
    expect(read).not.toContain(OLD);
    expect(read).not.toContain(TEAM);
    expect(data?.scan).toMatchObject({
      method: 'client_scan',
      since: new Date(NOW - 30 * DAY).toISOString(),
      conversations_scanned: 3,
      conversations_outside_window: 2,
      conversations_not_scanned: 0,
    });
  });

  it('stops each read at the since cutoff, newest first', async () => {
    pinClock(NOW);
    const chatsvc = chatsvcWith();
    await call(chatsvc, { query: 'deploy' });
    const channelRead = vi.mocked(chatsvc.getMessages).mock.calls.find(([id]) => id === CHANNEL);
    const stopAt = channelRead?.[1].stopAt;
    expect(stopAt?.(rawMsg(NOW - 31 * DAY))).toBe(true);
    expect(stopAt?.(rawMsg(NOW - 29 * DAY))).toBe(false);
  });

  it('honours an explicit since, widening the window to older conversations', async () => {
    pinClock(NOW);
    const { data } = await call(chatsvcWith(), {
      query: 'deploy',
      since: new Date(NOW - 100 * DAY).toISOString(),
    });
    const texts = (data?.hits as Hit[]).map((h) => h.message.text);
    expect(texts).toContain('deploy, but too old');
    expect(texts).toContain('deploy from long ago');
  });

  it('honours an explicit since, narrowing the window', async () => {
    pinClock(NOW);
    const { data } = await call(chatsvcWith(), { query: 'deploy', since: new Date(NOW - 1 * DAY).toISOString() });
    expect((data?.hits as Hit[]).map((h) => h.message.text)).toEqual(['Deploy again tomorrow', 'The deploy is done']);
  });

  it('filters by a case-insensitive substring of the sender display name', async () => {
    pinClock(NOW);
    const { data } = await call(chatsvcWith(), { query: 'deploy', from: 'ada' });
    expect((data?.hits as Hit[]).map((h) => h.message.text)).toEqual(['The deploy is done', 'channel DEPLOY reply']);
  });

  it('narrows to one conversation by name, reading only that one', async () => {
    pinClock(NOW);
    const chatsvc = chatsvcWith();
    const { data } = await call(chatsvc, { query: 'deploy', conversation: 'launch' });
    expect((data?.hits as Hit[]).map((h) => h.conversation.id)).toEqual([OTHER_GROUP]);
    expect(vi.mocked(chatsvc.getMessages).mock.calls.map(([id]) => id)).toEqual([OTHER_GROUP]);
    expect(data?.scan).toMatchObject({ conversations_scanned: 1 });
  });

  it('narrows to a named conversation even when its newest activity predates the window', async () => {
    pinClock(NOW);
    const { data } = await call(chatsvcWith(), { query: 'deploy', conversation: OLD, since: new Date(NOW - 100 * DAY).toISOString() });
    expect((data?.hits as Hit[]).map((h) => h.message.text)).toEqual(['deploy from long ago']);
  });

  it('fails clearly when the conversation name matches nothing', async () => {
    pinClock(NOW);
    const { result } = await call(chatsvcWith(), { query: 'deploy', conversation: 'no such chat' });
    expect(result.isError).toBe(true);
    expect(errorText(result)).toContain('No chat or channel matches');
  });

  it('keeps the newest `limit` hits and says when there were more', async () => {
    pinClock(NOW);
    const { data } = await call(chatsvcWith(), { query: 'deploy', limit: 2 });
    expect((data?.hits as Hit[]).map((h) => h.message.text)).toEqual(['Deploy again tomorrow', 'The deploy is done']);
    expect(data?.total_hits).toBe(4);
    expect(data?.truncated).toMatchObject({ returned: 2, total: 4 });
  });

  it('defaults limit to 25', async () => {
    pinClock(NOW);
    const many = Array.from({ length: 30 }, (_, i) => rawMsg(NOW - (i + 1) * MIN, { text: `deploy ${i}`, conv: GROUP }));
    const chatsvc = fakeChatsvc([CONVS[0]], { getMessages: perConversation({ [GROUP]: many }) });
    const { data } = await call(chatsvc, { query: 'deploy' });
    expect(data?.hits as Hit[]).toHaveLength(25);
    expect(data?.total_hits).toBe(30);
  });

  it('reports a conversation whose read hit the per-conversation cap as partially scanned', async () => {
    pinClock(NOW);
    const chatsvc = chatsvcWith({
      getMessages: vi.fn(async (_id: string, opts: GetMessagesOptions) => {
        opts.onCapped?.();
        return [];
      }),
    });
    const { data } = await call(chatsvc, { query: 'deploy', conversation: GROUP });
    expect(data?.scan).toMatchObject({ partially_scanned: [{ id: GROUP, title: 'Project Falcon' }] });
  });

  it('skips a conversation that answers 404/403 and counts it', async () => {
    pinClock(NOW);
    const ok = perConversation();
    const chatsvc = chatsvcWith({
      getMessages: vi.fn(async (id: string, opts: GetMessagesOptions) => {
        if (id === CHANNEL) throw new McpToolError('gone', { status: 404, kind: 'http' });
        return ok(id, opts);
      }),
    });
    const { data } = await call(chatsvc, { query: 'deploy' });
    expect((data?.hits as Hit[]).map((h) => h.conversation.id)).not.toContain(CHANNEL);
    expect(data?.scan).toMatchObject({ skipped_unreachable: 1 });
    expect(data).not.toHaveProperty('errors');
  });

  it('lists a conversation whose read failed in errors and returns the rest', async () => {
    pinClock(NOW);
    const ok = perConversation();
    const chatsvc = chatsvcWith({
      getMessages: vi.fn(async (id: string, opts: GetMessagesOptions) => {
        if (id === OTHER_GROUP) throw new McpToolError('boom', { status: 500, kind: 'http' });
        return ok(id, opts);
      }),
    });
    const { data } = await call(chatsvc, { query: 'deploy' });
    expect((data?.hits as Hit[]).length).toBe(3);
    expect(data?.errors).toEqual([expect.objectContaining({ conversation: expect.objectContaining({ id: OTHER_GROUP }) })]);
  });

  it('fails the call when every read failed', async () => {
    pinClock(NOW);
    const chatsvc = chatsvcWith({
      getMessages: vi.fn(async () => {
        throw new McpToolError('rate limited', { status: 429, kind: 'http' });
      }),
    });
    const { result } = await call(chatsvc, { query: 'deploy' });
    expect(result.isError).toBe(true);
  });

  it('scans the most recently active conversations first and reports what the cap left out', async () => {
    pinClock(NOW);
    const convs = Array.from({ length: 120 }, (_, i) =>
      rawConv(`19:bulk${String(i).padStart(4, '0')}@thread.v2`, { topic: `Bulk ${i}`, at: NOW - (i + 1) * MIN }),
    );
    const chatsvc = fakeChatsvc(convs, { getMessages: perConversation({}) });
    const { data } = await call(chatsvc, { query: 'deploy' });
    const read = vi.mocked(chatsvc.getMessages).mock.calls.map(([id]) => id);
    expect(read).toHaveLength(100);
    expect(read).toContain('19:bulk0000@thread.v2');
    expect(read).not.toContain('19:bulk0119@thread.v2');
    expect(data?.scan).toMatchObject({ conversations_scanned: 100, conversations_not_scanned: 20 });
    expect((data?.scan as { hint?: string }).hint).toMatch(/conversation/);
  });

  it('scans more conversations when max_conversations asks for them', async () => {
    pinClock(NOW);
    const convs = Array.from({ length: 120 }, (_, i) =>
      rawConv(`19:bulk${String(i).padStart(4, '0')}@thread.v2`, { topic: `Bulk ${i}`, at: NOW - (i + 1) * MIN }),
    );
    const chatsvc = fakeChatsvc(convs, { getMessages: perConversation({}) });
    const { data } = await call(chatsvc, { query: 'deploy', max_conversations: 120 });
    expect(vi.mocked(chatsvc.getMessages).mock.calls).toHaveLength(120);
    expect(data?.scan).toMatchObject({ conversations_scanned: 120, conversations_not_scanned: 0 });
    expect(data?.scan).not.toHaveProperty('hint');
  });

  it('names max_conversations in the hint when the cap left conversations out', async () => {
    pinClock(NOW);
    const convs = Array.from({ length: 3 }, (_, i) => rawConv(`19:bulk${i}@thread.v2`, { topic: `Bulk ${i}`, at: NOW - (i + 1) * MIN }));
    const chatsvc = fakeChatsvc(convs, { getMessages: perConversation({}) });
    const { data } = await call(chatsvc, { query: 'deploy', max_conversations: 2 });
    expect((data?.scan as { hint: string }).hint).toContain('max_conversations');
  });

  it('leaves out channels hidden in Teams unless one is named', async () => {
    pinClock(NOW);
    const hidden = rawConv('19:hidden0001@thread.tacv2', { topic: 'Muted', at: NOW - MIN, interest: 'NotInterested', spaceId: TEAM });
    const chatsvc = fakeChatsvc([...CONVS, hidden], { getMessages: perConversation() });
    await call(chatsvc, { query: 'deploy' });
    expect(vi.mocked(chatsvc.getMessages).mock.calls.map(([id]) => id)).not.toContain(hidden.id);
  });

  it('wraps the result in the untrusted-content envelope and warns in the description', async () => {
    pinClock(NOW);
    const { data } = await call(chatsvcWith(), { query: 'deploy' });
    expect(data?.untrusted_content).toBe(true);
    expect(data?.note).toBe(UNTRUSTED_CONTENT_NOTE);
    const harness = await createTestHarness((server) => registerSearchTools(server, { chatsvc: chatsvcWith() }));
    try {
      const tool = (await harness.listTools()).find((t) => t.name === 'teams_search_messages');
      expect(tool?.description).toContain(UNTRUSTED_DESCRIPTION_SUFFIX);
    } finally {
      await harness.close();
    }
  });

  it('describes since as applying to both paths and the every-word rule as the scan\'s alone', async () => {
    const harness = await createTestHarness((server) => registerSearchTools(server, { chatsvc: chatsvcWith() }));
    try {
      const tool = (await harness.client.listTools()).tools.find((t) => t.name === 'teams_search_messages');
      expect(tool?.description).not.toMatch(/window-bound/);
      expect(tool?.description).toMatch(/all of your history unless since/);
      const query = (tool?.inputSchema.properties as Record<string, { description?: string }>).query;
      expect(query.description).toMatch(/The scan requires every word/);
    } finally {
      await harness.close();
    }
  });

  it('rejects a since that is not a date-time', async () => {
    const { result } = await call(chatsvcWith(), { query: 'deploy', since: 'last tuesday' });
    expect(result.isError).toBe(true);
  });
});

/** A fake Substrate client serving `results` in pages of the requested size, newest first as given. */
function fakeSubstrate(
  results: SubstrateMessage[],
  opts: { configured?: boolean; fail?: Error; total?: number } = {},
): SubstrateSearch & { searchMessages: ReturnType<typeof vi.fn> } {
  return {
    isConfigured: () => opts.configured ?? true,
    searchMessages: vi.fn(async (req: SubstrateSearchRequest): Promise<SubstratePage> => {
      if (opts.fail) throw opts.fail;
      const page = results.slice(req.from, req.from + req.size);
      return {
        results: page,
        moreAvailable: req.from + req.size < results.length,
        unmapped: 0,
        ...(opts.total !== undefined ? { total: opts.total } : {}),
      };
    }),
    suggestPeople: vi.fn(async () => []),
  };
}

function sub(at: number, conv: string, extra: Partial<SubstrateMessage> = {}): SubstrateMessage {
  return {
    conversationId: conv,
    messageId: String(at),
    time: new Date(at).toISOString(),
    sender: 'Ada Example',
    text: 'the deploy is done',
    ...extra,
  };
}

describe('teams_search_messages via Substrate', () => {
  it('uses Substrate by default, mapping hits to the scan\'s hit shape, and reads no conversation', async () => {
    pinClock(NOW);
    const chatsvc = chatsvcWith();
    const substrate = fakeSubstrate([
      sub(NOW - 1 * MIN, GROUP, { sender: 'Me Myself', senderEmail: 'me@example.test', text: 'use <b> literally' }),
      sub(NOW - 3 * DAY, CHANNEL, { replyTo: String(NOW - 4 * DAY), subject: 'Release' }),
    ]);
    const { data } = await call(chatsvc, { query: 'deploy' }, substrate);

    expect(data?.source).toBe('substrate');
    expect(data).not.toHaveProperty('fallback_reason');
    expect(data).not.toHaveProperty('scan');
    expect(vi.mocked(chatsvc.getMessages)).not.toHaveBeenCalled();
    const hits = data?.hits as Hit[];
    expect(hits[0]).toEqual({
      conversation: { id: GROUP, title: 'Project Falcon', kind: 'group' },
      // Plain text kept as is; no fromMe (a hit carries no MRI); always an excerpt.
      message: { id: String(NOW - 1 * MIN), time: new Date(NOW - 1 * MIN).toISOString(), sender: 'Me Myself', text: 'use <b> literally', excerpt: true, webUrl: messageWebUrl(GROUP, String(NOW - 1 * MIN)) },
    });
    expect(hits[1]).toEqual({
      conversation: { id: CHANNEL, title: 'Design', kind: 'channel', team: 'Platform Team', teamName: 'Platform Team', teamId: expect.any(String), channelName: 'Design' },
      message: {
        id: String(NOW - 3 * DAY),
        time: new Date(NOW - 3 * DAY).toISOString(),
        sender: 'Ada Example',
        text: 'the deploy is done',
        excerpt: true,
        subject: 'Release',
        replyTo: String(NOW - 4 * DAY),
        webUrl: `${messageWebUrl(CHANNEL, String(NOW - 3 * DAY))}?parentMessageId=${NOW - 4 * DAY}`,
      },
    });
    expect(data?.substrate).toMatchObject({ pages_read: 1, results_read: 2 });
    expect(substrate.searchMessages.mock.calls[0][0]).toEqual({ query: 'deploy', from: 0, size: 50 });
  });

  it('names a conversation missing from the listing by its id and a kind read off the id', async () => {
    pinClock(NOW);
    const { data } = await call(chatsvcWith(), { query: 'deploy' }, fakeSubstrate([sub(NOW - MIN, '19:gone0001@thread.tacv2')]));
    expect((data?.hits as Hit[])[0].conversation).toEqual({ id: '19:gone0001@thread.tacv2', title: '19:gone0001@thread.tacv2', kind: 'channel' });
  });

  it('sends since server-side, re-checks it, and stops paging once a whole page is older than it', async () => {
    pinClock(NOW);
    const results = [
      ...Array.from({ length: 50 }, (_, i) => sub(NOW - (i + 1) * MIN, GROUP)),
      ...Array.from({ length: 50 }, (_, i) => sub(NOW - 40 * DAY - i * MIN, GROUP)),
      ...Array.from({ length: 50 }, (_, i) => sub(NOW - 50 * DAY - i * MIN, GROUP)),
    ];
    const substrate = fakeSubstrate(results);
    const { data } = await call(chatsvcWith(), { query: 'deploy', limit: 200, since: new Date(NOW - 30 * DAY).toISOString() }, substrate);
    expect(data?.hits as Hit[]).toHaveLength(50);
    expect(substrate.searchMessages).toHaveBeenCalledTimes(2);
    expect(data?.substrate).toMatchObject({ since: new Date(NOW - 30 * DAY).toISOString(), pages_read: 2 });
  });

  it('applies from client-side on the sender display name', async () => {
    pinClock(NOW);
    const { data } = await call(
      chatsvcWith(),
      { query: 'deploy', from: 'bob' },
      fakeSubstrate([sub(NOW - MIN, GROUP), sub(NOW - 2 * MIN, GROUP, { sender: 'Bob Example' })]),
    );
    expect((data?.hits as Hit[]).map((h) => h.message.sender)).toEqual(['Bob Example']);
  });

  it('narrows to one named conversation server-side (and re-checks it), never falling to the scan', async () => {
    pinClock(NOW);
    const chatsvc = chatsvcWith();
    const substrate = fakeSubstrate([sub(NOW - MIN, GROUP), sub(NOW - 2 * DAY, OTHER_GROUP)]);
    const since = new Date(NOW - 7 * DAY).toISOString();
    const { data } = await call(chatsvc, { query: 'deploy', conversation: 'launch', since }, substrate);
    expect(data?.source).toBe('substrate');
    expect((data?.hits as Hit[]).map((h) => h.conversation.id)).toEqual([OTHER_GROUP]);
    expect(substrate.searchMessages.mock.calls[0][0]).toMatchObject({
      query: 'deploy',
      conversationId: OTHER_GROUP,
      sentAfter: NOW - 7 * DAY,
    });
    expect(vi.mocked(chatsvc.getMessages)).not.toHaveBeenCalled();
  });

  it('pages until limit is filled and says when there were more', async () => {
    pinClock(NOW);
    const results = Array.from({ length: 120 }, (_, i) => sub(NOW - (i + 1) * MIN, GROUP));
    const substrate = fakeSubstrate(results, { total: 120 });
    const { data } = await call(chatsvcWith(), { query: 'deploy', limit: 60 }, substrate);
    expect(data?.hits as Hit[]).toHaveLength(60);
    expect(substrate.searchMessages.mock.calls.map(([r]) => (r as SubstrateSearchRequest).from)).toEqual([0, 50]);
    expect(data?.truncated).toMatchObject({ returned: 60 });
    expect(data?.total_hits).toBe(120);
  });

  it('reports an exact count, not Substrate\'s estimate, once Substrate has run out', async () => {
    pinClock(NOW);
    // Live, a phrase query said Total 86 and paged to 11 with MoreResultsAvailable false.
    const substrate = fakeSubstrate([sub(NOW - MIN, GROUP), sub(NOW - 2 * MIN, GROUP)], { total: 86 });
    const { data } = await call(chatsvcWith(), { query: 'deploy' }, substrate);
    expect(data?.total_hits).toBe(2);
    expect(data).not.toHaveProperty('truncated');
  });

  it('reports Substrate\'s own total only when no client-side filter applied', async () => {
    pinClock(NOW);
    const substrate = fakeSubstrate([sub(NOW - MIN, GROUP), sub(NOW - 2 * MIN, GROUP, { sender: 'Bob Example' })], { total: 2 });
    const { data } = await call(chatsvcWith(), { query: 'deploy', from: 'bob' }, substrate);
    expect(data?.total_hits).toBe(1);
  });

  it('falls back to the scan, saying why, when Substrate fails', async () => {
    pinClock(NOW);
    const chatsvc = chatsvcWith();
    const substrate = fakeSubstrate([], { fail: new Error('could not capture a Substrate search token from the browser (timed out)') });
    const { data } = await call(chatsvc, { query: 'deploy' }, substrate);
    expect(data?.source).toBe('scan');
    expect(data?.fallback_reason).toMatch(/could not capture a Substrate search token/);
    expect(data?.scan).toMatchObject({ method: 'client_scan' });
    expect((data?.hits as Hit[]).length).toBe(4);
  });

  it('falls back to the scan when Substrate is not configured, without calling it', async () => {
    pinClock(NOW);
    const substrate = fakeSubstrate([], { configured: false });
    const { data } = await call(chatsvcWith(), { query: 'deploy' }, substrate);
    expect(data?.source).toBe('scan');
    expect(data?.fallback_reason).toMatch(/TEAMS_DISABLE_FETCHPROXY/);
    expect(substrate.searchMessages).not.toHaveBeenCalled();
  });

  it('mode "scan" never calls Substrate and gives no fallback_reason', async () => {
    pinClock(NOW);
    const substrate = fakeSubstrate([sub(NOW - MIN, GROUP)]);
    const { data } = await call(chatsvcWith(), { query: 'deploy', mode: 'scan' }, substrate);
    expect(data?.source).toBe('scan');
    expect(data).not.toHaveProperty('fallback_reason');
    expect(substrate.searchMessages).not.toHaveBeenCalled();
  });

  it('mode "substrate" forces a capture attempt and fails rather than falling back', async () => {
    pinClock(NOW);
    const chatsvc = chatsvcWith();
    const substrate = fakeSubstrate([], { fail: new McpToolError('Substrate search returned HTTP 500.', { status: 500, kind: 'http' }) });
    const { result } = await call(chatsvc, { query: 'deploy', mode: 'substrate' }, substrate);
    expect(result.isError).toBe(true);
    expect(errorText(result)).toContain('HTTP 500');
    expect(substrate.searchMessages.mock.calls[0][1]).toEqual({ force: true });
    expect(vi.mocked(chatsvc.getMessages)).not.toHaveBeenCalled();
  });

  it('keeps the untrusted-content envelope on a Substrate result', async () => {
    pinClock(NOW);
    const { data } = await call(chatsvcWith(), { query: 'deploy' }, fakeSubstrate([sub(NOW - MIN, GROUP)]));
    expect(data?.untrusted_content).toBe(true);
    expect(data?.note).toBe(UNTRUSTED_CONTENT_NOTE);
  });
});

describe('parseSearchQuery', () => {
  it('takes the Teams search box operators out of the words', () => {
    expect(parseSearchQuery('aura "pr review" is:Messages from:"Ada Example" in:DevOps after:2026-04-01 before:2026-04-03')).toEqual({
      words: 'aura "pr review"',
      from: 'Ada Example',
      in: 'DevOps',
      after: Date.parse('2026-04-01T00:00:00Z'),
      before: Date.parse('2026-04-03T00:00:00Z'),
    });
  });

  it.each(['subjct:aura', 'is:unread', 'before:yesterday', 'before:2026-13-45', 'from:', 'from:a from:b'])('refuses %s instead of searching for it as a word', (q) => {
    expect(() => parseSearchQuery(`deploy ${q}`)).toThrow();
  });

  it('leaves links, times, quoted text and a trailing colon alone', () => {
    const q = 'https://e.example/x 10:30 "error:timeout" note: C:\\tmp';
    expect(parseSearchQuery(q).words).toBe(q);
  });

  it('refuses a query of operators only', () => {
    expect(() => parseSearchQuery('is:Messages')).toThrow(/word to search for/);
  });
});

describe('matchesQuery: word forms and OR', () => {
  it('matches other forms of a word, but a quoted phrase only as written', () => {
    expect(matchesQuery('harness aura pr reviews', 'aura pr review')).toBe(true);
    expect(matchesQuery('one review', 'reviews')).toBe(true);
    expect(matchesQuery('we deploy', 'deployed')).toBe(true);
    expect(matchesQuery('one review', '"reviews"')).toBe(false);
    expect(matchesQuery('new', 'news')).toBe(false);
  });

  it('OR joins the terms beside it; a lower-case or is a word', () => {
    expect(matchesQuery('deploy failed', 'deploy failed OR broken')).toBe(true);
    expect(matchesQuery('deploy broken', 'deploy failed OR broken')).toBe(true);
    expect(matchesQuery('broken', 'deploy failed OR broken')).toBe(false);
    expect(matchesQuery('deploy', 'deploy or')).toBe(false);
  });
});

describe('teams_search_messages: what a scan matches and says', () => {
  const ROOT = NOW - 3 * DAY;
  const post = (over: Partial<RawMessage> = {}) => ({ ...rawMsg(ROOT, { text: '<a href="https://wiki.example/pages/Aura-Guide">guide</a>', sender: 'Ada Example', conv: CHANNEL }), ...over });
  const withChannel = (messages: RawMessage[]) => chatsvcWith({ getMessages: perConversation({ [CHANNEL]: messages }) });
  const ids = (data?: Record<string, unknown>) => (data?.hits as Hit[]).map((h) => h.message.id);

  it('finds a thread root by its subject, in scan mode, with a link to it', async () => {
    pinClock(NOW);
    const m = post({ properties: { subject: 'harness aura pr reviews' } });
    const { data } = await call(withChannel([m]), { query: 'aura pr review is:Messages', mode: 'scan' });
    expect(ids(data)).toEqual([String(ROOT)]);
    const message = (data?.hits as { message: { subject: string; webUrl: string } }[])[0].message;
    expect(message.subject).toBe('harness aura pr reviews');
    expect(message.webUrl).toBe(messageWebUrl(CHANNEL, String(ROOT)));
  });

  it('matches link addresses and attachment names', async () => {
    pinClock(NOW);
    const file = { ...rawMsg(ROOT - MIN, { text: 'see attached', conv: CHANNEL }), properties: { files: JSON.stringify([{ fileName: 'Q4-forecast.xlsx', title: 'Q4-forecast.xlsx', objectUrl: 'https://x.sharepoint.com/Q4-forecast.xlsx' }]) } };
    expect(ids((await call(withChannel([post(), file]), { query: 'aura-guide' })).data)).toEqual([String(ROOT)]);
    expect(ids((await call(withChannel([post(), file]), { query: 'forecast' })).data)).toEqual([String(ROOT - MIN)]);
  });

  it('counts the channel and team name towards a match, but never matches on them alone', async () => {
    pinClock(NOW);
    const messages = [rawMsg(ROOT, { text: 'deploy is done', conv: CHANNEL }), rawMsg(ROOT - MIN, { text: 'lunch', conv: CHANNEL })];
    expect(ids((await call(withChannel(messages), { query: 'deploy platform design' })).data)).toEqual([String(ROOT)]);
    expect(ids((await call(withChannel(messages), { query: 'design' })).data)).toEqual([]);
  });

  it('links a thread reply with its root', async () => {
    pinClock(NOW);
    const { data } = await call(chatsvcWith(), { query: 'channel deploy reply' });
    const url = (data?.hits as { message: { webUrl: string } }[])[0].message.webUrl;
    expect(url).toBe(`${messageWebUrl(CHANNEL, String(NOW - 3 * DAY))}?parentMessageId=${NOW - 4 * DAY}`);
    expect(parseMessageLink(url)).toEqual({ conversation: CHANNEL, messageId: String(NOW - 3 * DAY) });
  });

  it('applies from:, in:, after: and before: like the arguments, before: excluding its own day', async () => {
    pinClock(NOW);
    const day = (ms: number) => new Date(ms).toISOString().slice(0, 10);
    expect(ids((await call(chatsvcWith(), { query: 'deploy from:ada in:Falcon' })).data)).toEqual([String(NOW - 10 * MIN)]);
    const old = (await call(chatsvcWith(), { query: `deploy after:${day(NOW - 100 * DAY)} before:${day(NOW - 30 * DAY)}` })).data;
    expect(ids(old)).toEqual([String(NOW - 40 * DAY), String(NOW - 90 * DAY)]);
  });

  it('refuses an operator that contradicts an argument, and an unknown one', async () => {
    const both = await call(chatsvcWith(), { query: 'deploy from:ada', from: 'bob' });
    expect(errorText(both.result)).toMatch(/from: .*and the from argument/);
    const unknown = await call(chatsvcWith(), { query: 'deploy folder:x' });
    expect(unknown.result.isError).toBe(true);
    expect(errorText(unknown.result)).toMatch(/folder:/);
  });

  it('a fallback says why, how to fix it and what the scan covered', async () => {
    pinClock(NOW);
    const fail = new McpToolError('no token', { hint: 'Click into the search box.' });
    const { data } = await call(chatsvcWith(), { query: 'deploy' }, fakeSubstrate([], { fail }));
    expect(data?.fallback).toMatchObject({
      mode: 'scan',
      reason: expect.stringContaining('no token'),
      how_to_fix: expect.stringContaining('Click into the search box.'),
      searched: { conversations: 3, since: new Date(NOW - 30 * DAY).toISOString() },
    });
    expect((data?.warnings as string[]).join(' ')).toMatch(/not a full search.*3 conversations/);
  });

  it('warns about what a scan left out: hidden channels, the conversation cap, the default window', async () => {
    pinClock(NOW);
    const hidden = rawConv('19:hidden0001@thread.tacv2', { topic: 'Muted', at: NOW - MIN, interest: 'NotInterested', spaceId: TEAM });
    const chatsvc = fakeChatsvc([...CONVS, hidden], { getMessages: perConversation() });
    const { data } = await call(chatsvc, { query: 'deploy', mode: 'scan', max_conversations: 1 });
    expect(data?.scan).toMatchObject({ hidden_channels_skipped: 1, conversations_not_scanned: 2 });
    const warnings = (data?.warnings as string[]).join(' ');
    expect(warnings).toMatch(/1 hidden channel/);
    expect(warnings).toMatch(/2 .*not scanned/);
    expect(warnings).toMatch(/last 30 days/);
  });

  it('sort "relevance" puts a subject match above newer passing mentions', async () => {
    pinClock(NOW);
    const messages = [
      rawMsg(NOW - MIN, { text: 'pr and aura, then a review', conv: CHANNEL }),
      post({ properties: { subject: 'harness aura pr reviews' } }),
    ];
    const args = { query: 'aura pr review', limit: 1 };
    expect(ids((await call(withChannel(messages), args)).data)).toEqual([String(NOW - MIN)]);
    expect(ids((await call(withChannel(messages), { ...args, sort: 'relevance' })).data)).toEqual([String(ROOT)]);
  });
});

describe('teams_search_messages via Substrate: operators and window', () => {
  it('sends only the words, searches all history by default, and applies before: to what comes back', async () => {
    pinClock(NOW);
    const substrate = fakeSubstrate([sub(NOW - MIN, GROUP), sub(NOW - 200 * DAY, CHANNEL, { subject: 'harness aura pr reviews' })]);
    const before = new Date(NOW - 100 * DAY).toISOString().slice(0, 10);
    const { data } = await call(chatsvcWith(), { query: `aura pr review is:Messages before:${before}` }, substrate);
    expect(substrate.searchMessages.mock.calls[0][0]).toEqual({ query: 'aura pr review', from: 0, size: 50 });
    expect((data?.hits as Hit[]).map((h) => h.message.id)).toEqual([String(NOW - 200 * DAY)]);
    // Always present, so a caller can tell "no limit" from a missing field.
    expect(data?.substrate).toHaveProperty('since', null);
  });

  it('keeps paging past a page that is wholly newer than before:', async () => {
    pinClock(NOW);
    const results = [...Array.from({ length: 50 }, (_, i) => sub(NOW - (i + 1) * MIN, GROUP)), sub(NOW - 200 * DAY, GROUP)];
    const before = new Date(NOW - 100 * DAY).toISOString();
    const { data } = await call(chatsvcWith(), { query: `deploy before:${before}` }, fakeSubstrate(results));
    expect(data?.hits).toHaveLength(1);
  });
});
