import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createTestHarness, parseToolResult } from '@chrischall/mcp-utils/test';
import { registerSendTools } from '../../src/tools/send.js';
import { registerEditTools } from '../../src/tools/edit.js';
import { registerDeleteTools } from '../../src/tools/delete.js';
import type { ChatServiceClient, RawMessage } from '../../src/chatsvc.js';
import { ME, OTHER, fakeChatsvc, messagesFrom, rawConv, rawMsg } from './fake-chatsvc.js';

const T0 = 1_760_000_000_000;
const MIN = 60_000;
const GROUP = '19:group0001@thread.v2';
const CHANNEL = '19:chan0001@thread.tacv2';
const ME_OID = ME.replace('8:orgid:', '');
const GREG_OID = '00000000-0000-0000-0000-0000000000e5';
const GREG = `8:orgid:${GREG_OID}`;
const ONE_ON_ONE = `19:${ME_OID}_${GREG_OID}@unq.gbl.spaces`;
const FROM = (mri: string) => `https://teams.cloud.microsoft/api/chatsvc/amer/v1/users/ME/contacts/${mri}`;

const CONVS = [
  rawConv(GROUP, { topic: 'Project Falcon', at: T0 + 4 * MIN }),
  rawConv(CHANNEL, { topic: 'Design', at: T0 + 4 * MIN }),
  { ...rawConv(ONE_ON_ONE, { at: T0 }), lastMessage: { ...rawConv(ONE_ON_ONE).lastMessage, from: FROM(GREG), imdisplayname: 'King, Greg' } },
];

type Body = { content: string; clientmessageid: string; properties: Record<string, string> };

function fakeWith(overrides: Record<string, unknown> = {}) {
  const stored: RawMessage[] = [
    rawMsg(T0 + MIN, { text: 'question', sender: 'Bea Example' }),
    rawMsg(T0 + 4 * MIN, { text: 'mine', fromMe: true }),
  ];
  const sendMessage = vi.fn(async (conv: string, body: Body) => {
    stored.push({ ...rawMsg(T0 + 10 * MIN, { text: body.content, fromMe: true, conv }), clientmessageid: body.clientmessageid });
    return { id: String(T0 + 10 * MIN) };
  });
  const chatsvc = fakeChatsvc(CONVS, {
    meDisplayName: vi.fn().mockResolvedValue('Me Myself'),
    sendMessage,
    getMessages: vi.fn(async (id: string, o: Parameters<ChatServiceClient['getMessages']>[1]) => messagesFrom(stored)(id, o)),
    getMessage: vi.fn(async (_c: string, id: string) => stored.find((m) => m.id === id)),
    getThread: vi.fn().mockResolvedValue({ members: [{ id: ME }, { id: OTHER }, { id: GREG }] }),
    ...overrides,
  });
  return { chatsvc, sendMessage };
}

type Phase1 = { confirmToken?: string; preview?: Record<string, any> };

async function send(chatsvc: ChatServiceClient, args: Record<string, unknown>, confirm: (token: string) => Record<string, unknown>) {
  const h = await createTestHarness((server) => registerSendTools(server, { chatsvc }));
  try {
    const first = await h.callTool('teams_send_message', args);
    if (first.isError) return { first, error: (first.content?.[0] as { text?: string })?.text ?? '' };
    const one = parseToolResult<Phase1>(first);
    const second = await h.callTool('teams_send_message', confirm(one.confirmToken!));
    return {
      first,
      one,
      second,
      error: second.isError ? ((second.content?.[0] as { text?: string })?.text ?? '') : undefined,
      data: second.isError ? undefined : (parseToolResult(second) as Record<string, any>),
    };
  } finally {
    await h.close();
  }
}

const ENV_KEYS = ['MCP_CONFIRM_MODE', 'MCP_CONFIRM_TTL_SECONDS', 'MCP_CONFIRM_SECRET', 'TEAMS_LINK_PATTERNS', 'TEAMS_TIME_ZONE'] as const;
let saved: Record<string, string | undefined>;
beforeEach(() => {
  saved = Object.fromEntries(ENV_KEYS.map((k) => [k, process.env[k]]));
  for (const k of ENV_KEYS) delete process.env[k];
});
afterEach(() => {
  for (const k of ENV_KEYS) {
    if (saved[k] === undefined) delete process.env[k];
    else process.env[k] = saved[k];
  }
});

describe('token-only confirmation', () => {
  it('sends exactly the previewed draft when called with only the confirmToken', async () => {
    const { chatsvc, sendMessage } = fakeWith();
    const args = { conversation: GROUP, text: 'Recap\n\n**What we covered**\n\nstuff', format: 'markdown' };
    const r = await send(chatsvc, args, (t) => ({ confirmToken: t }));
    expect(r.one!.preview!.draft_id).toMatch(/^draft_[0-9a-f]{12}$/);
    expect(r.one!.preview!.confirm_note).toMatch(/ONLY confirmToken/);
    expect(r.one!.preview!.confirm_note).toMatch(/confirm: true does nothing/);
    expect(r.error).toBeUndefined();
    expect(r.data!.status).toBe('sent');
    expect(sendMessage).toHaveBeenCalledTimes(1);
    const body = sendMessage.mock.calls[0][1];
    expect(body.content).toBe(r.one!.preview!.html);
    expect(body.content).toBe('<p>Recap</p><p>&nbsp;</p><p><strong>What we covered</strong></p><p>stuff</p>');
  });

  it('still accepts the full repeat call', async () => {
    const { chatsvc, sendMessage } = fakeWith();
    const args = { conversation: GROUP, text: 'hello' };
    await send(chatsvc, args, (t) => ({ ...args, confirmToken: t }));
    expect(sendMessage).toHaveBeenCalledTimes(1);
  });

  it('refuses a token with no stored draft, and a token reused', async () => {
    const { chatsvc, sendMessage } = fakeWith();
    const unknown = await send(chatsvc, { conversation: GROUP, text: 'hi' }, () => ({ confirmToken: 'not-a-token' }));
    expect(unknown.error).toMatch(/No stored draft/);
    expect(sendMessage).not.toHaveBeenCalled();

    const used = fakeWith();
    const h = await createTestHarness((server) => registerSendTools(server, { chatsvc: used.chatsvc }));
    try {
      const one = parseToolResult<Phase1>(await h.callTool('teams_send_message', { conversation: GROUP, text: 'hi' }));
      expect((await h.callTool('teams_send_message', { confirmToken: one.confirmToken })).isError).toBeFalsy();
      const again = await h.callTool('teams_send_message', { confirmToken: one.confirmToken });
      expect(again.isError).toBe(true);
    } finally {
      await h.close();
    }
    expect(used.sendMessage).toHaveBeenCalledTimes(1);
  });

  it('refuses a confirm that passes a different text than the draft', async () => {
    const { chatsvc, sendMessage } = fakeWith();
    const r = await send(chatsvc, { conversation: GROUP, text: 'one' }, (t) => ({ conversation: GROUP, confirmToken: t }));
    expect(r.data?.status).toBe('sent');
    const other = await send(chatsvc, { conversation: GROUP, text: 'one' }, (t) => ({ conversation: 'notes', confirmToken: t }));
    expect(other.error).toMatch(/conversation differs/);
    expect(sendMessage).toHaveBeenCalledTimes(1);
  });

  it('works for teams_edit_message too', async () => {
    const mine = rawMsg(T0 + MIN, { text: '<p>old</p>', fromMe: true });
    const editMessage = vi.fn(async () => undefined);
    const chatsvc = fakeChatsvc(CONVS, {
      editMessage,
      getMessage: vi.fn(async () => mine),
    });
    const h = await createTestHarness((server) => registerEditTools(server, { chatsvc }));
    try {
      const one = parseToolResult<Phase1>(await h.callTool('teams_edit_message', { conversation: GROUP, message_id: mine.id, text: 'new' }));
      expect(one.preview!.draft_id).toMatch(/^draft_/);
      const r = await h.callTool('teams_edit_message', { confirmToken: one.confirmToken });
      expect(r.isError).toBeFalsy();
      expect(editMessage).toHaveBeenCalledTimes(1);
      expect((editMessage.mock.calls[0] as unknown as [string, string, Body])[2].content).toBe('<p>new</p>');
    } finally {
      await h.close();
    }
  });
});

describe('preview wording and formatting', () => {
  it('says plainly that nothing is sent yet and confirm:true does nothing, and describes it in the tool', async () => {
    const { chatsvc } = fakeWith();
    const h = await createTestHarness((server) => registerSendTools(server, { chatsvc }));
    try {
      const tool = (await h.listTools()).find((t) => t.name === 'teams_send_message')!;
      expect(tool.description).toMatch(/NEVER goes out on the first call/);
      expect(tool.description).toMatch(/confirm: true does\s+nothing/);
      expect(tool.description).toMatch(/ONLY \{ confirmToken \}/);
    } finally {
      await h.close();
    }
  });

  it('shows the final html, with a table from the table parameter', async () => {
    const { chatsvc, sendMessage } = fakeWith();
    const r = await send(
      chatsvc,
      { conversation: GROUP, table: { headers: ['K', 'V'], rows: [[{ text: 'A-1', href: 'https://j.example/A-1' }, 'x']] } },
      (t) => ({ confirmToken: t }),
    );
    const html = '<table><thead><tr><th>K</th><th>V</th></tr></thead><tbody><tr><td><a href="https://j.example/A-1">A-1</a></td><td>x</td></tr></tbody></table>';
    expect(r.one!.preview!.html).toBe(html);
    expect(sendMessage.mock.calls[0][1].content).toBe(html);
  });

  it('sends sanitised html for format "html"', async () => {
    const { chatsvc, sendMessage } = fakeWith();
    await send(
      chatsvc,
      { conversation: GROUP, format: 'html', text: '<p>a<script>x</script></p><table><tr><td colspan="2" style="color:red">c</td></tr></table>' },
      (t) => ({ confirmToken: t }),
    );
    expect(sendMessage.mock.calls[0][1].content).toBe('<p>a</p><table><tr><td colspan="2" style="color:red">c</td></tr></table>');
  });

  it('turns header spacing off with header_spacing: false', async () => {
    const { chatsvc } = fakeWith();
    const r = await send(chatsvc, { conversation: GROUP, format: 'markdown', header_spacing: false, text: 'a\n\n**H**' }, (t) => ({ confirmToken: t }));
    expect(r.one!.preview!.html).toBe('<p>a</p><p><strong>H</strong></p>');
  });

  it('auto-links ticket keys from TEAMS_LINK_PATTERNS in the preview and the send', async () => {
    process.env.TEAMS_LINK_PATTERNS = JSON.stringify([{ pattern: '(?:DATA|MSC)-[0-9]+', url: 'https://j.example/browse/$0' }]);
    const { chatsvc, sendMessage } = fakeWith();
    const r = await send(chatsvc, { conversation: GROUP, format: 'markdown', text: 'See DATA-3553 and `MSC-1`' }, (t) => ({ confirmToken: t }));
    const html = '<p>See <a href="https://j.example/browse/DATA-3553">DATA-3553</a> and <code>MSC-1</code></p>';
    expect(r.one!.preview!.html).toBe(html);
    expect(sendMessage.mock.calls[0][1].content).toBe(html);
  });
});

describe('send result', () => {
  it('returns time (UTC), time_local for tz, the conversation id and mentions_resolved', async () => {
    const { chatsvc } = fakeWith();
    const r = await send(
      chatsvc,
      { conversation: GROUP, text: 'hi @Bea', mentions: [{ name_in_text: 'Bea', person: 'Bea Example' }], tz: 'America/New_York' },
      (t) => ({ confirmToken: t, tz: 'America/New_York' }),
    );
    const d = r.data!.data ?? r.data!;
    expect(d.conversation_id).toBe(GROUP);
    expect(d.time).toBe(new Date(T0 + 10 * MIN).toISOString());
    expect(d.time_local).toMatch(/-0[45]:00$/);
    expect(d.mentions_resolved).toEqual([expect.objectContaining({ name_in_text: 'Bea', mri: OTHER, name: 'Bea Example', mention_type: 'person' })]);
  });

  it('uses TEAMS_TIME_ZONE when no tz is passed', async () => {
    process.env.TEAMS_TIME_ZONE = 'Europe/London';
    const { chatsvc } = fakeWith();
    const r = await send(chatsvc, { conversation: GROUP, text: 'hi' }, (t) => ({ confirmToken: t }));
    expect(r.data!.time_local).toMatch(/\+0[01]:00$/);
  });

  it('edit and delete results carry time, time_local and the conversation id', async () => {
    const mine = rawMsg(T0 + MIN, { text: '<p>old</p>', fromMe: true });
    let deleted = false;
    const chatsvc = fakeChatsvc(CONVS, {
      editMessage: vi.fn(async () => undefined),
      deleteMessage: vi.fn(async () => {
        deleted = true;
      }),
      getMessage: vi.fn(async () => (deleted ? { ...mine, content: '', properties: { deletetime: '1' } } : mine)),
    });
    const h = await createTestHarness((server) => {
      registerEditTools(server, { chatsvc });
      registerDeleteTools(server, { chatsvc });
    });
    try {
      for (const tool of ['teams_edit_message', 'teams_delete_message']) {
        const args = { conversation: GROUP, message_id: mine.id, tz: 'UTC', ...(tool === 'teams_edit_message' ? { text: 'new' } : {}) };
        const one = parseToolResult<Phase1>(await h.callTool(tool, args));
        const done = parseToolResult<Record<string, any>>(await h.callTool(tool, { ...args, confirmToken: one.confirmToken }));
        const d = done.data ?? done;
        expect(d.conversation_id, tool).toBe(GROUP);
        expect(d.time, tool).toMatch(/^\d{4}-\d\d-\d\dT.*Z$/);
        expect(d.time_local, tool).toMatch(/\+00:00$/);
      }
    } finally {
      await h.close();
    }
  });
});

describe('mentions: everyone, channel, all, yourself, members', () => {
  it('@everyone in a group chat is a Mention with the conversation id and displayName Everyone', async () => {
    const { chatsvc, sendMessage } = fakeWith();
    const r = await send(
      chatsvc,
      { conversation: GROUP, format: 'markdown', text: 'Hi @everyone, stand-up now', mentions: [{ name_in_text: 'everyone', person: 'everyone' }] },
      (t) => ({ confirmToken: t }),
    );
    expect(r.one!.preview!.mentions_summary).toBe('Mentions: "Everyone" (whole chat, 3 members)');
    const body = sendMessage.mock.calls[0][1];
    expect(body.content).toContain('>Everyone</span>');
    expect(JSON.parse(body.properties.mentions)).toEqual([
      expect.objectContaining({ mri: GROUP, displayName: 'Everyone', itemid: '0' }),
    ]);
    const d = r.data!;
    expect(d.mentions_resolved).toEqual([expect.objectContaining({ mri: GROUP, name: 'Everyone', mention_type: 'everyone', member_count: 3 })]);
  });

  it('"channel" mentions the channel posted to', async () => {
    const { chatsvc, sendMessage } = fakeWith();
    const r = await send(
      chatsvc,
      { conversation: CHANNEL, text: 'ping @channel', mentions: [{ name_in_text: 'channel', person: 'channel' }] },
      (t) => ({ confirmToken: t }),
    );
    expect(r.error).toBeUndefined();
    const props = JSON.parse(sendMessage.mock.calls[0][1].properties.mentions);
    expect(props[0]).toEqual(expect.objectContaining({ mri: CHANNEL }));
  });

  it('refuses "all" instead of mapping it to the sender, and the wrong kind of keyword', async () => {
    const { chatsvc, sendMessage } = fakeWith({
      getMessages: vi.fn().mockResolvedValue([{ ...rawMsg(T0, { text: 'x', fromMe: true }), imdisplayname: 'Chris Hall' }]),
    });
    const all = await send(chatsvc, { conversation: GROUP, text: 'hi @all', mentions: [{ name_in_text: 'all', person: 'all' }] }, (t) => ({ confirmToken: t }));
    expect(all.error).toMatch(/"all" is not a person/);
    const ev = await send(chatsvc, { conversation: CHANNEL, text: 'hi @everyone', mentions: [{ name_in_text: 'everyone', person: 'everyone' }] }, (t) => ({ confirmToken: t }));
    expect(ev.error).toMatch(/this is a channel/);
    const ch = await send(chatsvc, { conversation: GROUP, text: 'hi @channel', mentions: [{ name_in_text: 'channel', person: 'channel' }] }, (t) => ({ confirmToken: t }));
    expect(ch.error).toMatch(/only be mentioned when posting to a channel/);
    expect(sendMessage).not.toHaveBeenCalled();
  });

  it('warns in the preview when a mention is the user themself', async () => {
    const { chatsvc } = fakeWith();
    const r = await send(
      chatsvc,
      { conversation: GROUP, text: 'hi @Me', mentions: [{ name_in_text: 'Me', person: ME }] },
      (t) => ({ confirmToken: t }),
    );
    expect(r.one!.preview!.mention_notes).toEqual([expect.stringMatching(/is you/)]);
    expect(r.one!.preview!.mentions_summary).toMatch(/this is you/);
    expect((r.data!.mentions_resolved as { is_you?: boolean }[])[0].is_you).toBe(true);
  });

  it('resolves a chat member who has not posted, by name, through the member list', async () => {
    const { chatsvc, sendMessage } = fakeWith();
    const r = await send(
      chatsvc,
      { conversation: GROUP, text: 'hi @Greg', mentions: [{ name_in_text: 'Greg', person: 'Greg' }] },
      (t) => ({ confirmToken: t }),
    );
    expect(r.error).toBeUndefined();
    expect(r.one!.preview!.mentions_summary).not.toMatch(/not in this conversation/);
    expect(JSON.parse(sendMessage.mock.calls[0][1].properties.mentions)[0].mri).toBe(GREG);
  });

  it('still errors for a name that is neither a sender nor a named member', async () => {
    const { chatsvc } = fakeWith();
    const r = await send(chatsvc, { conversation: GROUP, text: 'hi @Zed', mentions: [{ name_in_text: 'Zed', person: 'Zed' }] }, (t) => ({ confirmToken: t }));
    expect(r.error).toMatch(/No recent sender or named member/);
  });
});
