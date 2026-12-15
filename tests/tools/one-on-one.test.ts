import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createTestHarness, parseToolResult } from '@chrischall/mcp-utils/test';
import { McpToolError, WriteOutcomeUnknownError } from '@chrischall/mcp-utils';
import { registerOneOnOneTools } from '../../src/tools/one-on-one.js';
import type { ChatServiceClient, RawConversation, RawMessage, RawThread } from '../../src/chatsvc.js';
import type { DirectoryPerson, SubstrateSearch } from '../../src/substrate.js';
import { ME, fakeChatsvc, rawConv, rawMsg } from './fake-chatsvc.js';

const TOOL = 'teams_create_chat';
const T0 = 1_760_000_000_000;
const oid = (mri: string) => mri.slice('8:orgid:'.length);
const FROM = (mri: string) => `https://teams.cloud.microsoft/api/chatsvc/amer/v1/users/ME/contacts/${mri}`;

/** Someone the user already has a 1:1 with; its id is NOT in sorted order, as a few live ones are not. */
const GREG = '8:orgid:00000000-0000-0000-0000-0000000000c3';
const GREG_CHAT = `19:${oid(GREG)}_${oid(ME)}@unq.gbl.spaces`;
/** Someone found only in the directory. */
const JOAN: DirectoryPerson = {
  mri: '8:orgid:00000000-0000-0000-0000-0000000000d4',
  name: 'Example, Joan',
  email: 'joan.example@example.test',
};
const JOAN_CHAT = `19:${oid(ME)}_${oid(JOAN.mri)}@unq.gbl.spaces`;

const CONVS: RawConversation[] = [
  { ...rawConv(GREG_CHAT, { at: T0 }), lastMessage: { ...rawConv(GREG_CHAT).lastMessage, from: FROM(GREG), imdisplayname: 'King, Greg' } },
];

const notFound = () => new McpToolError('Teams chat service returned HTTP 404.', { status: 404, kind: 'http' });
const rateLimited = () => new McpToolError('Teams chat service is rate-limiting requests (429).', { status: 429, kind: 'http' });
const unknownOutcome = () =>
  new WriteOutcomeUnknownError('Teams', 'POST', { cause: new McpToolError('Teams chat service returned HTTP 504.', { status: 504 }) });

type Sent = { clientmessageid: string; content: string; properties: { mentions: string } };

/** A chat service whose threads really appear when created and whose messages are stored. */
function fake(
  opts: {
    /** Threads that exist though the listing does not show them. */
    threads?: string[];
    /** Errors thrown by successive creates / sends, before they start working. */
    createErrors?: unknown[];
    sendErrors?: unknown[];
    /** A create that throws still makes the chat. */
    createLands?: boolean;
    getThread?: unknown;
  } = {},
) {
  const threads = new Set(opts.threads ?? []);
  const stored: RawMessage[] = [];
  const createErrors = [...(opts.createErrors ?? [])];
  const sendErrors = [...(opts.sendErrors ?? [])];
  const getThread = vi.fn(async (id: string): Promise<RawThread> => {
    if (!threads.has(id)) throw notFound();
    return { id, members: [ME, JOAN.mri].map((m) => ({ id: m, role: 'Admin' })) };
  });
  const createOneOnOneChat = vi.fn(async (_mri: string) => {
    const e = createErrors.shift();
    if (e === undefined || opts.createLands) threads.add(JOAN_CHAT);
    if (e !== undefined) throw e;
    return { id: JOAN_CHAT };
  });
  const sendMessage = vi.fn(async (conv: string, body: Sent) => {
    const e = sendErrors.shift();
    if (e !== undefined) throw e;
    stored.push({ ...rawMsg(T0 + 1000, { text: body.content, fromMe: true, conv }), clientmessageid: body.clientmessageid });
    return { id: String(T0 + 1000) };
  });
  const sleep = vi.fn(async () => {});
  const chatsvc = fakeChatsvc(CONVS, {
    getThread: opts.getThread ?? getThread,
    createOneOnOneChat,
    createGroupChat: vi.fn(),
    sendMessage,
    meDisplayName: vi.fn().mockResolvedValue('Me Myself'),
    getMessages: vi.fn(async () => stored),
  });
  return { chatsvc, getThread, createOneOnOneChat, sendMessage, sleep };
}

function directory(people: DirectoryPerson[] = [JOAN], fail?: unknown): SubstrateSearch {
  return {
    isConfigured: () => true,
    searchMessages: vi.fn(),
    suggestPeople: vi.fn(async () => {
      if (fail !== undefined) throw fail;
      return people;
    }),
  } as unknown as SubstrateSearch;
}

type Data = Record<string, any>; // eslint-disable-line @typescript-eslint/no-explicit-any

async function call(
  f: { chatsvc: ChatServiceClient; sleep: (ms: number) => Promise<void> },
  args: Record<string, unknown>,
  opts: { substrate?: SubstrateSearch; phaseTwo?: Record<string, unknown> | false } = {},
) {
  const h = await createTestHarness((server) =>
    registerOneOnOneTools(server, { chatsvc: f.chatsvc, substrate: opts.substrate ?? directory(), sleep: f.sleep }),
  );
  const text = (r: { content?: unknown[] }) => (r.content?.[0] as { text?: string })?.text ?? '';
  try {
    const first = await h.callTool(TOOL, args);
    if (first.isError) return { error: text(first) };
    const preview = parseToolResult<Data>(first);
    if (preview.confirmToken === undefined) return { data: preview };
    if (opts.phaseTwo === false) return { preview };
    const second = await h.callTool(TOOL, { ...args, ...opts.phaseTwo, confirmToken: preview.confirmToken });
    return second.isError ? { preview, error: text(second) } : { preview, data: parseToolResult<Data>(second) };
  } finally {
    await h.close();
  }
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

describe('teams_create_chat', () => {
  describe('no prior 1:1', () => {
    it('phase 1 previews the person, that the chat is new and the exact HTML, and writes nothing', async () => {
      const f = fake();
      const { preview } = await call(f, { person: JOAN.email, message: 'Hi **Joan**', format: 'markdown' }, { phaseTwo: false });
      const text = JSON.stringify(preview);
      expect(text).toContain(JOAN.mri);
      expect(text).toContain(JOAN.email);
      expect(text).toContain('Example, Joan');
      expect(preview?.preview.chat).toMatch(/new/i);
      expect(preview?.preview.first_message.rendered_html).toMatch(/<strong>Joan<\/strong>/);
      expect(f.createOneOnOneChat).not.toHaveBeenCalled();
      expect(f.sendMessage).not.toHaveBeenCalled();
    });

    it('phase 2 creates it, posts the message and finds it on reading back', async () => {
      const f = fake();
      const { data } = await call(f, { person: JOAN.email, message: 'Hi Joan' });
      expect(data).toMatchObject({
        status: 'created',
        created: true,
        conversation: { id: JOAN_CHAT, title: 'Example, Joan', kind: 'oneOnOne' },
        message: { status: 'sent', message_id: String(T0 + 1000), time: new Date(T0 + 1000).toISOString(), verified: true },
        verified: true,
      });
      expect(f.createOneOnOneChat).toHaveBeenCalledExactlyOnceWith(JOAN.mri);
      expect(f.sendMessage).toHaveBeenCalledTimes(1);
      expect(f.sendMessage.mock.calls[0][0]).toBe(JOAN_CHAT);
    });

    it('creates the chat only, sending nothing, without a message', async () => {
      const f = fake();
      const { data } = await call(f, { person: JOAN.mri });
      expect(data).toMatchObject({ status: 'created', created: true, verified: true });
      expect(data).not.toHaveProperty('message');
      expect(f.sendMessage).not.toHaveBeenCalled();
    });

    it('mentions the person by name, and refuses to mention anyone else', async () => {
      const f = fake();
      await call(f, { person: JOAN.email, message: 'Hi @Joan', mentions: [{ name_in_text: '@Joan', person: 'Joan Example' }] });
      expect(f.sendMessage.mock.calls[0][1].properties.mentions).toContain(JOAN.mri);
      const { error } = await call(fake(), { person: JOAN.email, message: 'Hi @Bob', mentions: [{ name_in_text: '@Bob', person: 'Bob' }] });
      expect(error).toContain('mention_no_member');
    });
  });

  describe('an existing 1:1', () => {
    it('reuses the listed chat whatever the order of its id, creating nothing', async () => {
      const f = fake();
      const { preview, data } = await call(f, { person: 'Greg King', message: 'Hello' });
      expect(preview?.preview.chat).toMatch(/existing/i);
      expect(data).toMatchObject({ status: 'sent', created: false, conversation: { id: GREG_CHAT, title: 'King, Greg' }, verified: true });
      expect(f.createOneOnOneChat).not.toHaveBeenCalled();
      expect(f.sendMessage.mock.calls[0][0]).toBe(GREG_CHAT);
    });

    it('reuses a chat the listing does not show', async () => {
      const f = fake({ threads: [JOAN_CHAT] });
      const { data } = await call(f, { person: JOAN.email, message: 'Hello' });
      expect(data).toMatchObject({ status: 'sent', created: false, conversation: { id: JOAN_CHAT } });
      expect(f.createOneOnOneChat).not.toHaveBeenCalled();
    });

    it('without a message returns it at once, asking for no confirmation', async () => {
      const f = fake();
      const { preview, data } = await call(f, { person: GREG });
      expect(preview).toBeUndefined();
      expect(data).toMatchObject({ status: 'exists', created: false, conversation: { id: GREG_CHAT, kind: 'oneOnOne' } });
    });

    it('does not take a failed lookup for "no chat"', async () => {
      const f = fake({ getThread: vi.fn().mockRejectedValue(new McpToolError('Teams chat service returned HTTP 503.', { status: 503 })) });
      const { error } = await call(f, { person: JOAN.email, message: 'Hello' });
      expect(error).toContain('503');
      expect(f.createOneOnOneChat).not.toHaveBeenCalled();
    });
  });

  describe('refusals, before any preview', () => {
    it('refuses an ambiguous name, listing the candidates', async () => {
      const f = fake();
      const two = [JOAN, { ...JOAN, mri: '8:orgid:00000000-0000-0000-0000-0000000000d5', email: 'joan2@example.test' }];
      const { error } = await call(f, { person: 'Joan Example', message: 'x' }, { substrate: directory(two) });
      expect(error).toContain('person_ambiguous');
      expect(error).toContain('joan2@example.test');
      expect(f.createOneOnOneChat).not.toHaveBeenCalled();
    });

    it('keeps the stable codes for an unknown person and an unavailable directory', async () => {
      expect((await call(fake(), { person: 'No One' }, { substrate: directory([]) })).error).toContain('person_not_found');
      expect((await call(fake(), { person: 'No One' }, { substrate: directory([], new Error('boom')) })).error).toContain('directory_unavailable');
    });

    it('takes the person from ids without the directory', async () => {
      const substrate = directory([], new Error('boom'));
      const { data } = await call(fake(), { person: 'Joan', ids: { Joan: oid(JOAN.mri) } }, { substrate });
      expect(data).toMatchObject({ status: 'created' });
      expect(substrate.suggestPeople).not.toHaveBeenCalled();
    });

    it.each([
      ['the signed-in user', ME.toUpperCase().replace('8:ORGID', '8:orgid'), 'person_is_self'],
      ['a bot', '28:abc', 'person_unsupported'],
      ['an account that is not an organisation one', '8:live:someone', 'person_unsupported'],
    ])('refuses %s', async (_what, person, code) => {
      const f = fake();
      expect((await call(f, { person, message: 'x' })).error).toContain(code);
      expect(f.getThread).not.toHaveBeenCalled();
      expect(f.createOneOnOneChat).not.toHaveBeenCalled();
    });

    it('refuses mentions or a format without a message', async () => {
      expect((await call(fake(), { person: GREG, format: 'markdown' })).error).toMatch(/no message was given/);
    });
  });

  it('refuses a confirmToken when the message changed', async () => {
    const f = fake();
    await call(f, { person: JOAN.email, message: 'one' }, { phaseTwo: { message: 'two' } });
    expect(f.createOneOnOneChat).not.toHaveBeenCalled();
    expect(f.sendMessage).not.toHaveBeenCalled();
  });

  describe('rate limits (429)', () => {
    it('backs off and retries the create and the send', async () => {
      const f = fake({ createErrors: [rateLimited()], sendErrors: [rateLimited(), rateLimited()] });
      const { data } = await call(f, { person: JOAN.email, message: 'Hi' });
      expect(data).toMatchObject({ status: 'created', message: { status: 'sent' } });
      expect(f.createOneOnOneChat).toHaveBeenCalledTimes(2);
      expect(f.sendMessage).toHaveBeenCalledTimes(3);
      const waits = (f.sleep.mock.calls as unknown as [number][]).map(([ms]) => ms);
      expect(waits).toHaveLength(3);
      expect(waits[2]).toBeGreaterThan(waits[1]);
    });

    it('gives up on the create saying nothing was created or sent', async () => {
      const f = fake({ createErrors: Array.from({ length: 10 }, rateLimited) });
      const { error } = await call(f, { person: JOAN.email, message: 'Hi' });
      expect(error).toContain('429');
      expect(error).toMatch(/not created.*no message was sent/i);
      expect(f.createOneOnOneChat).toHaveBeenCalledTimes(4);
      expect(f.sendMessage).not.toHaveBeenCalled();
    });

    it('reports the chat made but the message unsent, with a retry that reuses the chat', async () => {
      const f = fake({ sendErrors: Array.from({ length: 4 }, rateLimited) });
      const { data } = await call(f, { person: JOAN.email, message: 'Hi' });
      expect(data).toMatchObject({
        status: 'partial',
        created: true,
        conversation: { id: JOAN_CHAT },
        message: { status: 'failed' },
        verified: false,
        retry: { tool: TOOL, arguments: { person: JOAN.mri, message: 'Hi' } },
      });
      const again = await call(f, data?.retry.arguments);
      expect(again.data).toMatchObject({ status: 'sent', created: false });
      expect(f.createOneOnOneChat).toHaveBeenCalledTimes(1);
    });
  });

  describe('unconfirmed writes', () => {
    it('settles a lost create by looking the chat up, then sends', async () => {
      const f = fake({ createErrors: [unknownOutcome()], createLands: true });
      const { data } = await call(f, { person: JOAN.email, message: 'Hi' });
      expect(data).toMatchObject({ status: 'created', created: true, message: { status: 'sent' } });
      expect(data?.warning).toMatch(/did not confirm/);
      expect(f.createOneOnOneChat).toHaveBeenCalledTimes(1);
    });

    it('is "unknown", sending nothing, when the chat does not show either', async () => {
      const f = fake({ createErrors: [unknownOutcome()] });
      const { data } = await call(f, { person: JOAN.email, message: 'Hi' });
      expect(data).toMatchObject({ status: 'unknown', message: { status: 'not_sent' }, verified: false });
      expect(f.sendMessage).not.toHaveBeenCalled();
    });

    it('never resends a message Teams did not confirm', async () => {
      const f = fake({ sendErrors: [unknownOutcome()] });
      const { data } = await call(f, { person: 'Greg King', message: 'Hi' });
      expect(data).toMatchObject({ status: 'unknown', created: false, message: { status: 'unknown' } });
      expect(data).not.toHaveProperty('retry');
      expect(data?.warning).toMatch(/teams_list_messages/);
      expect(f.sendMessage).toHaveBeenCalledTimes(1);
    });
  });
});
