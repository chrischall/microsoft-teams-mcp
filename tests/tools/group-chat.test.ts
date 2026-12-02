import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createTestHarness, parseToolResult } from '@chrischall/mcp-utils/test';
import { McpToolError, WriteOutcomeUnknownError } from '@chrischall/mcp-utils';
import { registerGroupChatTools, resetPendingFirstMessages } from '../../src/tools/group-chat.js';
import { UNTRUSTED_CONTENT_NOTE } from '../../src/tools/untrusted.js';
import type { ChatServiceClient, RawConversation, RawMessage, RawThread } from '../../src/chatsvc.js';
import type { DirectoryPerson, SubstrateSearch } from '../../src/substrate.js';
import { ME, fakeChatsvc, rawConv, rawMsg } from './fake-chatsvc.js';

const T0 = 1_760_000_000_000;
const ME_OID = ME.slice('8:orgid:'.length);
const GROUP = '19:group0001@thread.v2';
const GREG_OID = '00000000-0000-0000-0000-0000000000c3';
const GREG = `8:orgid:${GREG_OID}`;
const SAM_OID = '00000000-0000-0000-0000-0000000000d4';
const SAM = `8:orgid:${SAM_OID}`;
const BEA = '8:orgid:00000000-0000-0000-0000-0000000000e5';
const ONE_ON_ONE = `19:${ME_OID}_${GREG_OID}@unq.gbl.spaces`;
const MEETING = '19:meeting_abc@thread.v2';
const CHANNEL = '19:chan0001@thread.tacv2';
const FROM = (mri: string) => `https://teams.cloud.microsoft/api/chatsvc/amer/v1/users/ME/contacts/${mri}`;
const ENC = encodeURIComponent(GROUP);

const CONVS: RawConversation[] = [
  rawConv(GROUP, { topic: 'Project Falcon', at: T0 + 4 * 60_000 }),
  { ...rawConv(ONE_ON_ONE, { at: T0 }), lastMessage: { ...rawConv(ONE_ON_ONE).lastMessage, from: FROM(GREG), imdisplayname: 'King, Greg' } },
  rawConv(MEETING, { topic: 'Weekly sync', at: T0 }),
  rawConv(CHANNEL, { topic: 'Releases', at: T0 }),
];

/**
 * A chat service whose GROUP thread really changes under setTopic / addMember
 * / removeMember — unless `ignore` is set (accepted, but not shown on reading back).
 */
function fakeWith(opts: { members?: string[]; topic?: string; ignore?: boolean; overrides?: Record<string, unknown> } = {}) {
  let topic = opts.topic ?? 'Project Falcon';
  let members = opts.members ?? [ME, BEA];
  const thread = (): RawThread => ({
    id: GROUP,
    properties: { topic },
    members: members.map((id) => ({ id, role: id === ME ? 'Admin' : 'User' })),
  });
  const getThread = vi.fn(async () => thread());
  const setTopic = vi.fn(async (_id: string, t: string) => {
    if (!opts.ignore) topic = t;
  });
  const addMember = vi.fn(async (_id: string, mri: string) => {
    if (!opts.ignore && !members.includes(mri)) members = [...members, mri];
  });
  const removeMember = vi.fn(async (_id: string, mri: string) => {
    if (!opts.ignore) members = members.filter((m) => m !== mri);
  });
  const getMessages = vi.fn(async (id: string) =>
    id === GROUP ? [{ ...rawMsg(T0, { sender: 'Bea Example' }), from: FROM(BEA) }] : [],
  );
  const chatsvc = fakeChatsvc(CONVS, { getThread, setTopic, addMember, removeMember, getMessages, ...opts.overrides });
  return { chatsvc, getThread, setTopic, addMember, removeMember };
}

const GARY: DirectoryPerson = {
  mri: '8:orgid:00000000-0000-0000-0000-0000000000b1',
  name: 'Solomon, Gary',
  email: 'gary.solomon@example.test',
  upn: 'gsolomon@example.test',
};

/** A directory that knows `people` (matched on any query word), or fails with `fail`. */
function fakeSubstrate(people: DirectoryPerson[] = [], fail?: unknown) {
  const suggestPeople = vi.fn(async (text: string): Promise<DirectoryPerson[]> => {
    if (fail !== undefined) throw fail;
    const words = text.toLowerCase().replace(/,/g, ' ').split(/\s+/).filter(Boolean);
    return people.filter((p) => words.some((w) => [p.name, p.email ?? '', p.upn ?? ''].some((f) => f.toLowerCase().includes(w))));
  });
  const substrate: SubstrateSearch = {
    isConfigured: () => true,
    searchMessages: vi.fn(),
    suggestPeople,
  };
  return { substrate, suggestPeople };
}

type PhaseOne = {
  confirmToken?: string;
  preview?: { method?: string; path?: string; willSend?: unknown } & Record<string, unknown>;
};

function errorText(result: { content?: unknown[] }): string {
  return (result.content?.[0] as { text?: string })?.text ?? '';
}

/** Phase 1 then (when it minted a token) phase 2 with it. */
async function confirmed(
  chatsvc: ChatServiceClient,
  tool: string,
  args: Record<string, unknown>,
  substrate: SubstrateSearch = fakeSubstrate().substrate,
) {
  const h = await createTestHarness((server) => registerGroupChatTools(server, { chatsvc, substrate }));
  try {
    const first = await h.callTool(tool, args);
    if (first.isError) return { first, second: first, preview: undefined, data: undefined };
    const preview = parseToolResult<PhaseOne>(first);
    if (preview.confirmToken === undefined) {
      return { first, second: first, preview, data: preview as Record<string, unknown> };
    }
    const second = await h.callTool(tool, { ...args, confirmToken: preview.confirmToken });
    return {
      first,
      second,
      preview,
      data: second.isError ? undefined : (parseToolResult(second) as Record<string, unknown>),
    };
  } finally {
    await h.close();
  }
}

async function phaseOne(
  chatsvc: ChatServiceClient,
  tool: string,
  args: Record<string, unknown>,
  substrate: SubstrateSearch = fakeSubstrate().substrate,
) {
  const h = await createTestHarness((server) => registerGroupChatTools(server, { chatsvc, substrate }));
  try {
    const first = await h.callTool(tool, args);
    return { first, preview: first.isError ? undefined : parseToolResult<PhaseOne>(first) };
  } finally {
    await h.close();
  }
}

function fenced(field: unknown): unknown {
  const f = field as Record<string, unknown> | undefined;
  expect(f?.untrusted_content).toBe(true);
  expect(f?.note).toBe(UNTRUSTED_CONTENT_NOTE);
  const { untrusted_content: _u, note: _n, ...rest } = f ?? {};
  return 'data' in rest && Object.keys(rest).length === 1 ? rest.data : rest;
}

function payload(data: Record<string, unknown> | undefined): Record<string, unknown> {
  expect(data?.untrusted_content).toBe(true);
  const { untrusted_content: _u, note: _n, ...rest } = data ?? {};
  return rest;
}

const unknownOutcome = (method: string) =>
  new WriteOutcomeUnknownError('Teams', method, {
    cause: new McpToolError('Teams chat service returned HTTP 504.', { status: 504 }),
  });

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

const NON_GROUPS = [
  ['a 1:1', ONE_ON_ONE, /1:1/],
  ['a meeting chat', MEETING, /meeting/],
  ['a channel', CHANNEL, /channel/],
  ['the self-chat', 'notes', /self-chat/],
] as const;

describe('teams_rename_chat', () => {
  it('phase 1 previews the current and new name and writes nothing', async () => {
    const { chatsvc, setTopic } = fakeWith();
    const { preview } = await phaseOne(chatsvc, 'teams_rename_chat', { conversation: GROUP, name: '  Falcon v2  ' });
    expect(preview?.confirmToken).toEqual(expect.any(String));
    expect(preview?.preview?.method).toBe('PUT');
    expect(preview?.preview?.path).toBe(`/threads/${ENC}/properties?name=topic`);
    expect(preview?.preview?.willSend).toEqual({ topic: 'Falcon v2' });
    expect(fenced(preview?.preview?.conversation)).toEqual({ id: GROUP, title: 'Project Falcon', kind: 'group' });
    expect(fenced(preview?.preview?.current_name)).toBe('Project Falcon');
    expect(preview?.preview?.new_name).toBe('Falcon v2');
    expect(setTopic).not.toHaveBeenCalled();
  });

  it('phase 2 sets the trimmed topic and verifies it by reading the chat back', async () => {
    const { chatsvc, setTopic } = fakeWith();
    const { data } = await confirmed(chatsvc, 'teams_rename_chat', { conversation: 'project falcon', name: ' Falcon v2 ' });
    expect(setTopic).toHaveBeenCalledTimes(1);
    expect(setTopic).toHaveBeenCalledWith(GROUP, 'Falcon v2');
    expect(payload(data)).toEqual({
      status: 'renamed',
      conversation: { id: GROUP, title: 'Project Falcon', kind: 'group' },
      previous_name: 'Project Falcon',
      name: 'Falcon v2',
      verified: true,
    });
  });

  it('writes nothing, and asks for no confirmation, when the chat already has that name', async () => {
    const { chatsvc, setTopic } = fakeWith();
    const { preview, data } = await confirmed(chatsvc, 'teams_rename_chat', { conversation: GROUP, name: 'Project Falcon' });
    expect(preview?.confirmToken).toBeUndefined();
    expect(payload(data)).toMatchObject({ status: 'unchanged', name: 'Project Falcon' });
    expect(setTopic).not.toHaveBeenCalled();
  });

  it('refuses an empty name', async () => {
    const { chatsvc, setTopic } = fakeWith();
    const { first } = await phaseOne(chatsvc, 'teams_rename_chat', { conversation: GROUP, name: '   ' });
    expect(first.isError).toBe(true);
    expect(setTopic).not.toHaveBeenCalled();
  });

  it.each(NON_GROUPS)('refuses %s', async (_label, conversation, why) => {
    const { chatsvc, getThread, setTopic } = fakeWith();
    const { first } = await phaseOne(chatsvc, 'teams_rename_chat', { conversation, name: 'x' });
    expect(first.isError).toBe(true);
    expect(errorText(first)).toMatch(why);
    expect(errorText(first)).toMatch(/group chat/);
    expect(getThread).not.toHaveBeenCalled();
    expect(setTopic).not.toHaveBeenCalled();
  });

  it('settles an unconfirmed write by the read-back: shown means renamed, with a warning', async () => {
    const { chatsvc, setTopic } = fakeWith();
    const real = setTopic.getMockImplementation()!;
    setTopic.mockImplementation(async (...args) => {
      await real(...args);
      throw unknownOutcome('PUT');
    });
    const { data } = await confirmed(chatsvc, 'teams_rename_chat', { conversation: GROUP, name: 'Falcon v2' });
    expect(payload(data)).toMatchObject({ status: 'renamed', verified: true, warning: expect.stringMatching(/did not confirm/) });
  });

  it('reports status "unknown" when an unconfirmed write does not show on reading back', async () => {
    const { chatsvc } = fakeWith({ overrides: { setTopic: vi.fn().mockRejectedValue(unknownOutcome('PUT')) } });
    const { second, data } = await confirmed(chatsvc, 'teams_rename_chat', { conversation: GROUP, name: 'Falcon v2' });
    expect(second.isError).toBeFalsy();
    expect(payload(data)).toMatchObject({ status: 'unknown', verified: false, warning: expect.stringMatching(/HTTP 504/) });
  });

  it('reports verified: false with a warning when Teams accepted it but the read-back shows the old name', async () => {
    const { chatsvc } = fakeWith({ ignore: true });
    const { data } = await confirmed(chatsvc, 'teams_rename_chat', { conversation: GROUP, name: 'Falcon v2' });
    expect(payload(data)).toMatchObject({ status: 'renamed', verified: false, warning: expect.any(String) });
  });

  it('still fails plainly on a 4xx refusal', async () => {
    const { chatsvc } = fakeWith({
      overrides: { setTopic: vi.fn().mockRejectedValue(new McpToolError('Teams chat service returned HTTP 403.', { status: 403 })) },
    });
    const { second } = await confirmed(chatsvc, 'teams_rename_chat', { conversation: GROUP, name: 'Falcon v2' });
    expect(second.isError).toBe(true);
  });
});

describe('teams_add_chat_members', () => {
  it('phase 1 resolves every person, previews who is added and who is already in, and writes nothing', async () => {
    const { chatsvc, addMember } = fakeWith();
    const { preview } = await phaseOne(chatsvc, 'teams_add_chat_members', {
      conversation: GROUP,
      people: ['Greg King', SAM_OID, 'bea'],
    });
    expect(preview?.confirmToken).toEqual(expect.any(String));
    expect(preview?.preview?.method).toBe('PUT');
    expect(preview?.preview?.path).toBe(`/threads/${ENC}/members`);
    expect(fenced(preview?.preview?.conversation)).toEqual({ id: GROUP, title: 'Project Falcon', kind: 'group' });
    expect(fenced(preview?.preview?.add)).toEqual([
      { person: 'Greg King', mri: GREG, name: 'King, Greg', source: 'chat' },
      { person: SAM_OID, mri: SAM, source: 'id' },
    ]);
    expect(fenced(preview?.preview?.already_members)).toEqual([{ person: 'bea', mri: BEA, name: 'Bea Example', source: 'chat' }]);
    expect(addMember).not.toHaveBeenCalled();
  });

  it('phase 2 adds each new person as a User, skips members, and verifies by reading the chat back', async () => {
    const { chatsvc, addMember } = fakeWith();
    const { data } = await confirmed(chatsvc, 'teams_add_chat_members', {
      conversation: GROUP,
      people: ['King, Greg', SAM, 'Bea Example'],
    });
    expect(addMember.mock.calls).toEqual([
      [GROUP, GREG, 'User'],
      [GROUP, SAM, 'User'],
    ]);
    expect(payload(data)).toEqual({
      status: 'done',
      conversation: { id: GROUP, title: 'Project Falcon', kind: 'group' },
      results: [
        { person: 'King, Greg', mri: GREG, name: 'King, Greg', source: 'chat', status: 'added', verified: true },
        { person: SAM, mri: SAM, source: 'id', status: 'added', verified: true },
        { person: 'Bea Example', mri: BEA, name: 'Bea Example', source: 'chat', status: 'already_member' },
      ],
    });
  });

  it('returns at once, with no confirmation, when everyone is already a member', async () => {
    const { chatsvc, addMember } = fakeWith();
    const { preview, data } = await confirmed(chatsvc, 'teams_add_chat_members', { conversation: GROUP, people: [BEA] });
    expect(preview?.confirmToken).toBeUndefined();
    expect(payload(data)).toMatchObject({
      status: 'unchanged',
      results: [{ person: BEA, mri: BEA, name: 'Bea Example', source: 'id', status: 'already_member' }],
    });
    expect(addMember).not.toHaveBeenCalled();
  });

  it('refuses the whole call when one name is ambiguous, before any preview', async () => {
    const { chatsvc, addMember } = fakeWith({
      overrides: {
        getMessages: vi.fn(async () => [
          { ...rawMsg(T0, { sender: 'Greg Kingsley' }), from: FROM('8:orgid:gk2') },
        ]),
      },
    });
    const { first } = await phaseOne(chatsvc, 'teams_add_chat_members', { conversation: GROUP, people: [SAM, 'greg'] });
    expect(first.isError).toBe(true);
    expect(errorText(first)).toContain('"King, Greg"');
    expect(errorText(first)).toContain('"Greg Kingsley"');
    expect(addMember).not.toHaveBeenCalled();
  });

  it('refuses an unknown name, asking for the MRI', async () => {
    const { chatsvc, addMember } = fakeWith();
    const { first } = await phaseOne(chatsvc, 'teams_add_chat_members', { conversation: GROUP, people: ['Zed Nobody'] });
    expect(first.isError).toBe(true);
    expect(errorText(first)).toMatch(/8:orgid:/);
    expect(addMember).not.toHaveBeenCalled();
  });

  it('falls back to the directory for a name not in your chats, previewing the source and email', async () => {
    const { chatsvc, addMember } = fakeWith();
    const { substrate, suggestPeople } = fakeSubstrate([GARY]);
    const { preview } = await phaseOne(
      chatsvc,
      'teams_add_chat_members',
      { conversation: GROUP, people: ['Gary Solomon', 'Greg King'] },
      substrate,
    );
    expect(fenced(preview?.preview?.add)).toEqual([
      { person: 'Gary Solomon', mri: GARY.mri, name: 'Solomon, Gary', source: 'directory', email: GARY.email },
      { person: 'Greg King', mri: GREG, name: 'King, Greg', source: 'chat' },
    ]);
    expect(suggestPeople).toHaveBeenCalledTimes(1);
    expect(addMember).not.toHaveBeenCalled();
  });

  it('adds someone named by email address, found in the directory', async () => {
    const { chatsvc, addMember } = fakeWith();
    const { data } = await confirmed(
      chatsvc,
      'teams_add_chat_members',
      { conversation: GROUP, people: ['GSolomon@example.test'] },
      fakeSubstrate([GARY]).substrate,
    );
    expect(addMember.mock.calls).toEqual([[GROUP, GARY.mri, 'User']]);
    expect(payload(data).results).toEqual([
      {
        person: 'GSolomon@example.test',
        mri: GARY.mri,
        name: 'Solomon, Gary',
        source: 'directory',
        email: GARY.email,
        status: 'added',
        verified: true,
      },
    ]);
  });

  it('never asks the directory when everyone is found in your chats or by MRI', async () => {
    const { chatsvc } = fakeWith();
    const { substrate, suggestPeople } = fakeSubstrate([GARY]);
    await phaseOne(chatsvc, 'teams_add_chat_members', { conversation: GROUP, people: ['Greg King', SAM] }, substrate);
    expect(suggestPeople).not.toHaveBeenCalled();
  });

  it('refuses, keeping the remedy, when the directory cannot be searched', async () => {
    const { chatsvc, addMember } = fakeWith();
    const fail = new Error('could not capture a Substrate search token from the browser (timed out)');
    const { first } = await phaseOne(
      chatsvc,
      'teams_add_chat_members',
      { conversation: GROUP, people: ['Gary Solomon'] },
      fakeSubstrate([], fail).substrate,
    );
    expect(first.isError).toBe(true);
    expect(errorText(first)).toMatch(/directory could not be searched/);
    expect(errorText(first)).toMatch(/timed out/);
    expect(errorText(first)).toMatch(/search box/);
    expect(addMember).not.toHaveBeenCalled();
  });

  it.each(NON_GROUPS)('refuses %s', async (_label, conversation, why) => {
    const { chatsvc, addMember } = fakeWith();
    const { first } = await phaseOne(chatsvc, 'teams_add_chat_members', { conversation, people: [SAM] });
    expect(first.isError).toBe(true);
    expect(errorText(first)).toMatch(why);
    expect(addMember).not.toHaveBeenCalled();
  });

  it('settles unconfirmed adds by the read-back: shown is added, not shown is unknown', async () => {
    const { chatsvc, addMember } = fakeWith();
    const real = addMember.getMockImplementation()!;
    addMember.mockImplementation(async (id: string, mri: string) => {
      if (mri === GREG) await real(id, mri);
      throw unknownOutcome('PUT');
    });
    const { data } = await confirmed(chatsvc, 'teams_add_chat_members', { conversation: GROUP, people: [GREG, SAM] });
    const p = payload(data);
    expect(p.results).toEqual([
      { person: GREG, mri: GREG, name: 'King, Greg', source: 'id', status: 'added', verified: true },
      { person: SAM, mri: SAM, source: 'id', status: 'unknown', verified: false },
    ]);
    expect(p.warning).toMatch(/check the chat/i);
  });

  it('reports a refused add as failed with its error and still adds the rest', async () => {
    const { chatsvc, addMember } = fakeWith();
    const real = addMember.getMockImplementation()!;
    addMember.mockImplementation(async (id: string, mri: string) => {
      if (mri === GREG) throw new McpToolError('Teams chat service returned HTTP 403.', { status: 403 });
      await real(id, mri);
    });
    const { data } = await confirmed(chatsvc, 'teams_add_chat_members', { conversation: GROUP, people: [GREG, SAM] });
    expect(payload(data).results).toEqual([
      { person: GREG, mri: GREG, name: 'King, Greg', source: 'id', status: 'failed', error: 'Teams chat service returned HTTP 403.' },
      { person: SAM, mri: SAM, source: 'id', status: 'added', verified: true },
    ]);
  });

  it('refuses more than 20 people or none', async () => {
    const { chatsvc } = fakeWith();
    expect((await phaseOne(chatsvc, 'teams_add_chat_members', { conversation: GROUP, people: [] })).first.isError).toBe(true);
    const many = Array.from({ length: 21 }, (_, i) => `8:orgid:p${i}`);
    expect((await phaseOne(chatsvc, 'teams_add_chat_members', { conversation: GROUP, people: many })).first.isError).toBe(true);
  });
});

describe('teams_remove_chat_members', () => {
  it('phase 1 previews who is removed and writes nothing', async () => {
    const { chatsvc, removeMember } = fakeWith({ members: [ME, BEA, GREG] });
    const { preview } = await phaseOne(chatsvc, 'teams_remove_chat_members', { conversation: GROUP, people: ['Example, Bea'] });
    expect(preview?.confirmToken).toEqual(expect.any(String));
    expect(preview?.preview?.method).toBe('DELETE');
    expect(preview?.preview?.path).toBe(`/threads/${ENC}/members`);
    expect(fenced(preview?.preview?.remove)).toEqual([{ person: 'Example, Bea', mri: BEA, name: 'Bea Example', source: 'chat' }]);
    expect(removeMember).not.toHaveBeenCalled();
  });

  it('phase 2 removes each member, skips non-members, and verifies by reading the chat back', async () => {
    const { chatsvc, removeMember } = fakeWith({ members: [ME, BEA, GREG] });
    const { data } = await confirmed(chatsvc, 'teams_remove_chat_members', {
      conversation: GROUP,
      people: ['Example, Bea', 'greg king', SAM],
    });
    expect(removeMember.mock.calls).toEqual([
      [GROUP, BEA],
      [GROUP, GREG],
    ]);
    expect(payload(data)).toEqual({
      status: 'done',
      conversation: { id: GROUP, title: 'Project Falcon', kind: 'group' },
      results: [
        { person: 'Example, Bea', mri: BEA, name: 'Bea Example', source: 'chat', status: 'removed', verified: true },
        { person: 'greg king', mri: GREG, name: 'King, Greg', source: 'chat', status: 'removed', verified: true },
        { person: SAM, mri: SAM, source: 'id', status: 'not_member' },
      ],
    });
  });

  it('previews a directory hit with its source and email', async () => {
    const { chatsvc } = fakeWith({ members: [ME, BEA, GARY.mri] });
    const { preview } = await phaseOne(
      chatsvc,
      'teams_remove_chat_members',
      { conversation: GROUP, people: ['gary.solomon@example.test'] },
      fakeSubstrate([GARY]).substrate,
    );
    expect(fenced(preview?.preview?.remove)).toEqual([
      { person: 'gary.solomon@example.test', mri: GARY.mri, name: 'Solomon, Gary', source: 'directory', email: GARY.email },
    ]);
  });

  it('returns at once, with no confirmation, when no one named is a member', async () => {
    const { chatsvc, removeMember } = fakeWith();
    const { preview, data } = await confirmed(chatsvc, 'teams_remove_chat_members', { conversation: GROUP, people: [SAM] });
    expect(preview?.confirmToken).toBeUndefined();
    expect(payload(data)).toMatchObject({ status: 'unchanged', results: [{ mri: SAM, status: 'not_member' }] });
    expect(removeMember).not.toHaveBeenCalled();
  });

  it('refuses to remove the signed-in user, pointing at leaving the chat in Teams', async () => {
    const { chatsvc, removeMember } = fakeWith();
    const { first } = await phaseOne(chatsvc, 'teams_remove_chat_members', { conversation: GROUP, people: [BEA, ME_OID] });
    expect(first.isError).toBe(true);
    expect(errorText(first)).toMatch(/leave/i);
    expect(removeMember).not.toHaveBeenCalled();
  });

  it.each(NON_GROUPS)('refuses %s', async (_label, conversation, why) => {
    const { chatsvc, removeMember } = fakeWith();
    const { first } = await phaseOne(chatsvc, 'teams_remove_chat_members', { conversation, people: [BEA] });
    expect(first.isError).toBe(true);
    expect(errorText(first)).toMatch(why);
    expect(removeMember).not.toHaveBeenCalled();
  });

  it('reports an unconfirmed remove the read-back still shows as unknown', async () => {
    const { chatsvc } = fakeWith({ overrides: { removeMember: vi.fn().mockRejectedValue(unknownOutcome('DELETE')) } });
    const { data } = await confirmed(chatsvc, 'teams_remove_chat_members', { conversation: GROUP, people: [BEA] });
    const p = payload(data);
    expect(p.results).toEqual([{ person: BEA, mri: BEA, name: 'Bea Example', source: 'id', status: 'unknown', verified: false }]);
    expect(p.warning).toMatch(/HTTP 504/);
  });

  it('reports verified: null with a warning when the read-back fails', async () => {
    // Reads before the write succeed; the read-back after it fails.
    const { chatsvc, getThread, removeMember } = fakeWith();
    getThread.mockImplementation(async () => {
      if (removeMember.mock.calls.length > 0) throw new Error('boom');
      return { id: GROUP, properties: { topic: 'Project Falcon' }, members: [{ id: ME }, { id: BEA }] };
    });
    const { data } = await confirmed(chatsvc, 'teams_remove_chat_members', { conversation: GROUP, people: [BEA] });
    const p = payload(data);
    expect(p.results).toEqual([{ person: BEA, mri: BEA, name: 'Bea Example', source: 'id', status: 'removed', verified: null }]);
    expect(p.warning).toMatch(/reading the chat back failed/);
  });
});

describe('teams_create_group_chat', () => {
  const NEW = '19:new0001@thread.v2';

  /**
   * A chat service where createGroupChat really makes a thread (the user first,
   * everyone Admin) that getThread then shows — unless `drop` leaves someone out
   * or `topicShown` overrides the topic Teams shows.
   */
  function fakeCreate(opts: { drop?: string; topicShown?: string; overrides?: Record<string, unknown> } = {}) {
    let made: RawThread | undefined;
    const createGroupChat = vi.fn(async (mris: string[], topic?: string) => {
      const members = [ME, ...mris].filter((m) => m !== opts.drop).map((id) => ({ id, role: 'Admin' }));
      const shownTopic = opts.topicShown ?? topic;
      made = { id: NEW, properties: { threadType: 'chat', ...(shownTopic !== undefined ? { topic: shownTopic } : {}) }, members };
      return { id: NEW };
    });
    const getThread = vi.fn(async (id: string) => {
      if (id === NEW && made) return made;
      throw new McpToolError('Teams chat service returned HTTP 404.', { status: 404 });
    });
    const getMessages = vi.fn(async (_id: string) => []);
    const chatsvc = fakeChatsvc(CONVS, { createGroupChat, getThread, getMessages, ...opts.overrides });
    return { chatsvc, createGroupChat, getThread, getMessages };
  }

  it('phase 1 resolves every person, previews the topic and members, binds POST /threads, and creates nothing', async () => {
    const { chatsvc, createGroupChat } = fakeCreate();
    const { substrate } = fakeSubstrate([GARY]);
    const { preview } = await phaseOne(
      chatsvc,
      'teams_create_group_chat',
      { people: ['Greg King', SAM_OID, 'gary.solomon@example.test'], topic: '  Project Osprey  ' },
      substrate,
    );
    expect(preview?.confirmToken).toEqual(expect.any(String));
    expect(preview?.preview?.method).toBe('POST');
    expect(preview?.preview?.path).toBe('/threads');
    expect(preview?.preview?.willSend).toEqual({ members: [ME, GREG, SAM, GARY.mri], topic: 'Project Osprey' });
    expect(preview?.preview?.topic).toBe('Project Osprey');
    expect(fenced(preview?.preview?.members)).toEqual([
      { person: 'Greg King', mri: GREG, name: 'King, Greg', source: 'chat' },
      { person: SAM_OID, mri: SAM, source: 'id' },
      { person: 'gary.solomon@example.test', mri: GARY.mri, name: 'Solomon, Gary', source: 'directory', email: GARY.email },
    ]);
    expect(String(preview?.preview?.note)).toMatch(/cannot be deleted/i);
    expect(JSON.stringify(preview)).toMatch(/Project Osprey/);
    expect(JSON.stringify(preview)).toMatch(/3 other people/);
    expect(createGroupChat).not.toHaveBeenCalled();
  });

  it('phase 2 creates the chat, reads it back, and reports it verified', async () => {
    const { chatsvc, createGroupChat, getThread } = fakeCreate();
    const { data } = await confirmed(chatsvc, 'teams_create_group_chat', { people: ['greg king', SAM], topic: 'Project Osprey' });
    expect(createGroupChat.mock.calls).toEqual([[[GREG, SAM], 'Project Osprey']]);
    expect(getThread).toHaveBeenCalledWith(NEW);
    expect(payload(data)).toEqual({
      status: 'created',
      conversation: { id: NEW, title: 'Project Osprey', kind: 'group' },
      topic: 'Project Osprey',
      members: [
        { person: 'greg king', mri: GREG, name: 'King, Greg', source: 'chat' },
        { person: SAM, mri: SAM, source: 'id' },
      ],
      verified: true,
    });
  });

  it('creates an untitled chat when the topic is missing or blank', async () => {
    const { chatsvc, createGroupChat } = fakeCreate();
    const { preview, data } = await confirmed(chatsvc, 'teams_create_group_chat', { people: [GREG, SAM], topic: '   ' });
    expect(preview?.preview?.willSend).toEqual({ members: [ME, GREG, SAM] });
    expect(createGroupChat.mock.calls).toEqual([[[GREG, SAM], undefined]]);
    const p = payload(data);
    expect(p.conversation).toEqual({ id: NEW, title: '(untitled group chat)', kind: 'group' });
    expect(p).not.toHaveProperty('topic');
    expect(p.verified).toBe(true);
  });

  it('drops the signed-in user and duplicates (by MRI, ignoring case) before counting', async () => {
    const { chatsvc, createGroupChat } = fakeCreate();
    await confirmed(chatsvc, 'teams_create_group_chat', { people: [ME_OID, GREG, 'King, Greg', SAM.toUpperCase(), SAM] });
    expect(createGroupChat.mock.calls).toEqual([[[GREG, SAM.toUpperCase()], undefined]]);
  });

  it.each([
    ['one other person and yourself', [GREG, ME]],
    ['the same person twice', [GREG, 'Greg King']],
  ])('refuses %s: that would be a 1:1, which this tool does not create', async (_label, people) => {
    const { chatsvc, createGroupChat } = fakeCreate();
    const { first } = await phaseOne(chatsvc, 'teams_create_group_chat', { people });
    expect(first.isError).toBe(true);
    expect(errorText(first)).toMatch(/two other people/i);
    expect(errorText(first)).toMatch(/1:1/);
    expect(createGroupChat).not.toHaveBeenCalled();
  });

  it('refuses fewer than 2 or more than 20 people at the schema', async () => {
    const { chatsvc } = fakeCreate();
    expect((await phaseOne(chatsvc, 'teams_create_group_chat', { people: [GREG] })).first.isError).toBe(true);
    const many = Array.from({ length: 21 }, (_, i) => `8:orgid:p${i}`);
    expect((await phaseOne(chatsvc, 'teams_create_group_chat', { people: many })).first.isError).toBe(true);
  });

  it('refuses the whole call when a name is unknown, before any preview', async () => {
    const { chatsvc, createGroupChat } = fakeCreate();
    const { first } = await phaseOne(chatsvc, 'teams_create_group_chat', { people: [GREG, 'Zed Nobody'] });
    expect(first.isError).toBe(true);
    expect(errorText(first)).toMatch(/Zed Nobody/);
    expect(createGroupChat).not.toHaveBeenCalled();
  });

  it('takes people from the caller-supplied ids when the directory cannot be searched, never asking it', async () => {
    const { chatsvc } = fakeCreate();
    const { substrate, suggestPeople } = fakeSubstrate([], new Error('could not capture a Substrate search token from the browser (timed out)'));
    const { preview } = await phaseOne(
      chatsvc,
      'teams_create_group_chat',
      { people: ['Greg King', 'gary.solomon@example.test'], ids: { 'gary.solomon@example.test': GARY.mri } },
      substrate,
    );
    expect(fenced(preview?.preview?.members)).toEqual([
      { person: 'Greg King', mri: GREG, name: 'King, Greg', source: 'chat' },
      { person: 'gary.solomon@example.test', mri: GARY.mri, source: 'caller' },
    ]);
    expect(suggestPeople).not.toHaveBeenCalled();
  });

  it('lists who resolved when someone does not, with a stable error code', async () => {
    const { chatsvc, createGroupChat } = fakeCreate();
    const { substrate } = fakeSubstrate([], new Error('could not capture a Substrate search token from the browser (timed out)'));
    const { first } = await phaseOne(chatsvc, 'teams_create_group_chat', { people: ['Greg King', SAM, 'zed@example.test'] }, substrate);
    expect(first.isError).toBe(true);
    expect(errorText(first)).toMatch(/Resolved: .*King, Greg.*00000000-0000-0000-0000-0000000000d4/s);
    expect(errorText(first)).toMatch(/error code: directory_unavailable/);
    expect(createGroupChat).not.toHaveBeenCalled();
  });

  it('matches names among your 1:1s only — no chat is read for senders', async () => {
    const { chatsvc, getMessages } = fakeCreate();
    const { substrate, suggestPeople } = fakeSubstrate([GARY]);
    const { preview } = await phaseOne(chatsvc, 'teams_create_group_chat', { people: ['Greg King', 'Gary Solomon'] }, substrate);
    expect(fenced(preview?.preview?.members)).toEqual([
      { person: 'Greg King', mri: GREG, name: 'King, Greg', source: 'chat' },
      { person: 'Gary Solomon', mri: GARY.mri, name: 'Solomon, Gary', source: 'directory', email: GARY.email },
    ]);
    expect(suggestPeople).toHaveBeenCalledTimes(1);
    for (const [id] of getMessages.mock.calls) expect(id).toBe(ONE_ON_ONE);
  });

  it('reports verified: false with a warning when the read-back is missing someone', async () => {
    const { chatsvc } = fakeCreate({ drop: SAM });
    const { data } = await confirmed(chatsvc, 'teams_create_group_chat', { people: [GREG, SAM] });
    expect(payload(data)).toMatchObject({ status: 'created', verified: false, warning: expect.stringMatching(new RegExp(SAM)) });
  });

  it('reports verified: false when the read-back shows another topic', async () => {
    const { chatsvc } = fakeCreate({ topicShown: 'Something else' });
    const { data } = await confirmed(chatsvc, 'teams_create_group_chat', { people: [GREG, SAM], topic: 'Project Osprey' });
    expect(payload(data)).toMatchObject({ status: 'created', verified: false, warning: expect.stringMatching(/topic/) });
  });

  it('reports verified: null with a warning when the read-back fails', async () => {
    const { chatsvc } = fakeCreate({ overrides: { getThread: vi.fn().mockRejectedValue(new Error('boom')) } });
    const { data } = await confirmed(chatsvc, 'teams_create_group_chat', { people: [GREG, SAM] });
    expect(payload(data)).toMatchObject({
      status: 'created',
      conversation: { id: NEW },
      verified: null,
      warning: expect.stringMatching(/reading the chat back failed/),
    });
  });

  it('reports status "unknown" — and warns not to retry blindly — when Teams did not confirm the create', async () => {
    const { chatsvc, getThread } = fakeCreate({ overrides: { createGroupChat: vi.fn().mockRejectedValue(unknownOutcome('POST')) } });
    const { second, data } = await confirmed(chatsvc, 'teams_create_group_chat', { people: [GREG, SAM], topic: 'Project Osprey' });
    expect(second.isError).toBeFalsy();
    const p = payload(data);
    expect(p).toMatchObject({ status: 'unknown', topic: 'Project Osprey' });
    expect(p.members).toEqual([
      { person: GREG, mri: GREG, name: 'King, Greg', source: 'id' },
      { person: SAM, mri: SAM, source: 'id' },
    ]);
    expect(p).not.toHaveProperty('conversation');
    expect(p.warning).toMatch(/HTTP 504/);
    expect(p.warning).toMatch(/teams_list_conversations/);
    expect(p.warning).toMatch(/second chat/);
    expect(getThread).not.toHaveBeenCalled();
  });

  it('fails plainly on a refusal (or a success with no id)', async () => {
    const { chatsvc } = fakeCreate({
      overrides: { createGroupChat: vi.fn().mockRejectedValue(new McpToolError('Teams chat service returned HTTP 403.', { status: 403 })) },
    });
    const { second } = await confirmed(chatsvc, 'teams_create_group_chat', { people: [GREG, SAM] });
    expect(second.isError).toBe(true);
    expect(errorText(second)).toMatch(/403/);
  });

  describe('with a first message (one action)', () => {
    type Sent = { clientmessageid: string; content: string; properties: { mentions: string } };

    /** fakeCreate, plus a chat service that stores what is posted so the read-back finds it — unless `failSend`. */
    function fakeSend(opts: { failSend?: unknown; createFails?: unknown } = {}) {
      const stored: RawMessage[] = [];
      const sendMessage = vi.fn(async (conv: string, body: Sent) => {
        if (opts.failSend !== undefined) throw opts.failSend;
        stored.push({ ...rawMsg(T0 + 600_000, { text: body.content, fromMe: true, conv }), clientmessageid: body.clientmessageid });
        return { id: String(T0 + 600_000) };
      });
      const f = fakeCreate({
        overrides: {
          sendMessage,
          meDisplayName: vi.fn().mockResolvedValue('Me Myself'),
          getMessages: vi.fn(async (id: string) => (id === NEW ? stored : [])),
          ...(opts.createFails !== undefined ? { createGroupChat: vi.fn().mockRejectedValue(opts.createFails) } : {}),
        },
      });
      return { ...f, sendMessage };
    }

    const ARGS = {
      people: ['Greg King', SAM],
      topic: 'Project Osprey',
      message: 'Hi @Greg, welcome to **Osprey**',
      format: 'markdown',
      mentions: [{ name_in_text: '@Greg', person: 'Greg King' }],
    };

    beforeEach(() => resetPendingFirstMessages());

    it('phase 1 previews members, topic and the exact rendered message, binding all three, and does nothing', async () => {
      const { chatsvc, createGroupChat, sendMessage } = fakeSend();
      const { preview } = await phaseOne(chatsvc, 'teams_create_group_chat', ARGS);
      expect(preview?.confirmToken).toEqual(expect.any(String));
      const willSend = preview?.preview?.willSend as Record<string, unknown>;
      expect(willSend.members).toEqual([ME, GREG, SAM]);
      expect(willSend.topic).toBe('Project Osprey');
      const first = willSend.first_message as { content: string; mentions: string };
      expect(first.content).toContain('<strong>Osprey</strong>');
      expect(first.content).toContain('itemtype="http://schema.skype.com/Mention"');
      expect(JSON.parse(first.mentions)).toEqual([expect.objectContaining({ mri: GREG })]);
      const msg = preview?.preview?.first_message as Record<string, unknown>;
      expect(msg.text).toBe(ARGS.message);
      expect(msg.format).toBe('markdown');
      expect(msg.rendered_html).toBe(first.content);
      expect(fenced(msg.mentions)).toEqual([{ name_in_text: '@Greg', person: 'Greg King', name: 'King, Greg', mri: GREG }]);
      expect(fenced(preview?.preview?.members)).toEqual([
        { person: 'Greg King', mri: GREG, name: 'King, Greg', source: 'chat' },
        { person: SAM, mri: SAM, source: 'id' },
      ]);
      expect(createGroupChat).not.toHaveBeenCalled();
      expect(sendMessage).not.toHaveBeenCalled();
    });

    it('flags an @name in the first message that no mention covers, and summarises the mentions, without blocking', async () => {
      const { chatsvc, createGroupChat } = fakeSend();
      const { preview } = await phaseOne(chatsvc, 'teams_create_group_chat', {
        ...ARGS,
        message: 'Hi @Greg and @Platform team, welcome',
      });
      expect(preview?.confirmToken).toEqual(expect.any(String));
      const msg = preview?.preview?.first_message as Record<string, unknown>;
      expect(msg.unmatched_mentions).toEqual(['@Platform']);
      expect(msg.mention_warning).toMatch(/@Platform is written as plain text/);
      expect(msg.mentions_summary).toBe('Mentions: "King, Greg"');
      // The warning sits above the text in the preview.
      expect(Object.keys(msg).indexOf('unmatched_mentions')).toBeLessThan(Object.keys(msg).indexOf('text'));
      expect(String(preview?.preview?.action ?? '')).toMatch(/not a mention/);
      expect(createGroupChat).not.toHaveBeenCalled();
    });

    it('adds no mention warning when every @name is a mention', async () => {
      const { chatsvc } = fakeSend();
      const { preview } = await phaseOne(chatsvc, 'teams_create_group_chat', ARGS);
      const msg = preview?.preview?.first_message as Record<string, unknown>;
      expect(msg.unmatched_mentions).toBeUndefined();
      expect(msg.mention_warning).toBeUndefined();
      expect(msg.mentions_summary).toBe('Mentions: "King, Greg"');
    });

    it('phase 2 creates the chat, then posts to the RETURNED id, and verifies each step', async () => {
      const { chatsvc, createGroupChat, sendMessage } = fakeSend();
      const { data } = await confirmed(chatsvc, 'teams_create_group_chat', ARGS);
      expect(createGroupChat).toHaveBeenCalledTimes(1);
      expect(sendMessage).toHaveBeenCalledTimes(1);
      expect(sendMessage.mock.calls[0]?.[0]).toBe(NEW);
      expect(JSON.parse(sendMessage.mock.calls[0]![1].properties.mentions)).toEqual([expect.objectContaining({ mri: GREG })]);
      expect(payload(data)).toMatchObject({
        status: 'created',
        conversation: { id: NEW, title: 'Project Osprey', kind: 'group' },
        verified: true,
        message: { status: 'sent', message_id: String(T0 + 600_000), verified: true },
      });
    });

    it('a changed message, topic or member invalidates the confirmToken, and nothing is created', async () => {
      for (const change of [{ message: 'Hi @Greg, something else' }, { topic: 'Project Heron' }, { people: ['Greg King', BEA] }]) {
        const { chatsvc, createGroupChat, sendMessage } = fakeSend();
        const h = await createTestHarness((server) => registerGroupChatTools(server, { chatsvc, substrate: fakeSubstrate().substrate }));
        try {
          const first = parseToolResult<PhaseOne>(await h.callTool('teams_create_group_chat', ARGS));
          const second = await h.callTool('teams_create_group_chat', { ...ARGS, ...change, confirmToken: first.confirmToken });
          const body = second.isError ? undefined : parseToolResult<PhaseOne>(second);
          // Refused outright, or treated as a new phase 1 with a fresh token — never acted on.
          expect(second.isError || (body?.confirmToken !== undefined && body.confirmToken !== first.confirmToken)).toBe(true);
          expect(createGroupChat).not.toHaveBeenCalled();
          expect(sendMessage).not.toHaveBeenCalled();
        } finally {
          await h.close();
        }
      }
    });

    it('refuses a mention matching no member of the new chat, before any preview', async () => {
      const { chatsvc, createGroupChat } = fakeSend();
      const { first } = await phaseOne(chatsvc, 'teams_create_group_chat', {
        ...ARGS,
        message: 'Hi @Bea',
        format: 'text',
        mentions: [{ name_in_text: '@Bea', person: 'Bea Example' }],
      });
      expect(first.isError).toBe(true);
      expect(errorText(first)).toMatch(/Bea Example/);
      expect(errorText(first)).toMatch(/no member/i);
      expect(errorText(first)).toMatch(/error code: mention_no_member/);
      expect(createGroupChat).not.toHaveBeenCalled();
    });

    it('refuses a mention matching several members, listing them', async () => {
      const { chatsvc } = fakeSend();
      const { first } = await phaseOne(
        chatsvc,
        'teams_create_group_chat',
        {
          people: ['Greg King', 'gary.solomon@example.test'],
          message: 'Hi @G',
          mentions: [{ name_in_text: '@G', person: 'g' }],
        },
        fakeSubstrate([GARY]).substrate,
      );
      expect(first.isError).toBe(true);
      expect(errorText(first)).toMatch(/error code: mention_ambiguous/);
      expect(errorText(first)).toContain(GREG);
      expect(errorText(first)).toContain(GARY.mri);
    });

    it('accepts a mention by MRI only when it is a member', async () => {
      const ok = await phaseOne(fakeSend().chatsvc, 'teams_create_group_chat', { ...ARGS, mentions: [{ name_in_text: '@Greg', person: GREG }] });
      expect(ok.first.isError).toBeFalsy();
      const bad = await phaseOne(fakeSend().chatsvc, 'teams_create_group_chat', { ...ARGS, mentions: [{ name_in_text: '@Greg', person: BEA }] });
      expect(bad.first.isError).toBe(true);
    });

    it('reports "partial" with the conversation id and the error when the chat was created but the message failed', async () => {
      const refusal = new McpToolError('Teams chat service returned HTTP 403.', { status: 403 });
      const { chatsvc, createGroupChat } = fakeSend({ failSend: refusal });
      const { second, data } = await confirmed(chatsvc, 'teams_create_group_chat', ARGS);
      expect(second.isError).toBeFalsy();
      const p = payload(data);
      expect(p).toMatchObject({
        status: 'partial',
        conversation: { id: NEW, kind: 'group' },
        verified: true,
        message: { status: 'failed', error: expect.stringMatching(/403/) },
      });
      expect(p.retry).toMatchObject({ tool: 'teams_send_message', arguments: { conversation: NEW, text: ARGS.message, format: 'markdown' } });
      expect((p.retry as { arguments: { mentions: unknown } }).arguments.mentions).toEqual([{ name_in_text: '@Greg', person: GREG }]);
      expect(p.warning).toMatch(/do not call teams_create_group_chat/i);
      expect(createGroupChat).toHaveBeenCalledTimes(1);
    });

    it('reports "partial" with message status "unknown" when Teams did not confirm the post', async () => {
      const { chatsvc } = fakeSend({ failSend: unknownOutcome('POST') });
      const { data } = await confirmed(chatsvc, 'teams_create_group_chat', ARGS);
      const p = payload(data);
      expect(p).toMatchObject({ status: 'partial', conversation: { id: NEW }, message: { status: 'unknown' } });
      expect(p.warning).toMatch(/teams_list_messages/);
    });

    it('a retry of the same call after a partial failure only sends — it never creates a second chat', async () => {
      const refusal = new McpToolError('Teams chat service returned HTTP 503.', { status: 503 });
      let fail = true;
      const { chatsvc, createGroupChat, sendMessage } = fakeSend();
      const realSend = sendMessage.getMockImplementation()!;
      sendMessage.mockImplementation(async (conv: string, body: Sent) => {
        if (fail) throw refusal;
        return realSend(conv, body);
      });
      expect(payload((await confirmed(chatsvc, 'teams_create_group_chat', ARGS)).data).status).toBe('partial');

      fail = false;
      const { preview, data } = await confirmed(chatsvc, 'teams_create_group_chat', ARGS);
      expect(preview?.preview?.action).toMatch(/^Send the first message .*NOT created again/);
      expect(String(preview?.preview?.path)).toContain(encodeURIComponent(NEW));
      expect(JSON.stringify(preview)).toMatch(/already created/i);
      expect(createGroupChat).toHaveBeenCalledTimes(1);
      expect(sendMessage.mock.calls.at(-1)?.[0]).toBe(NEW);
      expect(payload(data)).toMatchObject({ status: 'sent', conversation: { id: NEW }, message: { status: 'sent', verified: true } });

      // Done: a third identical call is a NEW chat again (the pending send was cleared).
      const third = await phaseOne(chatsvc, 'teams_create_group_chat', ARGS);
      expect(third.preview?.preview?.action).toMatch(/^Create group chat/);
    });

    it('sends nothing when Teams did not confirm the create', async () => {
      const { chatsvc, sendMessage } = fakeSend({ createFails: unknownOutcome('POST') });
      const { data } = await confirmed(chatsvc, 'teams_create_group_chat', ARGS);
      const p = payload(data);
      expect(p).toMatchObject({ status: 'unknown', message: { status: 'not_sent' } });
      expect(sendMessage).not.toHaveBeenCalled();
    });

    it('without a message behaves exactly as before: no message key, nothing posted', async () => {
      const { chatsvc, sendMessage } = fakeSend();
      const { preview, data } = await confirmed(chatsvc, 'teams_create_group_chat', { people: [GREG, SAM] });
      expect(preview?.preview?.willSend).toEqual({ members: [ME, GREG, SAM] });
      expect(payload(data)).not.toHaveProperty('message');
      expect(sendMessage).not.toHaveBeenCalled();
    });

    it('refuses mentions or a format without a message', async () => {
      const { first } = await phaseOne(fakeSend().chatsvc, 'teams_create_group_chat', { people: [GREG, SAM], mentions: ARGS.mentions });
      expect(first.isError).toBe(true);
    });
  });

  it('is a non-idempotent, open-world write whose description warns about what cannot be undone', async () => {
    const h = await createTestHarness((server) => registerGroupChatTools(server, { chatsvc: fakeCreate().chatsvc, substrate: fakeSubstrate().substrate }));
    try {
      const tool = (await h.client.listTools()).tools.find((t) => t.name === 'teams_create_group_chat')!;
      // Destructive since it can post a first message, which cannot be recalled (as teams_send_message is).
      expect(tool.annotations).toMatchObject({ readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: true });
      expect(tool.description).toMatch(/cannot be deleted/);
      expect(tool.description).toMatch(/teams_send_message/);
      expect(tool.description).toMatch(/confirmToken/);
      expect(tool.description).toMatch(/directory/);
      expect(tool.description).toMatch(/1:1/);
      expect(tool.inputSchema.properties).toHaveProperty('confirmToken');
      expect(tool.inputSchema.properties).toHaveProperty('topic');
      expect(tool.inputSchema.required).toEqual(['people']);
    } finally {
      await h.close();
    }
  });
});

describe('annotations', () => {
  it.each([
    ['teams_rename_chat', false],
    ['teams_add_chat_members', false],
    ['teams_remove_chat_members', true],
  ] as const)('%s is an idempotent, open-world write (destructive: %s) taking a confirmToken', async (name, destructive) => {
    const h = await createTestHarness((server) => registerGroupChatTools(server, { chatsvc: fakeWith().chatsvc, substrate: fakeSubstrate().substrate }));
    try {
      const tool = (await h.client.listTools()).tools.find((t) => t.name === name)!;
      expect(tool.annotations).toMatchObject({
        readOnlyHint: false,
        destructiveHint: destructive,
        idempotentHint: true,
        openWorldHint: true,
      });
      expect(tool.description).toMatch(/confirmToken/);
      expect(tool.description).toMatch(/notice/);
      expect(tool.inputSchema.properties).toHaveProperty('confirmToken');
      if (name !== 'teams_rename_chat') {
        expect(tool.description).toMatch(/directory/);
        expect(tool.description).toMatch(/email/);
        expect(tool.description).toMatch(/search box/);
        expect(JSON.stringify(tool.inputSchema.properties?.people)).toMatch(/directory/);
      }
    } finally {
      await h.close();
    }
  });
});
