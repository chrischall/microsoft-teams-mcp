// teams_list_messages: the sender's MRI on every full message, and the opt-in sender_email.
import { describe, it, expect, vi } from 'vitest';
import { createTestHarness, parseToolResult } from '@chrischall/mcp-utils/test';
import { McpToolError } from '@chrischall/mcp-utils';
import { registerConversationTools } from '../../src/tools/conversation.js';
import type { ChatServiceClient, RawMessage } from '../../src/chatsvc.js';
import type { DirectoryPerson, SubstrateSearch } from '../../src/substrate.js';
import { ME, OTHER, fakeChatsvc, messagesFrom, rawConv, rawMsg } from './fake-chatsvc.js';

const T0 = 1_760_000_000_000;
const MIN = 60_000;
const GROUP = '19:group0001@thread.v2';
const CHANNEL = '19:chan0001@thread.tacv2';
const TEAM = '19:team0001@thread.tacv2';

// Invented people only. OTHER is the fake chat service's "Example Person".
const PERSON: DirectoryPerson = { mri: OTHER, name: 'Example Person', email: 'example.person@contoso.test' };
const NAMESAKE: DirectoryPerson = { mri: '8:orgid:00000000-0000-4000-8000-0000000000ff', name: 'Example Person', email: 'other.namesake@contoso.test' };

const MESSAGES: Record<string, RawMessage[]> = {
  [GROUP]: [rawMsg(T0 + MIN, { text: 'hello' }), rawMsg(T0 + 2 * MIN, { text: 'mine', fromMe: true }), rawMsg(T0 + 3 * MIN, { text: 'again' })],
  [CHANNEL]: [
    rawMsg(T0 + MIN, { conv: CHANNEL, rootId: T0 + MIN, text: 'root' }),
    rawMsg(T0 + 2 * MIN, { conv: CHANNEL, rootId: T0 + MIN, text: 'reply' }),
  ],
};

function chatsvc(): ChatServiceClient {
  const pagers = new Map(Object.entries(MESSAGES).map(([id, m]) => [id, messagesFrom(m)]));
  return fakeChatsvc(
    [rawConv(GROUP, { topic: 'Project Falcon', at: T0 + 3 * MIN }), rawConv(CHANNEL, { topic: 'Design', at: T0 + 2 * MIN, spaceId: TEAM })],
    { getMessages: vi.fn(async (id: string, opts) => (pagers.get(id) ?? messagesFrom([]))(id, opts)) },
  );
}

function directory(people: DirectoryPerson[] = [NAMESAKE, PERSON], fail?: unknown) {
  const suggestPeople = vi.fn(async (text: string) => {
    if (fail !== undefined) throw fail;
    return people.filter((p) => p.name.toLowerCase().includes(text.toLowerCase()));
  });
  const substrate: SubstrateSearch = {
    isConfigured: () => true,
    searchMessages: async () => ({ results: [], moreAvailable: false, unmapped: 0 }),
    suggestPeople,
  };
  return { substrate, suggestPeople };
}

async function call(args: Record<string, unknown>, substrate?: SubstrateSearch) {
  const harness = await createTestHarness((server) =>
    registerConversationTools(server, { chatsvc: chatsvc(), ...(substrate !== undefined ? { substrate } : {}) }),
  );
  try {
    const result = await harness.callTool('teams_list_messages', args);
    return { result, data: result.isError ? undefined : (parseToolResult(result) as Record<string, any>) };
  } finally {
    await harness.close();
  }
}

const errorText = (result: { content?: unknown[] }): string => (result.content?.[0] as { text?: string })?.text ?? '';

describe('teams_list_messages sender identity', () => {
  it("gives every full message its sender's MRI, and no email unless asked", async () => {
    const { substrate, suggestPeople } = directory();
    const { data } = await call({ conversation: GROUP }, substrate);
    const messages = data?.messages as Record<string, unknown>[];
    expect(messages.map((m) => m.senderMri)).toEqual([OTHER, ME, OTHER]);
    expect(messages.some((m) => 'senderEmail' in m)).toBe(false);
    expect(suggestPeople).not.toHaveBeenCalled();
  });

  it('leaves the MRI out of the compact format', async () => {
    const { data } = await call({ conversation: GROUP, format: 'compact' });
    expect((data?.messages as Record<string, unknown>[])[0]).not.toHaveProperty('senderMri');
  });

  it('with sender_email, adds the email of the directory entry with that exact MRI, asking once per sender', async () => {
    const { substrate, suggestPeople } = directory();
    const { data } = await call({ conversation: GROUP, sender_email: true }, substrate);
    const messages = data?.messages as Record<string, unknown>[];
    expect(messages[0]).toMatchObject({ senderMri: OTHER, senderEmail: 'example.person@contoso.test' });
    expect(messages[2]).toMatchObject({ senderEmail: 'example.person@contoso.test' });
    // The signed-in user's own name is not in this directory: no email, no guess.
    expect(messages[1]).not.toHaveProperty('senderEmail');
    expect(suggestPeople.mock.calls.filter(([t]) => t === 'Example Person')).toHaveLength(1);
  });

  it('adds emails inside channel threads too', async () => {
    const { substrate } = directory();
    const { data } = await call({ conversation: CHANNEL, sender_email: true }, substrate);
    const [thread] = data?.threads as { root: Record<string, unknown>; replies: Record<string, unknown>[] }[];
    expect(thread.root).toMatchObject({ senderEmail: 'example.person@contoso.test' });
    expect(thread.replies[0]).toMatchObject({ senderEmail: 'example.person@contoso.test' });
  });

  it('reports a directory failure beside the messages instead of failing the read', async () => {
    const { substrate } = directory([], new McpToolError('Substrate search is disabled (no token source).', { hint: 'Unset it.' }));
    const { result, data } = await call({ conversation: [GROUP], sender_email: true }, substrate);
    expect(result.isError).toBeFalsy();
    expect(data?.conversations).toHaveLength(1);
    expect(data?.sender_email_error).toMatchObject({ error: expect.stringContaining('disabled'), hint: 'Unset it.' });
  });

  it('refuses sender_email outside the full format', async () => {
    const { substrate } = directory();
    const { result } = await call({ conversation: GROUP, sender_email: true, format: 'compact' }, substrate);
    expect(result.isError).toBe(true);
    expect(errorText(result)).toMatch(/sender_email/);
  });
});
