import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createTestHarness } from '@chrischall/mcp-utils/test';
import { registerSendTools } from '../../src/tools/send.js';
import { registerEditTools } from '../../src/tools/edit.js';
import type { RawMessage } from '../../src/chatsvc.js';
import { fakeChatsvc, rawConv, rawMsg } from './fake-chatsvc.js';

const T0 = 1_760_000_000_000;
const GROUP = '19:group0001@thread.v2';
const MINE = String(T0);

type R = Record<string, any>;

async function harness() {
  const stored: RawMessage[] = [rawMsg(T0, { text: '<p>old</p>', fromMe: true })];
  const sendMessage = vi.fn(async (_c: string, body: R) => {
    stored.push({ ...rawMsg(T0 + 1, { text: body.content, fromMe: true }), clientmessageid: body.clientmessageid });
    return { id: String(T0 + 1) };
  });
  const editMessage = vi.fn(async (_c: string, _id: string, body: R) => {
    stored[0].content = body.content;
  });
  const chatsvc = fakeChatsvc([rawConv(GROUP, { topic: 'Project Falcon', at: T0 })], {
    meDisplayName: vi.fn().mockResolvedValue('Me Myself'),
    sendMessage,
    editMessage,
    getMessages: vi.fn(async () => [...stored].reverse()),
    getMessage: vi.fn(async (_c: string, id: string) => structuredClone(stored.find((m) => m.id === id))),
  });
  const h = await createTestHarness((server) => {
    registerSendTools(server, { chatsvc });
    registerEditTools(server, { chatsvc });
  });
  const call = async (tool: string, args: R) => {
    const r = await h.callTool(tool, args);
    const text = (r.content?.[0] as { text: string }).text;
    let data: R = {};
    try {
      data = JSON.parse(text) as R;
    } catch {
      /* an error message, not JSON */
    }
    return { isError: r.isError === true, text, data };
  };
  return { h, call, sendMessage, editMessage };
}

beforeEach(() => {
  vi.useFakeTimers({ toFake: ['Date'] });
  vi.setSystemTime(T0 + 60_000);
  for (const k of ['MCP_CONFIRM_MODE', 'MCP_CONFIRM_TTL_SECONDS', 'MCP_CONFIRM_SECRET']) vi.stubEnv(k, undefined);
});
afterEach(() => {
  vi.useRealTimers();
  vi.unstubAllEnvs();
});
const later = (minutes: number) => vi.setSystemTime(Date.now() + minutes * 60_000);

const CASES: [string, R][] = [
  ['teams_send_message', { conversation: GROUP, text: 'one\n\ntwo', format: 'markdown' }],
  ['teams_edit_message', { conversation: GROUP, message_id: MINE, text: 'one\n\ntwo', format: 'markdown' }],
];

describe.each(CASES)('%s: renewing an expired confirmation', (tool, args) => {
  it.each([11, 20, 120])('after %i minutes names the draft and how to renew it, and draft_id alone does', async (minutes) => {
    const { h, call, sendMessage, editMessage } = await harness();
    const write = tool === 'teams_send_message' ? sendMessage : editMessage;
    try {
      const one = (await call(tool, args)).data;
      const id = one.preview.draft_id;
      later(minutes);

      const expired = await call(tool, { confirmToken: one.confirmToken });
      expect(expired.isError).toBe(true);
      expect(expired.data).toMatchObject({ error: 'TOKEN_EXPIRED', draft_id: id });
      expect(expired.data.note).toContain(`{ draft_id: "${id}" }`);
      expect(write).not.toHaveBeenCalled();

      const renewed = (await call(tool, { draft_id: id })).data;
      expect(renewed).toMatchObject({ status: 'confirmation-required', preview: { draft_id: id, html: one.preview.html } });
      expect(renewed.confirmToken).not.toBe(one.confirmToken);
      expect(write).not.toHaveBeenCalled();

      const done = await call(tool, { confirmToken: renewed.confirmToken });
      expect(done.isError).toBe(false);
      expect(write).toHaveBeenCalledTimes(1);

      // Used up: neither the id nor either token brings it back.
      expect((await call(tool, { draft_id: id })).text).toMatch(/No stored draft/);
      expect((await call(tool, { confirmToken: one.confirmToken })).isError).toBe(true);
      expect((await call(tool, { confirmToken: renewed.confirmToken })).isError).toBe(true);
      expect(write).toHaveBeenCalledTimes(1);
    } finally {
      await h.close();
    }
  });

  it('refuses a draft_id with different content, an unknown one, and one of the other tool', async () => {
    const { h, call } = await harness();
    try {
      const id = (await call(tool, args)).data.preview.draft_id;
      expect((await call(tool, { draft_id: id, text: 'changed' })).text).toMatch(/text differs/);
      expect((await call(tool, { draft_id: 'draft_000000000000' })).text).toMatch(/No stored draft/);
      const other = tool === 'teams_send_message' ? 'teams_edit_message' : 'teams_send_message';
      expect((await call(other, { draft_id: id })).text).toMatch(/No stored draft/);
    } finally {
      await h.close();
    }
  });
});

describe('send and edit previews', () => {
  it('render the same markdown to the same html, with gaps_applied and warnings', async () => {
    const { h, call } = await harness();
    try {
      const text = 'Hi @Bea\n\n1. a\n\n**Diagrams** (two)\n\n- b\n\n**Text**\n\nuse &nbsp; here';
      const mentions = [{ name_in_text: 'Bea', person: '8:orgid:00000000-0000-0000-0000-0000000000b2' }];
      const common = { conversation: GROUP, text, format: 'markdown', mentions };
      const s = (await call('teams_send_message', common)).data.preview;
      const e = (await call('teams_edit_message', { ...common, message_id: MINE })).data.preview;
      expect(e.html).toBe(s.html);
      expect(s.gaps_applied).toBe(2);
      expect(e.gaps_applied).toBe(2);
      expect(s.warnings).toEqual([expect.stringContaining('&nbsp;')]);
      expect(e.warnings).toEqual(s.warnings);
    } finally {
      await h.close();
    }
  });
});
