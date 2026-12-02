import { beforeEach, describe, expect, it, vi } from 'vitest';
import { createTestHarness, parseToolResult } from '@chrischall/mcp-utils/test';
import { registerTokenStatusTool } from '../../src/tools/token-status.js';
import { ChatServiceClient } from '../../src/chatsvc.js';
import { SubstrateClient } from '../../src/substrate.js';
import { resetCaptureOutcomes } from '../../src/capture-feedback.js';

/** A JWT carrying `exp`; opaque filler, never a real token. */
function jwt(secondsFromNow: number): string {
  const b64 = (o: unknown) => Buffer.from(JSON.stringify(o)).toString('base64url');
  return `${b64({ alg: 'none' })}.${b64({
    exp: Math.floor(Date.now() / 1000) + secondsFromNow,
    oid: '00000000-0000-0000-0000-0000000000a1',
  })}.signature-part-that-must-never-be-echoed`;
}

const ENV = { TEAMS_TOKEN_CACHE: 'false' } as NodeJS.ProcessEnv;

function clients(chatCapture: (w: number) => Promise<string>, searchCapture: (w: number) => Promise<string>) {
  return {
    chatsvc: new ChatServiceClient({ env: ENV, captureToken: chatCapture }),
    substrate: new SubstrateClient({ env: ENV, captureToken: searchCapture }),
  };
}

type Status = { held: boolean; from: string | null; minutes_remaining: number | null; last_capture: unknown };
type Body = { chat_service: Status; substrate: Status; primed?: string; next_step?: string; error?: string };

async function call(deps: ReturnType<typeof clients>, args: Record<string, unknown> = {}) {
  const h = await createTestHarness((server) => registerTokenStatusTool(server, deps));
  try {
    const result = await h.callTool('teams_token_status', args);
    return { result, data: result.isError ? undefined : (parseToolResult(result) as Body) };
  } finally {
    await h.close();
  }
}

beforeEach(() => resetCaptureOutcomes());

describe('teams_token_status', () => {
  it('reports both tokens without capturing anything by default', async () => {
    const chat = vi.fn(async () => jwt(3600));
    const search = vi.fn(async () => jwt(3600));
    const { data } = await call(clients(chat, search));
    expect(data?.chat_service).toMatchObject({ held: false, from: null });
    expect(data?.substrate).toMatchObject({ held: false, from: null });
    expect(chat).not.toHaveBeenCalled();
    expect(search).not.toHaveBeenCalled();
    expect(data?.next_step).toMatch(/wait: true/);
  });

  it('with wait, primes the chat-service token with the long window and reports it held — never the token', async () => {
    const token = jwt(3600);
    const chat = vi.fn(async () => token);
    const { result, data } = await call(clients(chat, vi.fn()), { wait: true });
    expect(chat).toHaveBeenCalledWith(120_000);
    expect(data?.chat_service).toMatchObject({ held: true, from: 'memory' });
    expect(data?.primed).toBe('chat_service');
    expect(JSON.stringify(result)).not.toContain('signature-part-that-must-never-be-echoed');
  });

  it('with wait and token "substrate", primes the search token, honouring wait_seconds', async () => {
    const search = vi.fn(async () => jwt(3600));
    const { data } = await call(clients(vi.fn(), search), { wait: true, token: 'substrate', wait_seconds: 45 });
    expect(search).toHaveBeenCalledWith(45_000);
    expect(data?.substrate).toMatchObject({ held: true });
  });

  it('does not capture when the token is already held, even with wait', async () => {
    const chat = vi.fn(async () => jwt(3600));
    const deps = clients(chat, vi.fn());
    await deps.chatsvc.ensureToken();
    await call(deps, { wait: true });
    expect(chat).toHaveBeenCalledTimes(1);
  });

  it('reports a failed prime as status data with its stable code and the next step, not as a tool error', async () => {
    const chat = vi.fn(async () => {
      throw new Error('could not capture a Teams token from the browser (timeout — nothing matched). x');
    });
    const { result, data } = await call(clients(chat, vi.fn()), { wait: true });
    expect(result.isError).toBeFalsy();
    expect(data?.error).toMatch(/error code: token_no_request_seen/);
    expect(data?.next_step).toMatch(/click into any chat/i);
    expect(data?.chat_service.last_capture).toMatchObject({ ok: false, code: 'token_no_request_seen' });
  });

  it('refuses a wait outside 5–120 seconds at the schema', async () => {
    const { result } = await call(clients(vi.fn(), vi.fn()), { wait: true, wait_seconds: 600 });
    expect(result.isError).toBe(true);
  });

  it('is a read-only, idempotent, open-world tool', async () => {
    const h = await createTestHarness((server) => registerTokenStatusTool(server, clients(vi.fn(), vi.fn())));
    try {
      const tool = (await h.client.listTools()).tools.find((t) => t.name === 'teams_token_status');
      expect(tool?.annotations).toMatchObject({ readOnlyHint: true, idempotentHint: true, openWorldHint: true });
      expect(tool?.description).toMatch(/before a write/i);
    } finally {
      await h.close();
    }
  });
});
