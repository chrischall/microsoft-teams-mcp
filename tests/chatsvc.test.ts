import { describe, expect, it, vi } from 'vitest';
import { mkdtempSync, readFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { McpToolError, RequestTimeoutError, WriteOutcomeUnknownError, writeOutcomeStatus } from '@chrischall/mcp-utils';
import { ChatServiceClient, DEFAULT_REGION, chatServiceBase } from '../src/chatsvc.js';
import { TokenCaptureError } from '../src/capture-feedback.js';
import { fakeJwt } from '@chrischall/mcp-utils/test';

/** A hand-written fixture from `tests/fixtures/` — invented names and text only. */
function fixture(name: string): unknown {
  return JSON.parse(readFileSync(new URL(`./fixtures/${name}`, import.meta.url), 'utf8'));
}

const ME_OID = '00000000-0000-0000-0000-0000000000a1';

/** A JWT carrying `exp` and `oid`. The signature is irrelevant here. */
function jwt(secondsFromNow = 3600, claims: Record<string, unknown> = { oid: ME_OID }): string {
  return fakeJwt({ exp: Math.floor(Date.now() / 1000) + secondsFromNow, ...claims });
}

/**
 * Test env. Every client gets an EXPLICIT env, so the cache must be turned off
 * here — otherwise it defaults on and resolves to the developer's real
 * `~/.microsoft-teams-mcp`.
 */
function env(overrides: Record<string, string> = {}): NodeJS.ProcessEnv {
  return { TEAMS_TOKEN_CACHE: 'false', ...overrides };
}

function jsonResponse(body: unknown, status = 200): Response {
  return new Response(JSON.stringify(body), {
    status,
    headers: { 'content-type': 'application/json' },
  });
}

const BASE = `https://teams.cloud.microsoft/api/chatsvc/${DEFAULT_REGION}/v1`;

type FetchMock = ReturnType<typeof vi.fn<(input: RequestInfo | URL, init?: RequestInit) => Promise<Response>>>;

function client(fetchImpl: FetchMock, capture: () => Promise<string> = async () => jwt()) {
  return new ChatServiceClient({
    env: env(),
    captureToken: capture,
    fetchImpl: fetchImpl as unknown as typeof fetch,
  });
}

function urlOf(mock: FetchMock, n: number): string {
  return String(mock.mock.calls[n]?.[0]);
}

function headersOf(mock: FetchMock, n: number): Headers {
  return new Headers(mock.mock.calls[n]?.[1]?.headers);
}

/** A message whose id (arrival ms) is `id`. */
function msg(id: number): Record<string, unknown> {
  return { id: String(id), messagetype: 'Text', content: `m${id}` };
}

describe('configuration', () => {
  it('defaults to the amer region and honours TEAMS_CHATSVC_REGION / TEAMS_CHATSVC_BASE', () => {
    expect(chatServiceBase(env())).toBe(BASE);
    expect(chatServiceBase(env({ TEAMS_CHATSVC_REGION: 'emea' }))).toBe(
      'https://teams.cloud.microsoft/api/chatsvc/emea/v1',
    );
    expect(chatServiceBase(env({ TEAMS_CHATSVC_BASE: 'https://example.test/x/v1/' }))).toBe(
      'https://example.test/x/v1',
    );
  });

  it('does not throw with no credential, and defers the error to the first call', async () => {
    const c = new ChatServiceClient({ env: env({ TEAMS_DISABLE_FETCHPROXY: '1' }) });
    await expect(c.listConversations()).rejects.toThrow(/No Teams credential is configured/);
  });

  it('reports a non-secret token source', () => {
    expect(new ChatServiceClient({ env: env({ TEAMS_ACCESS_TOKEN: 'x' }) }).tokenSource).toBe(
      'TEAMS_ACCESS_TOKEN',
    );
    expect(new ChatServiceClient({ env: env() }).tokenSource).toBe('browser capture');
  });
});

describe('requests', () => {
  it('sends the bearer, the redirect override and a JSON accept on every request', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => jsonResponse({ conversations: [] }));
    const token = jwt();
    await client(fetchImpl, async () => token).listConversations();

    const h = headersOf(fetchImpl, 0);
    expect(h.get('authorization')).toBe(`Bearer ${token}`);
    expect(h.get('behavioroverride')).toBe('redirectAs404');
    expect(h.get('accept')).toBe('application/json');
  });

  it('derives the signed-in user MRI from the token oid', async () => {
    const c = client(vi.fn(async () => jsonResponse({})));
    await expect(c.meMri()).resolves.toBe(`8:orgid:${ME_OID}`);
  });

  it('refuses a token with no oid claim', async () => {
    const c = client(vi.fn(async () => jsonResponse({})), async () => jwt(3600, {}));
    await expect(c.meMri()).rejects.toBeInstanceOf(McpToolError);
  });

  it('derives token expiry from the JWT exp', async () => {
    const c = client(vi.fn(async () => jsonResponse({ conversations: [] })), async () => jwt(7200));
    await c.listConversations();
    const left = (c.tokenExpiresAt() ?? 0) - Date.now();
    expect(left).toBeGreaterThan(7000_000);
    expect(left).toBeLessThan(7300_000);
  });
});

describe('tokenExpiresAt with no token held', () => {
  it('is null before any call', () => {
    expect(client(vi.fn()).tokenExpiresAt()).toBeNull();
  });

  it('is null after a capture that failed, not the epoch', async () => {
    const c = client(vi.fn(async () => jsonResponse({ conversations: [] })), async () => {
      throw new Error('could not capture a Teams token from the browser (timed out)');
    });
    await expect(c.listConversations()).rejects.toThrow(/could not capture/);
    expect(c.tokenExpiresAt()).toBeNull();
  });
});

describe('401 handling', () => {
  it('re-captures once and replays once on a 401', async () => {
    const capture = vi.fn(async () => jwt());
    let n = 0;
    const fetchImpl: FetchMock = vi.fn(async () =>
      n++ === 0 ? jsonResponse({ message: 'expired' }, 401) : jsonResponse({ conversations: [] }),
    );
    await expect(client(fetchImpl, capture).listConversations()).resolves.toEqual([]);
    expect(capture).toHaveBeenCalledTimes(2);
    expect(fetchImpl).toHaveBeenCalledTimes(2);
  });

  it('fails with a re-open-Teams hint on a second 401', async () => {
    const capture = vi.fn(async () => jwt());
    const fetchImpl: FetchMock = vi.fn(async () => jsonResponse({}, 401));
    const p = client(fetchImpl, capture).listConversations();
    await expect(p).rejects.toBeInstanceOf(McpToolError);
    await expect(p).rejects.toMatchObject({ status: 401, hint: expect.stringMatching(/Teams/) });
    expect(capture).toHaveBeenCalledTimes(2);
    expect(fetchImpl).toHaveBeenCalledTimes(2);
  });

  it('never reaches for the browser to refresh a directly-supplied token', async () => {
    const capture = vi.fn(async () => jwt());
    const c = new ChatServiceClient({
      env: env({ TEAMS_ACCESS_TOKEN: jwt() }),
      captureToken: capture,
      fetchImpl: (async () => jsonResponse({}, 401)) as unknown as typeof fetch,
    });
    await expect(c.listConversations()).rejects.toThrow(/TEAMS_ACCESS_TOKEN/);
    expect(capture).not.toHaveBeenCalled();
  });
});

describe('other failures', () => {
  it.each([429, 500, 503])('turns a %i into an McpToolError carrying the status, no retry', async (status) => {
    const fetchImpl: FetchMock = vi.fn(async () => jsonResponse({ message: 'nope' }, status));
    const p = client(fetchImpl).listConversations();
    await expect(p).rejects.toBeInstanceOf(McpToolError);
    await expect(p).rejects.toMatchObject({ status });
    expect(fetchImpl).toHaveBeenCalledTimes(1);
  });

  it('turns a read that never got a response into a transport error naming the host and cause', async () => {
    const cause = Object.assign(new Error('connect ECONNREFUSED 52.0.0.1:443'), { code: 'ECONNREFUSED' });
    const fetchImpl: FetchMock = vi.fn(async () => {
      throw new TypeError('fetch failed', { cause });
    });
    const err = await client(fetchImpl).listConversations().catch((e: unknown) => e);
    expect(err).toBeInstanceOf(McpToolError);
    expect(err).not.toBeInstanceOf(WriteOutcomeUnknownError);
    expect((err as McpToolError).message).toMatch(/teams\.cloud\.microsoft.*ECONNREFUSED/);
    expect((err as McpToolError).kind).toBe('transport');
  });
});

describe('listConversations', () => {
  it('follows backwardLink pages and drops 48: system ids but the 48:notes self-chat', async () => {
    const fetchImpl: FetchMock = vi.fn(async (input) =>
      String(input).includes('syncState=page2')
        ? jsonResponse(fixture('conversations-page2.json'))
        : jsonResponse(fixture('conversations-page1.json')),
    );
    const convs = await client(fetchImpl).listConversations();

    expect(urlOf(fetchImpl, 0)).toBe(
      `${BASE}/users/ME/conversations?view=msnp24Equivalent&pageSize=200`,
    );
    expect(urlOf(fetchImpl, 1)).toBe(
      `${BASE}/users/ME/conversations?view=msnp24Equivalent&pageSize=200&syncState=page2`,
    );
    expect(fetchImpl).toHaveBeenCalledTimes(2);
    expect(convs.map((c) => c.id)).toEqual([
      '19:aaaa1111@thread.v2',
      '48:notes',
      '19:bbbb2222@thread.tacv2',
      '19:00000000-0000-0000-0000-0000000000a1_00000000-0000-0000-0000-0000000000b2@unq.gbl.spaces',
    ]);
  });

  // Seen live 2026-11-09: a chat that changed while the listing was paged came
  // back on two pages, and looking it up by name then found it "twice".
  it('keeps a conversation that appears on two pages once, where it first appeared', async () => {
    let n = 0;
    const fetchImpl: FetchMock = vi.fn(async () =>
      n++ === 0
        ? jsonResponse({
            conversations: [{ id: '19:moved@thread.v2', version: 2 }, { id: '19:a@thread.v2' }],
            _metadata: { backwardLink: `${BASE}/users/ME/conversations?syncState=page2` },
          })
        : jsonResponse({ conversations: [{ id: '19:b@thread.v2' }, { id: '19:moved@thread.v2', version: 1 }] }),
    );
    const convs = await client(fetchImpl).listConversations();
    expect(convs.map((c) => c.id)).toEqual(['19:moved@thread.v2', '19:a@thread.v2', '19:b@thread.v2']);
    expect(convs[0].version).toBe(2);
  });

  it('stops on an empty page even when it carries a link', async () => {
    let n = 0;
    const fetchImpl: FetchMock = vi.fn(async () =>
      jsonResponse({
        conversations: n++ === 0 ? [{ id: '19:x@thread.v2' }] : [],
        _metadata: { backwardLink: `${BASE}/users/ME/conversations?syncState=more${n}` },
      }),
    );
    await expect(client(fetchImpl).listConversations()).resolves.toHaveLength(1);
    expect(fetchImpl).toHaveBeenCalledTimes(2);
  });

  it('caps paging at 10 pages', async () => {
    let n = 0;
    const fetchImpl: FetchMock = vi.fn(async () => {
      n++;
      return jsonResponse({
        conversations: [{ id: `19:c${n}@thread.v2` }],
        _metadata: { backwardLink: `${BASE}/users/ME/conversations?syncState=p${n}` },
      });
    });
    await expect(client(fetchImpl).listConversations()).resolves.toHaveLength(10);
    expect(fetchImpl).toHaveBeenCalledTimes(10);
  });

  it('re-roots a backwardLink on another host onto the configured base, never sending the token there', async () => {
    let n = 0;
    const fetchImpl: FetchMock = vi.fn(async () =>
      jsonResponse({
        conversations: n++ === 0 ? [{ id: '19:x@thread.v2' }] : [],
        _metadata: {
          backwardLink: 'https://amer.ng.msg.teams.microsoft.com/v1/users/ME/conversations?syncState=s2',
        },
      }),
    );
    await client(fetchImpl).listConversations();
    expect(urlOf(fetchImpl, 1)).toBe(`${BASE}/users/ME/conversations?syncState=s2`);
  });

  it('refuses a backwardLink that is not a chat-service path', async () => {
    const fetchImpl: FetchMock = vi.fn(async () =>
      jsonResponse({
        conversations: [{ id: '19:x@thread.v2' }],
        _metadata: { backwardLink: 'https://evil.example.com/steal' },
      }),
    );
    await expect(client(fetchImpl).listConversations()).rejects.toThrow(/Refusing to follow/);
    expect(fetchImpl).toHaveBeenCalledTimes(1);
  });
});

describe('getMessages', () => {
  const CONV = '19:aaaa1111@thread.v2';

  function pagedFetch(): FetchMock {
    return vi.fn(async (input) =>
      String(input).includes('syncState=older')
        ? jsonResponse(fixture('messages-page2.json'))
        : jsonResponse(fixture('messages-page1.json')),
    );
  }

  it('requests the encoded conversation and returns every page newest-first', async () => {
    const fetchImpl = pagedFetch();
    const msgs = await client(fetchImpl).getMessages(CONV, { max: 100 });
    expect(urlOf(fetchImpl, 0)).toBe(
      `${BASE}/users/ME/conversations/${encodeURIComponent(CONV)}/messages` +
        '?view=msnp24Equivalent|supportsMessageProperties&pageSize=200&startTime=1',
    );
    expect(fetchImpl).toHaveBeenCalledTimes(2);
    expect(msgs.map((m) => m.id)).toEqual([
      '1760000300000',
      '1760000200000',
      '1760000100000',
      '1760000000000',
    ]);
  });

  it('requests a smaller page when pageSize is given', async () => {
    const fetchImpl = pagedFetch();
    await client(fetchImpl).getMessages(CONV, { max: 30, pageSize: 30 });
    expect(urlOf(fetchImpl, 0)).toBe(
      `${BASE}/users/ME/conversations/${encodeURIComponent(CONV)}/messages` +
        '?view=msnp24Equivalent|supportsMessageProperties&pageSize=30&startTime=1',
    );
  });

  it('stops at the first message stopAt accepts, excluding it, without fetching further', async () => {
    const fetchImpl = pagedFetch();
    const msgs = await client(fetchImpl).getMessages(CONV, {
      max: 100,
      stopAt: (m) => Number(m.id) <= 1760000200000,
    });
    expect(msgs.map((m) => m.id)).toEqual(['1760000300000']);
    expect(fetchImpl).toHaveBeenCalledTimes(1);
  });

  it('finishes the page stopAt fired in, so a newer message placed after an older one is not lost', async () => {
    // The service does not strictly order a newest-first page (seen live
    // 2026-10-10). Stopping mid-page would drop the newer message after the
    // boundary; finish the page, skip what stopAt rejects, fetch no more.
    const fetchImpl: FetchMock = vi.fn(async () =>
      jsonResponse({
        messages: [msg(500), msg(300), msg(400), msg(100)],
        _metadata: { backwardLink: 'https://amer.ng.msg.teams.microsoft.com/v1/users/ME/conversations/x/messages?syncState=older' },
      }),
    );
    const msgs = await client(fetchImpl).getMessages(CONV, { max: 100, stopAt: (m) => Number(m.id) <= 300 });
    expect(msgs.map((m) => m.id)).toEqual(['500', '400']);
    expect(fetchImpl).toHaveBeenCalledTimes(1);
  });

  it('stops when max is reached', async () => {
    const fetchImpl = pagedFetch();
    const msgs = await client(fetchImpl).getMessages(CONV, { max: 3 });
    expect(msgs.map((m) => m.id)).toEqual(['1760000300000', '1760000200000', '1760000100000']);
    expect(fetchImpl).toHaveBeenCalledTimes(2);
  });

  it('stops when there are no more pages', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => jsonResponse({ messages: [msg(5)] }));
    await expect(client(fetchImpl).getMessages(CONV, { max: 100 })).resolves.toHaveLength(1);
    expect(fetchImpl).toHaveBeenCalledTimes(1);
  });

  it('caps paging at 20 pages', async () => {
    let n = 1000;
    const fetchImpl: FetchMock = vi.fn(async () => {
      n--;
      return jsonResponse({
        messages: [msg(n)],
        _metadata: { backwardLink: `${BASE}/users/ME/conversations/x/messages?syncState=${n}` },
      });
    });
    const onCapped = vi.fn();
    await expect(client(fetchImpl).getMessages(CONV, { max: 1000, onCapped })).resolves.toHaveLength(20);
    expect(fetchImpl).toHaveBeenCalledTimes(20);
    expect(onCapped).toHaveBeenCalledTimes(1);
  });

  it('returns a message the service serves twice only once (live, 2026-10-14: same id and version on two pages)', async () => {
    const fetchImpl: FetchMock = vi.fn(async (input) =>
      String(input).includes('syncState=older')
        ? jsonResponse({ messages: [msg(30), msg(20), msg(10)] })
        : jsonResponse({
            messages: [msg(50), msg(30), msg(40)],
            _metadata: { backwardLink: `${BASE}/users/ME/conversations/x/messages?syncState=older` },
          }),
    );
    const msgs = await client(fetchImpl).getMessages(CONV, { max: 100 });
    expect(msgs.map((m) => m.id)).toEqual(['50', '30', '40', '20', '10']);
  });

  it('pages as deep as maxPages asks', async () => {
    let n = 1000;
    const fetchImpl: FetchMock = vi.fn(async () => {
      n--;
      return jsonResponse({
        messages: [msg(n)],
        _metadata: { backwardLink: `${BASE}/users/ME/conversations/x/messages?syncState=${n}` },
      });
    });
    const onCapped = vi.fn();
    await expect(client(fetchImpl).getMessages(CONV, { max: 1000, maxPages: 35, onCapped })).resolves.toHaveLength(35);
    expect(fetchImpl).toHaveBeenCalledTimes(35);
    expect(onCapped).toHaveBeenCalledTimes(1);
  });

  it('calls onPage between pages, and a throw from it stops the read before the next page', async () => {
    const onPage = vi.fn();
    const fetchImpl = pagedFetch();
    await client(fetchImpl).getMessages(CONV, { max: 100, onPage });
    expect(fetchImpl).toHaveBeenCalledTimes(2);
    expect(onPage).toHaveBeenCalledTimes(1);
    expect(onPage).toHaveBeenCalledWith(1, 2);

    const stopping = pagedFetch();
    const stop = new Error('budget spent');
    await expect(
      client(stopping).getMessages(CONV, {
        max: 100,
        onPage: () => {
          throw stop;
        },
      }),
    ).rejects.toBe(stop);
    expect(stopping).toHaveBeenCalledTimes(1);
  });

  it('reports hitting max through onCapped', async () => {
    const onCapped = vi.fn();
    await client(pagedFetch()).getMessages(CONV, { max: 3, onCapped });
    expect(onCapped).toHaveBeenCalledTimes(1);
  });

  it('does not report a cap when stopAt or the end of the history ended the read', async () => {
    const onCapped = vi.fn();
    await client(pagedFetch()).getMessages(CONV, { max: 100, onCapped });
    await client(pagedFetch()).getMessages(CONV, { max: 100, onCapped, stopAt: (m) => Number(m.id) <= 1760000200000 });
    expect(onCapped).not.toHaveBeenCalled();
  });

  it('returns nothing, without a request, for a max of 0 or less', async () => {
    const fetchImpl = pagedFetch();
    await expect(client(fetchImpl).getMessages(CONV, { max: 0 })).resolves.toEqual([]);
    await expect(client(fetchImpl).getMessages(CONV, { max: -5 })).resolves.toEqual([]);
    expect(fetchImpl).not.toHaveBeenCalled();
  });
});

describe('fetchTranscript', () => {
  const OBJ = '0-wus-d11-0123456789abcdef0123456789abcdef';
  const URL_ = `https://us-prod.asyncgw.teams.microsoft.com/v1/objects/${OBJ}/views/transcript`;

  it('fetches the WebVTT off the Teams gateway with the bearer', async () => {
    const fetchImpl: FetchMock = vi.fn(
      async () => new Response('WEBVTT\n\n00:00:01.000 --> 00:00:02.000\n<v A>hi</v>\n', { status: 200, headers: { 'content-type': 'text/vtt' } }),
    );
    await expect(client(fetchImpl).fetchTranscript(OBJ)).resolves.toMatch(/^WEBVTT/);
    expect(urlOf(fetchImpl, 0)).toBe(URL_);
    expect(headersOf(fetchImpl, 0).get('authorization')).toMatch(/^Bearer /);
  });

  it.each(['../x', 'https://evil.com/x', '0-wus-d11-abc', ''])('refuses object id %j without sending anything', async (id) => {
    const fetchImpl: FetchMock = vi.fn(async () => new Response('x'));
    await expect(client(fetchImpl).fetchTranscript(id)).rejects.toBeInstanceOf(McpToolError);
    expect(fetchImpl).not.toHaveBeenCalled();
  });

  it('says the transcript has expired or was removed on a 404', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => new Response('', { status: 404 }));
    const err = (await client(fetchImpl).fetchTranscript(OBJ).catch((e: unknown) => e)) as McpToolError;
    expect(err).toBeInstanceOf(McpToolError);
    expect(err.status).toBe(404);
    expect(err.message).toMatch(/no longer|expired|not available/i);
  });

  it('refuses something that is not a transcript', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => new Response('<html>', { status: 200, headers: { 'content-type': 'text/html' } }));
    await expect(client(fetchImpl).fetchTranscript(OBJ)).rejects.toBeInstanceOf(McpToolError);
  });

  it('refuses a transcript over 20 MB', async () => {
    const big = new Uint8Array(20 * 1024 * 1024 + 1);
    const fetchImpl: FetchMock = vi.fn(async () => new Response(big, { status: 200, headers: { 'content-type': 'text/vtt' } }));
    await expect(client(fetchImpl).fetchTranscript(OBJ)).rejects.toBeInstanceOf(McpToolError);
  });
});

describe('fetchImage', () => {
  const IMG = 'https://us-api.asm.skype.com/v1/objects/0-abc-123/views/imgo';

  it('fetches an asm.skype.com image with the bearer and returns its bytes', async () => {
    const fetchImpl: FetchMock = vi.fn(
      async () =>
        new Response(new Uint8Array([0xff, 0xd8, 0xff]), {
          status: 200,
          headers: { 'content-type': 'image/jpeg' },
        }),
    );
    const img = await client(fetchImpl).fetchImage(IMG);
    expect(img.mimeType).toBe('image/jpeg');
    expect(Buffer.isBuffer(img.data)).toBe(true);
    expect([...img.data]).toEqual([0xff, 0xd8, 0xff]);
    expect(urlOf(fetchImpl, 0)).toBe(IMG);
    expect(headersOf(fetchImpl, 0).get('authorization')).toMatch(/^Bearer /);
  });

  it.each([
    'https://evil.com/v1/objects/x/views/imgo',
    'https://asm.skype.com.evil.com/v1/objects/x/views/imgo',
    'http://us-api.asm.skype.com/v1/objects/x/views/imgo',
    'https://asm.skype.com/v1/objects/x/views/imgo',
    'not a url',
  ])('refuses %s without sending anything', async (url) => {
    const capture = vi.fn(async () => jwt());
    const fetchImpl: FetchMock = vi.fn(async () => new Response('x'));
    await expect(client(fetchImpl, capture).fetchImage(url)).rejects.toBeInstanceOf(McpToolError);
    expect(fetchImpl).not.toHaveBeenCalled();
  });

  it('refuses an image over 5 MB', async () => {
    const big = new Uint8Array(5 * 1024 * 1024 + 1);
    const fetchImpl: FetchMock = vi.fn(
      async () => new Response(big, { status: 200, headers: { 'content-type': 'image/png' } }),
    );
    await expect(client(fetchImpl).fetchImage(IMG)).rejects.toBeInstanceOf(McpToolError);
  });

  it('names the image host and the network cause when the request never got a response', async () => {
    const cause = Object.assign(new Error('getaddrinfo ENOTFOUND in-api.asm.skype.com'), { code: 'ENOTFOUND' });
    const fetchImpl: FetchMock = vi.fn(async () => {
      throw new TypeError('fetch failed', { cause });
    });
    const err = await client(fetchImpl)
      .fetchImage('https://in-api.asm.skype.com/v1/objects/0-sin-d3-abc/views/imgo')
      .catch((e: unknown) => e);
    expect(err).toBeInstanceOf(McpToolError);
    expect((err as McpToolError).message).toMatch(/in-api\.asm\.skype\.com.*ENOTFOUND/);
    expect((err as McpToolError).message).not.toContain('/v1/objects');
    expect((err as McpToolError).kind).toBe('transport');
    expect((err as McpToolError).hint).toMatch(/DNS|VPN/);
  });

  describe('gateway fallback', () => {
    const GATEWAY = 'https://us-prod.asyncgw.teams.microsoft.com/v1/objects/0-sin-d3-abc/views/imgo';
    const SIN = 'https://in-api.asm.skype.com/v1/objects/0-sin-d3-abc/views/imgo';
    const reset = () =>
      new TypeError('fetch failed', {
        cause: Object.assign(new Error('Client network socket disconnected before secure TLS connection was established'), {
          code: 'ECONNRESET',
        }),
      });

    it('retries the same object through the Teams gateway when the image store cannot be reached', async () => {
      const fetchImpl: FetchMock = vi.fn(async (input) => {
        if (String(input).includes('.asm.skype.com')) throw reset();
        return new Response(new Uint8Array([0xff, 0xd8]), { headers: { 'content-type': 'image/jpeg' } });
      });
      const img = await client(fetchImpl).fetchImage(SIN);
      expect(img.mimeType).toBe('image/jpeg');
      expect([...img.data]).toEqual([0xff, 0xd8]);
      expect(urlOf(fetchImpl, 0)).toBe(SIN);
      expect(urlOf(fetchImpl, 1)).toBe(GATEWAY);
      expect(headersOf(fetchImpl, 1).get('authorization')).toMatch(/^Bearer /);
    });

    it('does not fall back on an answer from the image store, only on no answer', async () => {
      const fetchImpl: FetchMock = vi.fn(async () => new Response('gone', { status: 404 }));
      await expect(client(fetchImpl).fetchImage(SIN)).rejects.toMatchObject({ status: 404 });
      expect(fetchImpl).toHaveBeenCalledTimes(1);
    });

    it('names both hosts when the gateway cannot be reached either', async () => {
      const fetchImpl: FetchMock = vi.fn(async () => {
        throw reset();
      });
      const err = await client(fetchImpl).fetchImage(SIN).catch((e: unknown) => e);
      expect(err).toBeInstanceOf(McpToolError);
      expect((err as McpToolError).kind).toBe('transport');
      expect((err as McpToolError).message).toContain('in-api.asm.skype.com');
      expect((err as McpToolError).message).toContain('us-prod.asyncgw.teams.microsoft.com');
      expect(fetchImpl).toHaveBeenCalledTimes(2);
    });

    it('still refuses a gateway url handed in from message content', async () => {
      const fetchImpl: FetchMock = vi.fn(async () => new Response('x'));
      await expect(client(fetchImpl).fetchImage(GATEWAY)).rejects.toBeInstanceOf(McpToolError);
      expect(fetchImpl).not.toHaveBeenCalled();
    });
  });

  it('re-captures once on a 401 for an image too', async () => {
    const capture = vi.fn(async () => jwt());
    let n = 0;
    const fetchImpl: FetchMock = vi.fn(async () =>
      n++ === 0
        ? new Response('no', { status: 401 })
        : new Response(new Uint8Array([1]), { headers: { 'content-type': 'image/png' } }),
    );
    await expect(client(fetchImpl, capture).fetchImage(IMG)).resolves.toMatchObject({
      mimeType: 'image/png',
    });
    expect(capture).toHaveBeenCalledTimes(2);
  });
});

describe('meDisplayName', () => {
  it('reads the signed-in user name from the token name claim', async () => {
    const c = client(vi.fn(async () => jsonResponse({})), async () => jwt(3600, { oid: ME_OID, name: 'Me Myself' }));
    await expect(c.meDisplayName()).resolves.toBe('Me Myself');
  });

  it('is an empty string when the token carries no name', async () => {
    const c = client(vi.fn(async () => jsonResponse({})));
    await expect(c.meDisplayName()).resolves.toBe('');
  });
});

describe('getMessage', () => {
  it('GETs one message of the encoded conversation', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => jsonResponse(msg(1760000000000)));
    const m = await client(fetchImpl).getMessage('19:a b@thread.v2', '1760000000000');
    expect(m?.content).toBe('m1760000000000');
    expect(urlOf(fetchImpl, 0)).toBe(
      `${BASE}/users/ME/conversations/${encodeURIComponent('19:a b@thread.v2')}/messages/1760000000000`,
    );
    expect(fetchImpl.mock.calls[0]?.[1]?.method).toBe('GET');
  });

  it('is undefined for a 404', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => jsonResponse({}, 404));
    await expect(client(fetchImpl).getMessage('19:a@thread.v2', '1')).resolves.toBeUndefined();
  });

  it('still throws for other failures', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => jsonResponse({}, 500));
    await expect(client(fetchImpl).getMessage('19:a@thread.v2', '1')).rejects.toMatchObject({ status: 500 });
  });
});

describe('editMessage', () => {
  const BODY = { content: '<p>changed</p>', messagetype: 'RichText/Html' };

  it('PUTs the JSON body to the encoded message', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => new Response('', { status: 200 }));
    await client(fetchImpl).editMessage('19:a b@thread.v2', '1760000000000', BODY);
    expect(urlOf(fetchImpl, 0)).toBe(
      `${BASE}/users/ME/conversations/${encodeURIComponent('19:a b@thread.v2')}/messages/1760000000000`,
    );
    const init = fetchImpl.mock.calls[0]?.[1];
    expect(init?.method).toBe('PUT');
    expect(JSON.parse(String(init?.body))).toEqual(BODY);
  });

  it('reports a dropped connection as an unknown outcome', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => {
      throw new TypeError('fetch failed');
    });
    await expect(client(fetchImpl).editMessage('c', '1', BODY)).rejects.toBeInstanceOf(WriteOutcomeUnknownError);
  });

  it.each([400, 403, 404])('maps a %i refusal to a plain error with its status', async (status) => {
    const fetchImpl: FetchMock = vi.fn(async () => jsonResponse({}, status));
    const p = client(fetchImpl).editMessage('c', '1', BODY);
    await expect(p).rejects.toMatchObject({ status });
    await expect(p).rejects.not.toBeInstanceOf(WriteOutcomeUnknownError);
  });
});

describe('deleteMessage', () => {
  it('DELETEs the encoded message with no body', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => new Response('', { status: 200 }));
    await client(fetchImpl).deleteMessage('19:a b@thread.v2', '1760000000000');
    expect(urlOf(fetchImpl, 0)).toBe(
      `${BASE}/users/ME/conversations/${encodeURIComponent('19:a b@thread.v2')}/messages/1760000000000`,
    );
    const init = fetchImpl.mock.calls[0]?.[1];
    expect(init?.method).toBe('DELETE');
    expect(init?.body).toBeUndefined();
  });

  it('reports a dropped connection as an unknown outcome', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => {
      throw new TypeError('fetch failed');
    });
    await expect(client(fetchImpl).deleteMessage('c', '1')).rejects.toBeInstanceOf(WriteOutcomeUnknownError);
  });

  it.each([400, 403, 404])('maps a %i refusal to a plain error with its status', async (status) => {
    const fetchImpl: FetchMock = vi.fn(async () => jsonResponse({}, status));
    const p = client(fetchImpl).deleteMessage('c', '1');
    await expect(p).rejects.toMatchObject({ status });
    await expect(p).rejects.not.toBeInstanceOf(WriteOutcomeUnknownError);
  });
});

describe('sendMessage', () => {
  const BODY = { content: '<p>hi</p>', clientmessageid: '1234567890123456789' };

  function created(id = '1760000999999'): Response {
    return new Response('', {
      status: 201,
      headers: { location: `${BASE}/users/ME/conversations/19%3Aa%40thread.v2/messages/${id}` },
    });
  }

  it('POSTs the JSON body to the encoded conversation and returns the new id from Location', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => created());
    const res = await client(fetchImpl).sendMessage('19:a@thread.v2', BODY);
    expect(res).toEqual({ id: '1760000999999' });
    expect(urlOf(fetchImpl, 0)).toBe(`${BASE}/users/ME/conversations/${encodeURIComponent('19:a@thread.v2')}/messages`);
    const init = fetchImpl.mock.calls[0]?.[1];
    expect(init?.method).toBe('POST');
    expect(JSON.parse(String(init?.body))).toEqual(BODY);
    const h = headersOf(fetchImpl, 0);
    expect(h.get('content-type')).toBe('application/json');
    expect(h.get('authorization')).toMatch(/^Bearer /);
    expect(h.get('behavioroverride')).toBe('redirectAs404');
  });

  it('encodes a channel thread target (id;messageid=root) as one path segment', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => created());
    await client(fetchImpl).sendMessage('19:c@thread.tacv2;messageid=1760000000000', BODY);
    expect(urlOf(fetchImpl, 0)).toBe(
      `${BASE}/users/ME/conversations/${encodeURIComponent('19:c@thread.tacv2;messageid=1760000000000')}/messages`,
    );
  });

  it('has no id when the response carries no Location', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => new Response('', { status: 201 }));
    await expect(client(fetchImpl).sendMessage('c', BODY)).resolves.toEqual({});
  });

  it('re-captures once and replays once on a 401 (the first POST was refused, not accepted)', async () => {
    const capture = vi.fn(async () => jwt());
    let n = 0;
    const fetchImpl: FetchMock = vi.fn(async () => (n++ === 0 ? jsonResponse({}, 401) : created()));
    await expect(client(fetchImpl, capture).sendMessage('c', BODY)).resolves.toEqual({ id: '1760000999999' });
    expect(fetchImpl).toHaveBeenCalledTimes(2);
  });

  it('reports a dropped connection after sending as an unknown outcome, never a plain error', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => {
      throw new TypeError('fetch failed');
    });
    const p = client(fetchImpl).sendMessage('c', BODY);
    await expect(p).rejects.toBeInstanceOf(WriteOutcomeUnknownError);
    await expect(p).rejects.toMatchObject({ outcomeUnknown: true, timedOut: false });
  });

  it('reports a timeout as an unknown outcome', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => {
      throw new RequestTimeoutError('Teams', 60_000);
    });
    await expect(client(fetchImpl).sendMessage('c', BODY)).rejects.toMatchObject({
      outcomeUnknown: true,
      timedOut: true,
    });
  });

  it.each([400, 403, 404, 429])('maps a %i refusal to a plain McpToolError with its status', async (status) => {
    const fetchImpl: FetchMock = vi.fn(async () => jsonResponse({}, status));
    const p = client(fetchImpl).sendMessage('c', BODY);
    await expect(p).rejects.toMatchObject({ status });
    await expect(p).rejects.not.toBeInstanceOf(WriteOutcomeUnknownError);
  });

  it.each([500, 502, 503, 504])('reports a %i after sending as an unknown outcome, never a plain error', async (status) => {
    const fetchImpl: FetchMock = vi.fn(async () => jsonResponse({}, status));
    let err: unknown;
    try {
      await client(fetchImpl).sendMessage('c', BODY);
    } catch (e) {
      err = e;
    }
    expect(err).toBeInstanceOf(WriteOutcomeUnknownError);
    const e = err as WriteOutcomeUnknownError;
    expect(e).toMatchObject({ outcomeUnknown: true, timedOut: false, method: 'POST' });
    expect(writeOutcomeStatus(e)).toBe(status);
    expect(e.hint).toMatch(/check the conversation/i);
    // Exactly one POST: a 5xx is never replayed.
    expect(fetchImpl).toHaveBeenCalledTimes(1);
  });

  it('reports a 5xx on the post-401 replay as an unknown outcome too', async () => {
    let n = 0;
    const fetchImpl: FetchMock = vi.fn(async () => jsonResponse({}, n++ === 0 ? 401 : 503));
    const p = client(fetchImpl).sendMessage('c', BODY);
    await expect(p).rejects.toBeInstanceOf(WriteOutcomeUnknownError);
    expect(fetchImpl).toHaveBeenCalledTimes(2);
  });

  it('has no status on an unknown outcome caused by a dropped connection', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => {
      throw new TypeError('fetch failed');
    });
    const err = await client(fetchImpl)
      .sendMessage('c', BODY)
      .catch((e: unknown) => e);
    expect(writeOutcomeStatus(err as WriteOutcomeUnknownError)).toBeUndefined();
  });
});

describe('setReaction / removeReaction', () => {
  const CONV = '19:a@thread.v2';
  const PROPS_URL = `${BASE}/users/ME/conversations/${encodeURIComponent(CONV)}/messages/1760000000000/properties?name=emotions`;

  it('PUTs the emotions property with the key and the reaction time', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => new Response('', { status: 200 }));
    await client(fetchImpl).setReaction(CONV, '1760000000000', 'like', 1_760_000_123_456);
    expect(urlOf(fetchImpl, 0)).toBe(PROPS_URL);
    const init = fetchImpl.mock.calls[0]?.[1];
    expect(init?.method).toBe('PUT');
    expect(JSON.parse(String(init?.body))).toEqual({ emotions: { key: 'like', value: 1_760_000_123_456 } });
    expect(headersOf(fetchImpl, 0).get('content-type')).toBe('application/json');
  });

  it('DELETEs the same property with just the key to remove', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => new Response(null, { status: 204 }));
    await client(fetchImpl).removeReaction(CONV, '1760000000000', 'heart');
    expect(urlOf(fetchImpl, 0)).toBe(PROPS_URL);
    const init = fetchImpl.mock.calls[0]?.[1];
    expect(init?.method).toBe('DELETE');
    expect(JSON.parse(String(init?.body))).toEqual({ emotions: { key: 'heart' } });
  });

  it('maps a 4xx to a plain McpToolError with its status', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => jsonResponse({}, 404));
    const p = client(fetchImpl).setReaction(CONV, '1', 'like');
    await expect(p).rejects.toMatchObject({ status: 404 });
    await expect(p).rejects.not.toBeInstanceOf(WriteOutcomeUnknownError);
  });

  it.each([
    ['PUT', (c: ChatServiceClient) => c.setReaction(CONV, '1', 'like')],
    ['DELETE', (c: ChatServiceClient) => c.removeReaction(CONV, '1', 'like')],
  ] as const)('reports a 503 on the %s as an unknown outcome pointing at the message', async (method, call) => {
    const fetchImpl: FetchMock = vi.fn(async () => jsonResponse({}, 503));
    const err = await call(client(fetchImpl)).catch((e: unknown) => e);
    expect(err).toBeInstanceOf(WriteOutcomeUnknownError);
    expect(err).toMatchObject({ method });
    expect(writeOutcomeStatus(err as WriteOutcomeUnknownError)).toBe(503);
    expect((err as WriteOutcomeUnknownError).hint).toMatch(/check the message/i);
  });

  it('reports a timeout as an unknown outcome too — the change may have landed', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => {
      throw new RequestTimeoutError('Teams', 60_000);
    });
    await expect(client(fetchImpl).setReaction(CONV, '1', 'like')).rejects.toMatchObject({
      outcomeUnknown: true,
      timedOut: true,
    });
  });
});

describe('setConsumptionHorizon', () => {
  const CONV = '19:a@thread.v2';
  const URL_ = `${BASE}/users/ME/conversations/${encodeURIComponent(CONV)}/properties?name=consumptionhorizon`;

  it('PUTs the consumptionhorizon property as "<id>;<client ms>;<id>"', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => new Response('', { status: 200 }));
    await client(fetchImpl).setConsumptionHorizon(CONV, '1760000000000', 1_760_000_123_456);
    expect(urlOf(fetchImpl, 0)).toBe(URL_);
    const init = fetchImpl.mock.calls[0]?.[1];
    expect(init?.method).toBe('PUT');
    expect(JSON.parse(String(init?.body))).toEqual({ consumptionhorizon: '1760000000000;1760000123456;1760000000000' });
    expect(headersOf(fetchImpl, 0).get('content-type')).toBe('application/json');
  });

  it('encodes the self-chat id as one path segment', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => new Response(null, { status: 204 }));
    await client(fetchImpl).setConsumptionHorizon('48:notes', '1');
    expect(urlOf(fetchImpl, 0)).toBe(`${BASE}/users/ME/conversations/48%3Anotes/properties?name=consumptionhorizon`);
  });

  it('maps a 4xx to a plain McpToolError with its status', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => jsonResponse({}, 403));
    const p = client(fetchImpl).setConsumptionHorizon(CONV, '1');
    await expect(p).rejects.toMatchObject({ status: 403 });
    await expect(p).rejects.not.toBeInstanceOf(WriteOutcomeUnknownError);
  });

  it('reports a 5xx as an unknown outcome pointing at the read marker', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => jsonResponse({}, 502));
    const err = await client(fetchImpl)
      .setConsumptionHorizon(CONV, '1')
      .catch((e: unknown) => e);
    expect(err).toBeInstanceOf(WriteOutcomeUnknownError);
    expect(err).toMatchObject({ method: 'PUT' });
    expect(writeOutcomeStatus(err as WriteOutcomeUnknownError)).toBe(502);
    expect((err as WriteOutcomeUnknownError).hint).toMatch(/read marker/i);
  });

  it('reports a timeout as an unknown outcome too', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => {
      throw new RequestTimeoutError('Teams', 60_000);
    });
    await expect(client(fetchImpl).setConsumptionHorizon(CONV, '1')).rejects.toMatchObject({
      outcomeUnknown: true,
      timedOut: true,
    });
  });
});

describe('group-chat threads', () => {
  const CONV = '19:a b@thread.v2';
  const THREAD_URL = `${BASE}/threads/${encodeURIComponent(CONV)}`;
  const MRI = '8:orgid:00000000-0000-0000-0000-0000000000c3';
  const MEMBER_URL = `${THREAD_URL}/members/${encodeURIComponent(MRI)}`;

  describe('getThread', () => {
    it('GETs the encoded thread with the msnp24Equivalent view and returns its topic and members', async () => {
      const thread = {
        id: CONV,
        properties: { topic: 'Project Falcon', threadType: 'chat' },
        members: [
          { id: MRI, type: 'ThreadMember', role: 'User' },
          { id: `8:orgid:${ME_OID}`, type: 'ThreadMember', role: 'Admin' },
        ],
      };
      const fetchImpl: FetchMock = vi.fn(async () => jsonResponse(thread));
      const t = await client(fetchImpl).getThread(CONV);
      expect(urlOf(fetchImpl, 0)).toBe(`${THREAD_URL}?view=msnp24Equivalent`);
      expect(fetchImpl.mock.calls[0]?.[1]?.method).toBe('GET');
      expect(t.properties?.topic).toBe('Project Falcon');
      expect(t.members?.map((m) => [m.id, m.role])).toEqual([
        [MRI, 'User'],
        [`8:orgid:${ME_OID}`, 'Admin'],
      ]);
    });

    it('maps a failure to an McpToolError with its status', async () => {
      const fetchImpl: FetchMock = vi.fn(async () => jsonResponse({}, 403));
      await expect(client(fetchImpl).getThread(CONV)).rejects.toMatchObject({ status: 403 });
    });
  });

  describe('setTopic', () => {
    it('PUTs { topic } to the thread topic property', async () => {
      const fetchImpl: FetchMock = vi.fn(async () => jsonResponse({}));
      await client(fetchImpl).setTopic(CONV, 'New name');
      expect(urlOf(fetchImpl, 0)).toBe(`${THREAD_URL}/properties?name=topic`);
      const init = fetchImpl.mock.calls[0]?.[1];
      expect(init?.method).toBe('PUT');
      expect(JSON.parse(String(init?.body))).toEqual({ topic: 'New name' });
      expect(headersOf(fetchImpl, 0).get('content-type')).toBe('application/json');
    });
  });

  describe('addMember', () => {
    it('PUTs { role: "User" } to the encoded member by default', async () => {
      const fetchImpl: FetchMock = vi.fn(async () => jsonResponse({}));
      await client(fetchImpl).addMember(CONV, MRI);
      expect(urlOf(fetchImpl, 0)).toBe(MEMBER_URL);
      const init = fetchImpl.mock.calls[0]?.[1];
      expect(init?.method).toBe('PUT');
      expect(JSON.parse(String(init?.body))).toEqual({ role: 'User' });
    });

    it('PUTs the role it is given', async () => {
      const fetchImpl: FetchMock = vi.fn(async () => jsonResponse({}));
      await client(fetchImpl).addMember(CONV, MRI, 'Admin');
      expect(JSON.parse(String(fetchImpl.mock.calls[0]?.[1]?.body))).toEqual({ role: 'Admin' });
    });
  });

  describe('removeMember', () => {
    it('DELETEs the encoded member with no body and no content-type', async () => {
      const fetchImpl: FetchMock = vi.fn(async () => new Response('', { status: 200 }));
      await client(fetchImpl).removeMember(CONV, MRI);
      expect(urlOf(fetchImpl, 0)).toBe(MEMBER_URL);
      const init = fetchImpl.mock.calls[0]?.[1];
      expect(init?.method).toBe('DELETE');
      expect(init?.body).toBeUndefined();
      expect(headersOf(fetchImpl, 0).get('content-type')).toBeNull();
      expect(headersOf(fetchImpl, 0).get('authorization')).toMatch(/^Bearer /);
    });
  });

  it.each([
    ['PUT', (c: ChatServiceClient) => c.setTopic(CONV, 'x')],
    ['PUT', (c: ChatServiceClient) => c.addMember(CONV, MRI)],
    ['DELETE', (c: ChatServiceClient) => c.removeMember(CONV, MRI)],
  ] as const)('reports a 503 on a %s as an unknown outcome pointing at the chat', async (method, call) => {
    const fetchImpl: FetchMock = vi.fn(async () => jsonResponse({}, 503));
    const err = await call(client(fetchImpl)).catch((e: unknown) => e);
    expect(err).toBeInstanceOf(WriteOutcomeUnknownError);
    expect(err).toMatchObject({ method });
    expect(writeOutcomeStatus(err as WriteOutcomeUnknownError)).toBe(503);
    expect((err as WriteOutcomeUnknownError).hint).toMatch(/check the chat/i);
    expect(fetchImpl).toHaveBeenCalledTimes(1);
  });

  it.each([
    (c: ChatServiceClient) => c.setTopic(CONV, 'x'),
    (c: ChatServiceClient) => c.addMember(CONV, MRI),
    (c: ChatServiceClient) => c.removeMember(CONV, MRI),
  ])('maps a 4xx to a plain McpToolError with its status (%#)', async (call) => {
    const fetchImpl: FetchMock = vi.fn(async () => jsonResponse({}, 403));
    const p = call(client(fetchImpl));
    await expect(p).rejects.toMatchObject({ status: 403 });
    await expect(p).rejects.not.toBeInstanceOf(WriteOutcomeUnknownError);
  });

  it('reports a timeout as an unknown outcome', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => {
      throw new RequestTimeoutError('Teams', 60_000);
    });
    await expect(client(fetchImpl).removeMember(CONV, MRI)).rejects.toMatchObject({ outcomeUnknown: true, timedOut: true });
  });
});

describe('createGroupChat', () => {
  const ME = `8:orgid:${ME_OID}`;
  const A = '8:orgid:00000000-0000-0000-0000-0000000000c3';
  const B = '8:orgid:00000000-0000-0000-0000-0000000000c4';
  const NEW = '19:0123abcd@thread.v2';

  function created(location: string | null = `${BASE}/threads/${NEW}`, status = 201): Response {
    return new Response('{}', { status, headers: location !== null ? { location } : {} });
  }

  it('POSTs /threads with the user first, everyone Admin, and the topic; returns the id from Location', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => created());
    const res = await client(fetchImpl).createGroupChat([A, B], 'Project Falcon');
    expect(res).toEqual({ id: NEW });
    expect(urlOf(fetchImpl, 0)).toBe(`${BASE}/threads`);
    const init = fetchImpl.mock.calls[0]?.[1];
    expect(init?.method).toBe('POST');
    expect(JSON.parse(String(init?.body))).toEqual({
      members: [
        { id: ME, role: 'Admin' },
        { id: A, role: 'Admin' },
        { id: B, role: 'Admin' },
      ],
      properties: { threadType: 'chat', topic: 'Project Falcon', fixedRoster: false, uniquerosterthread: false },
    });
    expect(headersOf(fetchImpl, 0).get('content-type')).toBe('application/json');
    expect(headersOf(fetchImpl, 0).get('authorization')).toMatch(/^Bearer /);
  });

  it.each([undefined, ''])('sends no topic property when the topic is %j', async (topic) => {
    const fetchImpl: FetchMock = vi.fn(async () => created());
    await client(fetchImpl).createGroupChat([A, B], topic);
    const body = JSON.parse(String(fetchImpl.mock.calls[0]?.[1]?.body)) as { properties: Record<string, unknown> };
    expect(body.properties).toEqual({ threadType: 'chat', fixedRoster: false, uniquerosterthread: false });
  });

  it('does not list the signed-in user twice when they are passed too (ignoring case)', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => created());
    await client(fetchImpl).createGroupChat([ME.toUpperCase(), A, B]);
    const body = JSON.parse(String(fetchImpl.mock.calls[0]?.[1]?.body)) as { members: { id: string }[] };
    expect(body.members.map((m) => m.id)).toEqual([ME, A, B]);
  });

  it('decodes a URL-encoded id in Location', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => created(`${BASE}/threads/${encodeURIComponent(NEW)}`));
    await expect(client(fetchImpl).createGroupChat([A, B])).resolves.toEqual({ id: NEW });
  });

  it('accepts a 200 with a Location as well as a 201', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => created(`${BASE}/threads/${NEW}/`, 200));
    await expect(client(fetchImpl).createGroupChat([A, B])).resolves.toEqual({ id: NEW });
  });

  it.each([null, `${BASE}/threads/`, 'not a url at all', `${BASE}/threads/%E0%A4%A`])(
    'refuses a success with no usable Location (%j), saying the chat was probably created',
    async (location) => {
      const fetchImpl: FetchMock = vi.fn(async () => created(location));
      const err = await client(fetchImpl)
        .createGroupChat([A, B])
        .catch((e: unknown) => e);
      expect(err).toBeInstanceOf(McpToolError);
      expect(err).not.toBeInstanceOf(WriteOutcomeUnknownError);
      expect((err as McpToolError).message).toMatch(/probably created/i);
      expect((err as McpToolError).message).toMatch(/id/i);
      expect((err as McpToolError).hint).toMatch(/teams_list_conversations/);
    },
  );

  it.each([500, 502, 503, 504])('reports a %i as an unknown outcome: a chat may already exist', async (status) => {
    const fetchImpl: FetchMock = vi.fn(async () => jsonResponse({}, status));
    const err = await client(fetchImpl)
      .createGroupChat([A, B])
      .catch((e: unknown) => e);
    expect(err).toBeInstanceOf(WriteOutcomeUnknownError);
    expect(err).toMatchObject({ method: 'POST' });
    expect(writeOutcomeStatus(err as WriteOutcomeUnknownError)).toBe(status);
    expect((err as WriteOutcomeUnknownError).hint).toMatch(/may already have been created/i);
    expect((err as WriteOutcomeUnknownError).hint).toMatch(/teams_list_conversations/);
    expect(fetchImpl).toHaveBeenCalledTimes(1);
  });

  it('reports a dropped connection or a timeout as an unknown outcome', async () => {
    const dropped: FetchMock = vi.fn(async () => {
      throw new TypeError('fetch failed');
    });
    await expect(client(dropped).createGroupChat([A, B])).rejects.toMatchObject({ outcomeUnknown: true, timedOut: false });
    const slow: FetchMock = vi.fn(async () => {
      throw new RequestTimeoutError('Teams', 60_000);
    });
    await expect(client(slow).createGroupChat([A, B])).rejects.toMatchObject({ outcomeUnknown: true, timedOut: true });
  });

  it.each([400, 403, 404])('maps a %i refusal to a plain McpToolError with its status', async (status) => {
    const fetchImpl: FetchMock = vi.fn(async () => jsonResponse({}, status));
    const p = client(fetchImpl).createGroupChat([A, B]);
    await expect(p).rejects.toMatchObject({ status });
    await expect(p).rejects.not.toBeInstanceOf(WriteOutcomeUnknownError);
  });
});

describe('createOneOnOneChat', () => {
  const ME = `8:orgid:${ME_OID}`;
  const PEER_OID = '00000000-0000-0000-0000-000000000003';
  const PEER = `8:orgid:${PEER_OID}`;
  /** The two object ids in sorted order, whoever asks. */
  const ID = `19:${PEER_OID}_${ME_OID}@unq.gbl.spaces`;

  it('POSTs a fixed, unique-roster thread with both people as Admin', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => new Response('{}', { status: 201, headers: { location: `${BASE}/threads/${ID}` } }));
    await expect(client(fetchImpl).createOneOnOneChat(PEER)).resolves.toEqual({ id: ID });
    expect(urlOf(fetchImpl, 0)).toBe(`${BASE}/threads`);
    expect(JSON.parse(String(fetchImpl.mock.calls[0]?.[1]?.body))).toEqual({
      members: [
        { id: ME, role: 'Admin' },
        { id: PEER, role: 'Admin' },
      ],
      properties: { threadType: 'chat', fixedRoster: true, uniquerosterthread: true },
    });
  });

  it('falls back to the id the two people determine when Location is missing', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => new Response('{}', { status: 201 }));
    await expect(client(fetchImpl).createOneOnOneChat(PEER)).resolves.toEqual({ id: ID });
  });

  it('reports a 5xx as an unknown outcome and a 403 as a refusal', async () => {
    await expect(client(vi.fn(async () => jsonResponse({}, 502))).createOneOnOneChat(PEER)).rejects.toBeInstanceOf(WriteOutcomeUnknownError);
    await expect(client(vi.fn(async () => jsonResponse({}, 403))).createOneOnOneChat(PEER)).rejects.toMatchObject({ status: 403 });
  });
});

describe('ensureToken', () => {
  it('captures a token without making any API request', async () => {
    const fetchImpl: FetchMock = vi.fn();
    const capture = vi.fn(async () => jwt(5400));
    const c = client(fetchImpl, capture);

    await c.ensureToken();

    expect(capture).toHaveBeenCalledTimes(1);
    expect(fetchImpl).not.toHaveBeenCalled();
    expect(c.tokenExpiresAt()).not.toBeNull();
  });

  it('raises the deferred configuration error when no credential is configured', async () => {
    const c = new ChatServiceClient({ env: env({ TEAMS_DISABLE_FETCHPROXY: '1' }) });
    await expect(c.ensureToken()).rejects.toThrow(/No Teams credential is configured/);
  });
});

describe('the Activity feed conversation', () => {
  it('reads 48:notifications by its encoded id, like any conversation', async () => {
    const fetchImpl: FetchMock = vi.fn(async () => jsonResponse({ messages: [msg(5)] }));
    await client(fetchImpl).getMessages('48:notifications', { max: 10 });
    expect(urlOf(fetchImpl, 0)).toContain('/users/ME/conversations/48%3Anotifications/messages?');
  });
});

describe('token status and priming (teams_token_status)', () => {
  it('reports no token held, without capturing, when nothing is cached', () => {
    const capture = vi.fn(async () => jwt());
    const status = client(vi.fn(), capture).tokenStatus();
    expect(status).toMatchObject({ source: 'browser capture', held: false, expires_at: null, minutes_remaining: null });
    expect(capture).not.toHaveBeenCalled();
  });

  it('reports a token read from the disk cache by a previous run, without capturing', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'teams-status-'));
    const file = join(dir, 'token.json');
    const e = { TEAMS_TOKEN_FILE: file };
    const first = new ChatServiceClient({ env: e, captureToken: async () => jwt(7200), fetchImpl: (async () => jsonResponse({ conversations: [] })) as unknown as typeof fetch });
    await first.listConversations();

    const capture = vi.fn(async () => jwt());
    const second = new ChatServiceClient({ env: e, captureToken: capture });
    const status = second.tokenStatus();
    expect(status.held).toBe(true);
    expect(status.from).toBe('disk cache');
    expect(status.minutes_remaining).toBeGreaterThanOrEqual(118);
    expect(capture).not.toHaveBeenCalled();
    expect(JSON.stringify(status)).not.toMatch(/eyJ|\.x"/);
  });

  it('reports an expired cached token as not held, with when it expired', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'teams-status-'));
    const e = { TEAMS_TOKEN_FILE: join(dir, 'token.json') };
    const first = new ChatServiceClient({ env: e, captureToken: async () => jwt(60), fetchImpl: (async () => jsonResponse({ conversations: [] })) as unknown as typeof fetch });
    await first.listConversations();
    vi.useFakeTimers({ now: Date.now() + 3_600_000 });
    try {
      const status = new ChatServiceClient({ env: e, captureToken: async () => jwt() }).tokenStatus();
      expect(status.held).toBe(false);
      expect(status.expired_at).not.toBeNull();
    } finally {
      vi.useRealTimers();
    }
  });

  it('primes with the longer window it is given, and reports the token held afterwards', async () => {
    const capture = vi.fn(async (_windowMs?: number) => jwt(3600));
    const c = new ChatServiceClient({ env: env(), captureToken: capture });
    await c.ensureToken({ windowMs: 120_000 });
    expect(capture).toHaveBeenCalledWith(120_000);
    expect(c.tokenStatus()).toMatchObject({ held: true, from: 'memory' });
    // The ordinary window again for the next capture.
    await c.ensureToken();
    expect(capture).toHaveBeenCalledTimes(1);
  });

  it('turns a failed capture into a TokenCaptureError carrying its step, and records it', async () => {
    const c = client(vi.fn(), async () => {
      throw new Error('could not capture a Teams token from the browser (timeout — nothing matched). x');
    });
    const err = await c.ensureToken().catch((e: unknown) => e);
    expect(err).toBeInstanceOf(TokenCaptureError);
    expect((err as TokenCaptureError).code).toBe('no_request_seen');
    expect(c.tokenStatus().last_capture).toMatchObject({ ok: false, code: 'token_no_request_seen' });
  });

  it('nudges a local install once per capture, and never when a capture is injected without one', async () => {
    const nudge = vi.fn(async () => true);
    const c = new ChatServiceClient({ env: env(), captureToken: async () => jwt(), nudge });
    await c.ensureToken();
    expect(nudge).toHaveBeenCalledTimes(1);
  });

  it('reports a directly supplied token as TEAMS_ACCESS_TOKEN with its JWT expiry', () => {
    const c = new ChatServiceClient({ env: env({ TEAMS_ACCESS_TOKEN: jwt(1800) }), captureToken: vi.fn() });
    const s = c.tokenStatus();
    expect(s).toMatchObject({ source: 'TEAMS_ACCESS_TOKEN', held: true, from: 'TEAMS_ACCESS_TOKEN' });
    expect(s.minutes_remaining).toBeGreaterThanOrEqual(29);
  });
});
