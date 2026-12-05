import { describe, expect, it, vi, beforeEach } from 'vitest';
import { McpToolError } from '@chrischall/mcp-utils';

const captureRequestHeader = vi.fn();
const download = vi.fn();
const start = vi.fn(async () => {});
const close = vi.fn(async () => {});
const createFetchproxyTransport = vi.fn((_opts: Record<string, unknown>) => ({
  start,
  close,
  server: { captureRequestHeader, download },
}));

vi.mock('@chrischall/mcp-utils/fetchproxy', async (importOriginal) => {
  const real = await importOriginal<typeof import('@chrischall/mcp-utils/fetchproxy')>();
  return { ...real, createFetchproxyTransport };
});

const {
  isSharePointHost,
  captureHostFor,
  captureSharePointTokenViaFetchproxy,
  downloadSharePointFileViaBrowser,
  SHAREPOINT_TRUST_DOMAINS,
} = await import('../src/sharepoint-auth.js');

const { bridgeCaptureDecls } = await import('../src/bridge-scope.js');

// Opaque filler: long enough to pass the length guard, never a real token.
const FAKE_TOKEN = 'x'.repeat(200);

// An opaque tenant host that follows the real `*-my.sharepoint.com` shape
// without naming a real tenant.
const HOST = 'contoso-my.sharepoint.com';

beforeEach(() => {
  captureRequestHeader.mockReset();
  download.mockReset();
  start.mockClear();
  close.mockClear();
  createFetchproxyTransport.mockClear();
});

describe('isSharePointHost', () => {
  it('accepts concrete *.sharepoint.com tenant subdomains', () => {
    expect(isSharePointHost('transunion-my.sharepoint.com')).toBe(true);
    expect(isSharePointHost('transunion.sharepoint.com')).toBe(true);
    expect(isSharePointHost('transunionind-my.sharepoint.com')).toBe(true);
    // Case is normalised.
    expect(isSharePointHost('Contoso-MY.SharePoint.com')).toBe(true);
  });

  it('rejects non-SharePoint and spoofed hosts', () => {
    expect(isSharePointHost('evil.com')).toBe(false);
    expect(isSharePointHost('sharepoint.com.evil.com')).toBe(false);
    expect(isSharePointHost('sharepoint.com')).toBe(false);
    expect(isSharePointHost('graph.microsoft.com')).toBe(false);
    expect(isSharePointHost('')).toBe(false);
  });
});

describe('captureHostFor', () => {
  it('derives the -my OneDrive host for a tenant-root (team-site) host', () => {
    // The browser authenticates the -my host, not the root, and the -my token
    // reads root files too (verified live 2026-10-11).
    expect(captureHostFor('transunion.sharepoint.com')).toBe('transunion-my.sharepoint.com');
    expect(captureHostFor('Contoso.SharePoint.com')).toBe('contoso-my.sharepoint.com');
  });

  it('leaves a -my host (incl. a region OneDrive) unchanged', () => {
    expect(captureHostFor('transunion-my.sharepoint.com')).toBe('transunion-my.sharepoint.com');
    expect(captureHostFor('transunionind-my.sharepoint.com')).toBe('transunionind-my.sharepoint.com');
  });

  it('always returns a host that isSharePointHost accepts', () => {
    for (const h of ['transunion.sharepoint.com', 'transunion-my.sharepoint.com', 'contoso.sharepoint.com']) {
      expect(isSharePointHost(captureHostFor(h))).toBe(true);
    }
  });
});

describe('trust scope', () => {
  it('trusts the broad sharepoint.com domain (covers every tenant host)', () => {
    expect(SHAREPOINT_TRUST_DOMAINS).toEqual(['teams.cloud.microsoft', 'sharepoint.com', 'substrate.office.com']);
  });
});

describe('captureSharePointTokenViaFetchproxy', () => {
  it('captures the authorization header for the given host and returns the bare token', async () => {
    captureRequestHeader.mockResolvedValue(`Bearer ${FAKE_TOKEN}`);

    await expect(captureSharePointTokenViaFetchproxy(HOST)).resolves.toBe(FAKE_TOKEN);

    expect(start).toHaveBeenCalledTimes(1);
    expect(captureRequestHeader).toHaveBeenCalledTimes(1);
    expect(captureRequestHeader).toHaveBeenCalledWith(
      expect.objectContaining({
        host: HOST,
        path: '/*',
        headerName: 'authorization',
        timeoutMs: 30_000,
      }),
    );
    const opts = createFetchproxyTransport.mock.calls[0][0] as {
      domains: string[];
      port: number | undefined;
      capabilities: string[];
      captureHeaders: unknown[];
    };
    // The trust scope is the broad family domain, but the capture decl is the
    // concrete host (HOSTNAME_RE rejects a wildcard capture host).
    expect(opts.domains).toEqual(['teams.cloud.microsoft', 'sharepoint.com', 'substrate.office.com']);
    // No port when TEAMS_WS_PORT is unset: @fetchproxy/server then applies
    // FETCHPROXY_WS_PORT ?? 37149 itself.
    expect(opts.port).toBeUndefined();
    expect([...opts.capabilities].sort()).toEqual(['capture_request_header', 'download', 'fetch']);
    // The whole bridge scope plus the host about to be captured (bridge-scope.ts).
    expect(opts.captureHeaders).toEqual(bridgeCaptureDecls([HOST]));
    expect(close).toHaveBeenCalledTimes(1);
  });

  it('refuses a non-SharePoint host before touching the bridge', async () => {
    await expect(captureSharePointTokenViaFetchproxy('evil.com')).rejects.toThrow(/sharepoint\.com/i);
    expect(createFetchproxyTransport).not.toHaveBeenCalled();
    expect(captureRequestHeader).not.toHaveBeenCalled();
  });

  it('derives the bridge deadline from the default 30s capture window', async () => {
    captureRequestHeader.mockResolvedValue(FAKE_TOKEN);
    await captureSharePointTokenViaFetchproxy(HOST, {});

    const opts = createFetchproxyTransport.mock.calls[0][0] as {
      fetchTimeoutMs: number;
      captureWindowMs: number;
    };
    expect(opts.fetchTimeoutMs).toBe(45_000);
    expect(opts.captureWindowMs).toBe(30_000);
  });

  it('honours TEAMS_CAPTURE_TIMEOUT in the capture window AND the bridge deadline', async () => {
    captureRequestHeader.mockResolvedValue(FAKE_TOKEN);
    await captureSharePointTokenViaFetchproxy(HOST, { TEAMS_CAPTURE_TIMEOUT: '120' });

    expect(captureRequestHeader).toHaveBeenCalledWith(expect.objectContaining({ timeoutMs: 120_000 }));
    const opts = createFetchproxyTransport.mock.calls[0][0] as {
      fetchTimeoutMs: number;
      captureWindowMs: number;
    };
    expect(opts.fetchTimeoutMs).toBe(135_000);
    expect(opts.captureWindowMs).toBe(120_000);
  });

  it('strips the Bearer prefix from the captured header', async () => {
    captureRequestHeader.mockResolvedValue(`  Bearer   ${FAKE_TOKEN}  `);
    await expect(captureSharePointTokenViaFetchproxy(HOST)).resolves.toBe(FAKE_TOKEN);
  });

  it('rejects a header too short to be a token, naming the host to open', async () => {
    captureRequestHeader.mockResolvedValue('Bearer short');

    const err = await captureSharePointTokenViaFetchproxy(HOST).catch((e: Error) => e);
    expect((err as Error).message).toMatch(/too short/);
    expect((err as Error).message).toMatch(new RegExp(HOST.replace(/\./g, '\\.')));
    expect(close).toHaveBeenCalledTimes(1);
  });

  it('rejects a capture that returned no header', async () => {
    captureRequestHeader.mockResolvedValue(undefined);
    await expect(captureSharePointTokenViaFetchproxy(HOST)).rejects.toThrow(/no header/);
  });

  it('wraps a capture failure with guidance to open the file or reload Teams', async () => {
    captureRequestHeader.mockRejectedValue(new Error('timed out'));
    const err = await captureSharePointTokenViaFetchproxy(HOST).catch((e: Error) => e);
    expect((err as Error).message).toMatch(/timed out/);
    // The token is captured off an authenticated SharePoint request the browser
    // makes — opening the file, or the Teams tab loading — so the hint points at
    // both, and notes a local install usually downloads with no token at all.
    expect((err as Error).message).toMatch(/open the file/i);
    expect((err as Error).message).toMatch(/reload your Teams tab/i);
    expect((err as Error).message).toMatch(new RegExp(HOST.replace(/\./g, '\\.')));
  });

  it('surfaces the token even when closing the transport fails', async () => {
    captureRequestHeader.mockResolvedValue(FAKE_TOKEN);
    close.mockRejectedValueOnce(new Error('already closed'));
    await expect(captureSharePointTokenViaFetchproxy(HOST)).resolves.toBe(FAKE_TOKEN);
  });
});

// Seen live 2026-11-09: the first file from a colleague's OneDrive region host
// widens the declared scope, the extension queues a scope-update offer in its
// popup, and refuses the capture meanwhile. The bridge's own advice ("revoke
// and re-pair") is heavier than the fix: approve the queued offer.
describe('a SharePoint host the bridge has not granted yet', () => {
  /** The extension's refusal, as @fetchproxy/server types it. */
  const scopeRefusal = () =>
    Object.assign(
      new Error(
        '(host, path, headerName) not in declared captureHeaders — the declared scope changed since you paired, ' +
          'so the extension is refusing the request. Revoke this MCP in the ContextMint Bridge extension popup, then re-run.',
      ),
      { name: 'FetchproxyScopeError' },
    );

  it('says to approve the pending scope update in the extension popup, not to revoke', async () => {
    captureRequestHeader.mockRejectedValueOnce(scopeRefusal());
    const err = (await captureSharePointTokenViaFetchproxy(HOST, {}).catch((e: unknown) => e)) as McpToolError;

    expect(err).toBeInstanceOf(McpToolError);
    expect(err.message).toContain(HOST);
    expect(err.hint).toContain(HOST);
    expect(err.hint).toMatch(/approve/i);
    expect(err.hint).toMatch(/ContextMint Bridge/);
    expect(err.hint).not.toMatch(/revoke/i);
  });

  it('leaves any other capture failure as the plain error it was', async () => {
    // Persistent so the retry (one extra attempt on a plain timeout) also fails.
    captureRequestHeader.mockRejectedValue(new Error('timed out'));
    const err = (await captureSharePointTokenViaFetchproxy(HOST, {}).catch((e: unknown) => e)) as Error;

    expect(err).not.toBeInstanceOf(McpToolError);
    expect(err.message).toMatch(/timed out/);
  });
});

describe('capture retry and audience hardening', () => {
  /** A JWT whose payload carries `aud`. Signature is irrelevant — only `aud` is read. */
  const jwtWithAud = (aud: unknown): string => {
    const b64 = (o: unknown) => Buffer.from(JSON.stringify(o)).toString('base64url');
    // Pad the signature segment so the whole token clears the length guard.
    return `${b64({ alg: 'none' })}.${b64({ aud })}.${'x'.repeat(200)}`;
  };

  it('retries once on a plain capture timeout and returns the token the second time', async () => {
    captureRequestHeader.mockRejectedValueOnce(new Error('timed out')).mockResolvedValueOnce(`Bearer ${FAKE_TOKEN}`);

    await expect(captureSharePointTokenViaFetchproxy(HOST, {})).resolves.toBe(FAKE_TOKEN);
    expect(captureRequestHeader).toHaveBeenCalledTimes(2);
  });

  it('does NOT retry a bridge scope refusal — it will not get better in a second window', async () => {
    const scopeRefusal = Object.assign(new Error('scope changed'), { name: 'FetchproxyScopeError' });
    captureRequestHeader.mockRejectedValueOnce(scopeRefusal).mockResolvedValueOnce(`Bearer ${FAKE_TOKEN}`);

    await expect(captureSharePointTokenViaFetchproxy(HOST, {})).rejects.toBeInstanceOf(McpToolError);
    expect(captureRequestHeader).toHaveBeenCalledTimes(1);
  });

  it('accepts a token whose audience is the SharePoint resource GUID', async () => {
    captureRequestHeader.mockResolvedValue(`Bearer ${jwtWithAud('00000003-0000-0ff1-ce00-000000000000')}`);
    await expect(captureSharePointTokenViaFetchproxy(HOST, {})).resolves.toContain('.');
  });

  it('accepts a token whose audience names a SharePoint host', async () => {
    captureRequestHeader.mockResolvedValue(`Bearer ${jwtWithAud(`https://${HOST}`)}`);
    await expect(captureSharePointTokenViaFetchproxy(HOST, {})).resolves.toContain('.');
  });

  it('rejects a decodable token whose audience is plainly not SharePoint, before caching it', async () => {
    captureRequestHeader.mockResolvedValue(`Bearer ${jwtWithAud('https://graph.microsoft.com')}`);
    const err = (await captureSharePointTokenViaFetchproxy(HOST, {}).catch((e: unknown) => e)) as McpToolError;
    expect(err).toBeInstanceOf(McpToolError);
    expect(err.message).toMatch(/audience is not SharePoint/i);
  });

  it('accepts the v1 resource form of the SharePoint audience (GUID/host@tenant)', async () => {
    captureRequestHeader.mockResolvedValue(
      `Bearer ${jwtWithAud(`00000003-0000-0ff1-ce00-000000000000/${HOST}@11111111-2222-3333-4444-555555555555`)}`,
    );
    await expect(captureSharePointTokenViaFetchproxy(HOST, {})).resolves.toContain('.');
  });

  // #141: the guard must reject the other Office services' tokens — above all
  // Substrate's, which this server captures itself.
  it.each(['https://substrate.office.com', 'https://outlook.office.com', 'https://evil.example/sharepoint', 'https://sharepoint.com.evil.example'])(
    'rejects a token whose audience is %s',
    async (aud) => {
      captureRequestHeader.mockResolvedValue(`Bearer ${jwtWithAud(aud)}`);
      const err = (await captureSharePointTokenViaFetchproxy(HOST, {}).catch((e: unknown) => e)) as McpToolError;
      expect(err).toBeInstanceOf(McpToolError);
      expect(err.message).toMatch(/audience is not SharePoint/i);
    },
  );

  it('accepts an opaque (non-JWT) token rather than guessing its audience', async () => {
    captureRequestHeader.mockResolvedValue(`Bearer ${FAKE_TOKEN}`);
    await expect(captureSharePointTokenViaFetchproxy(HOST, {})).resolves.toBe(FAKE_TOKEN);
  });
});

describe('capturing from several granted hosts', () => {
  it('waits on every host it is given and returns whichever the page calls first', async () => {
    const OTHER = 'contosoind-my.sharepoint.com';
    captureRequestHeader.mockImplementation(async ({ host }: { host: string }) =>
      host === OTHER ? `Bearer ${FAKE_TOKEN}` : new Promise(() => {}),
    );
    await expect(captureSharePointTokenViaFetchproxy([HOST, OTHER], {})).resolves.toBe(FAKE_TOKEN);

    const hosts = captureRequestHeader.mock.calls.map(([d]) => (d as { host: string }).host).sort();
    expect(hosts).toEqual([OTHER, HOST].sort());
    const hello = createFetchproxyTransport.mock.calls.at(-1)![0] as { captureHeaders: { host: string }[] };
    expect(hello.captureHeaders.map((d) => d.host)).toEqual(expect.arrayContaining([HOST, OTHER]));
  });
});

// Every download opens its own transport on the one bridge port and closes it
// when done. Two at once in one process collided: the first close() tore down
// the port the second was still using ("the MCP process holding the bridge
// port exited while this request was in flight"), so a parallel fetch of two
// attachments lost one to the ~30s token fallback (seen live 2026-11-30).
describe('downloadSharePointFileViaBrowser, concurrently', () => {
  const URL_A = `https://${HOST}/personal/u/Documents/a.png`;
  const URL_B = `https://${HOST}/personal/u/Documents/b.png`;

  it('runs one browser download at a time, never two transports open at once', async () => {
    let open = 0;
    let maxOpen = 0;
    start.mockImplementation(async () => {
      open += 1;
      maxOpen = Math.max(maxOpen, open);
    });
    close.mockImplementation(async () => {
      open -= 1;
    });
    download.mockImplementation(async () => {
      await new Promise((r) => setTimeout(r, 5));
      return { path: '/tmp/x', bytes: 1, mime: 'image/png' };
    });

    const results = await Promise.all([
      downloadSharePointFileViaBrowser(URL_A, {}),
      downloadSharePointFileViaBrowser(URL_B, {}),
      downloadSharePointFileViaBrowser(URL_A, {}),
    ]);

    expect(results).toHaveLength(3);
    expect(download).toHaveBeenCalledTimes(3);
    expect(maxOpen).toBe(1);
    start.mockImplementation(async () => {});
    close.mockImplementation(async () => {});
  });

  it('a failed download does not hold up the next one', async () => {
    download.mockRejectedValueOnce(new Error('download interrupted: NETWORK_FAILED'));
    download.mockResolvedValueOnce({ path: '/tmp/y', bytes: 2 });

    const [a, b] = await Promise.allSettled([
      downloadSharePointFileViaBrowser(URL_A, {}),
      downloadSharePointFileViaBrowser(URL_B, {}),
    ]);

    expect(a.status).toBe('rejected');
    expect(b).toEqual({ status: 'fulfilled', value: { path: '/tmp/y', bytes: 2 } });
  });
});
