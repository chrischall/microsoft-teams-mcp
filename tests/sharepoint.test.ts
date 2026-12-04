import { mkdtempSync, writeFileSync, existsSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { McpToolError } from '@chrischall/mcp-utils';
import { SharePointClient } from '../src/sharepoint.js';

/**
 * A JWT carrying `exp`. The signature is irrelevant — `decodeJwtExp` only reads
 * the payload. Opaque filler, never a real token.
 */
function jwt(secondsFromNow = 3000): string {
  const b64 = (o: unknown) => Buffer.from(JSON.stringify(o)).toString('base64url');
  return `${b64({ alg: 'none' })}.${b64({ exp: Math.floor(Date.now() / 1000) + secondsFromNow })}.x`;
}

/**
 * Test env. Every client gets an EXPLICIT env with the cache off — otherwise it
 * defaults on and resolves to the developer's real `~/.microsoft-teams-mcp`.
 */
function env(overrides: Record<string, string> = {}): NodeJS.ProcessEnv {
  // TEAMS_OPEN_SIGNIN_TAB off: no test may open a real browser tab. The
  // sign-in-tab suite injects its own opener.
  return { TEAMS_TOKEN_CACHE: 'false', TEAMS_OPEN_SIGNIN_TAB: 'false', ...overrides };
}

type FetchMock = ReturnType<typeof vi.fn<(input: RequestInfo | URL, init?: RequestInit) => Promise<Response>>>;

function client(
  fetchImpl: FetchMock,
  capture: (hosts: string[]) => Promise<string> = async () => jwt(),
  knownHosts: string[] = [],
  // Default to "no browser download" so these tests exercise the bearer path.
  // The browser-first path has its own suite below.
  browserDownload: (objectUrl: string) => Promise<{ path: string; bytes: number; mime?: string } | null> = async () =>
    null,
) {
  return new SharePointClient({
    env: env(),
    captureToken: capture,
    knownHosts: () => knownHosts,
    browserDownload,
    fetchImpl: fetchImpl as unknown as typeof fetch,
  });
}

function urlOf(mock: FetchMock, n: number): string {
  return String(mock.mock.calls[n]?.[0]);
}

function headersOf(mock: FetchMock, n: number): Headers {
  return new Headers(mock.mock.calls[n]?.[1]?.headers);
}

/** The unpadded base64url share id the client must build, derived independently. */
function shareOf(url: string): string {
  const b64 = Buffer.from(url, 'utf8')
    .toString('base64')
    .replace(/=+$/, '')
    .replace(/\+/g, '-')
    .replace(/\//g, '_');
  return `u!${b64}`;
}

// Opaque fillers — never a real tenant host or a real file name.
const HOST = 'contoso-my.sharepoint.com';
const OBJECT_URL = `https://${HOST}/personal/user_contoso_com/Documents/report.pdf`;
const DOWNLOAD_URL = 'https://cdn.example.test/blob?sig=opaque-presigned-token';

function jsonResponse(body: unknown, status = 200): Response {
  return new Response(JSON.stringify(body), { status, headers: { 'content-type': 'application/json' } });
}

function driveItem(downloadUrl = DOWNLOAD_URL, extra: Record<string, unknown> = {}): Response {
  return jsonResponse({ id: 'item-opaque', size: 3, '@content.downloadUrl': downloadUrl, ...extra });
}

function bytesResponse(bytes: number[], contentType = 'image/png', status = 200): Response {
  return new Response(new Uint8Array(bytes), { status, headers: { 'content-type': contentType } });
}

/** A fetch that answers the driveItem call then the download-url call in order. */
function twoStep(meta: Response, payload: Response): FetchMock {
  return vi.fn(async (input) => (String(input).includes('/_api/v2.1/shares/') ? meta : payload));
}

describe('SharePointClient.downloadFile', () => {
  it('builds the v2.1 shares driveItem URL with the unpadded base64url of the objectUrl', async () => {
    const fetchImpl = twoStep(driveItem(), bytesResponse([0x89, 0x50, 0x4e]));
    await client(fetchImpl).downloadFile(OBJECT_URL, 25 * 1024 * 1024);
    expect(urlOf(fetchImpl, 0)).toBe(
      `https://${HOST}/_api/v2.1/shares/${shareOf(OBJECT_URL)}/driveItem?$select=id,size,@content.downloadUrl`,
    );
  });

  it('sends the bearer on the driveItem call and NO authorization on the download-url call', async () => {
    const token = jwt();
    const fetchImpl = twoStep(driveItem(), bytesResponse([1, 2, 3]));
    await client(fetchImpl, async () => token).downloadFile(OBJECT_URL, 25 * 1024 * 1024);

    const authed = headersOf(fetchImpl, 0);
    expect(authed.get('authorization')).toBe(`Bearer ${token}`);
    expect(authed.get('behavioroverride')).toBe('redirectAs404');

    // The pre-signed CDN link must never carry the SharePoint bearer.
    expect(urlOf(fetchImpl, 1)).toBe(DOWNLOAD_URL);
    expect(headersOf(fetchImpl, 1).get('authorization')).toBeNull();
    expect(fetchImpl.mock.calls[1]?.[1]?.redirect).toBe('follow');
  });

  it('returns the mime type (without params), the bytes and their length', async () => {
    const fetchImpl = twoStep(driveItem(), bytesResponse([0xff, 0xd8, 0xff], 'image/png; charset=binary'));
    const out = await client(fetchImpl).downloadFile(OBJECT_URL, 25 * 1024 * 1024);
    expect(out.mimeType).toBe('image/png');
    expect(Buffer.isBuffer(out.data)).toBe(true);
    expect([...out.data]).toEqual([0xff, 0xd8, 0xff]);
    expect(out.size).toBe(3);
  });

  it.each([
    'https://evil.com/personal/x/Documents/report.pdf',
    'https://sharepoint.com/personal/x/Documents/report.pdf',
    'https://contoso-my.sharepoint.com.evil.com/x/report.pdf',
    'http://contoso-my.sharepoint.com/x/report.pdf',
    'not a url',
  ])('refuses %s before any fetch', async (bad) => {
    const fetchImpl: FetchMock = vi.fn(async () => bytesResponse([1]));
    await expect(client(fetchImpl).downloadFile(bad, 25 * 1024 * 1024)).rejects.toBeInstanceOf(McpToolError);
    expect(fetchImpl).not.toHaveBeenCalled();
  });

  it('surfaces a 403 on the driveItem call as a forbidden McpToolError, with no second fetch', async () => {
    const fetchImpl = twoStep(jsonResponse({ error: 'denied' }, 403), bytesResponse([1]));
    const p = client(fetchImpl).downloadFile(OBJECT_URL, 25 * 1024 * 1024);
    await expect(p).rejects.toBeInstanceOf(McpToolError);
    await expect(p).rejects.toMatchObject({ status: 403 });
    expect(fetchImpl).toHaveBeenCalledTimes(1);
  });

  it('names the SharePoint host and the cause when the driveItem request never got a response', async () => {
    const cause = Object.assign(new Error('unable to get local issuer certificate'), {
      code: 'UNABLE_TO_GET_ISSUER_CERT_LOCALLY',
    });
    const fetchImpl = vi.fn(async () => {
      throw new TypeError('fetch failed', { cause });
    });
    const err = await client(fetchImpl).downloadFile(OBJECT_URL, 25 * 1024 * 1024).catch((e: unknown) => e);
    expect(err).toBeInstanceOf(McpToolError);
    expect((err as McpToolError).kind).toBe('transport');
    expect((err as McpToolError).message).toContain(new URL(OBJECT_URL).hostname);
    expect((err as McpToolError).message).toContain('UNABLE_TO_GET_ISSUER_CERT_LOCALLY');
    expect((err as McpToolError).hint).toContain('NODE_EXTRA_CA_CERTS');
  });

  it('maps a 404 on the driveItem call to a not-found McpToolError', async () => {
    const fetchImpl = twoStep(jsonResponse({}, 404), bytesResponse([1]));
    await expect(client(fetchImpl).downloadFile(OBJECT_URL, 25 * 1024 * 1024)).rejects.toMatchObject({ status: 404 });
  });

  it('passes maxBytes to the bounded read of the download url', async () => {
    // A body whose Content-Length exceeds the cap is refused by fetchBounded
    // before it is read — proving the cap reached the second GET.
    const tooBig = new Response(new Uint8Array(32), {
      status: 200,
      headers: { 'content-type': 'application/octet-stream', 'content-length': '32' },
    });
    const fetchImpl = twoStep(driveItem(), tooBig);
    await expect(client(fetchImpl).downloadFile(OBJECT_URL, 8)).rejects.toBeInstanceOf(McpToolError);
  });

  it('refuses a download url that is not https, before fetching it', async () => {
    const fetchImpl = twoStep(driveItem('http://cdn.example.test/blob'), bytesResponse([1]));
    await expect(client(fetchImpl).downloadFile(OBJECT_URL, 25 * 1024 * 1024)).rejects.toBeInstanceOf(McpToolError);
    expect(fetchImpl).toHaveBeenCalledTimes(1);
  });

  it('re-captures once and replays once on a 401 from the driveItem call', async () => {
    const capture = vi.fn(async () => jwt());
    let n = 0;
    const fetchImpl: FetchMock = vi.fn(async (input) => {
      if (String(input).includes('/_api/v2.1/shares/')) return n++ === 0 ? jsonResponse({}, 401) : driveItem();
      return bytesResponse([7]);
    });
    const out = await client(fetchImpl, capture).downloadFile(OBJECT_URL, 25 * 1024 * 1024);
    expect(out.size).toBe(1);
    expect(capture).toHaveBeenCalledTimes(2);
  });

  it('captures the token from the -my OneDrive host for a team-site (root) file', async () => {
    // The browser never authenticates a tenant-root host, but its `-my` token
    // reads root files — so a file on contoso.sharepoint.com must be fetched
    // with a token captured from contoso-my.sharepoint.com.
    const rootUrl = 'https://contoso.sharepoint.com/sites/Team/Shared Documents/deck.pptx';
    const capture = vi.fn(async () => jwt());
    const fetchImpl = twoStep(driveItem(), bytesResponse([1, 2]));
    await client(fetchImpl, capture).downloadFile(rootUrl, 25 * 1024 * 1024);
    // driveItem GET still targets the file's own host…
    expect(urlOf(fetchImpl, 0)).toContain('https://contoso.sharepoint.com/_api/v2.1/shares/');
    // …but the token was captured from the derived -my host.
    expect(capture).toHaveBeenCalledWith(['contoso-my.sharepoint.com']);
  });

  it('refuses an oversize file from the driveItem size, before streaming it', async () => {
    const fetchImpl = twoStep(driveItem(DOWNLOAD_URL, { size: 40 * 1024 * 1024 }), bytesResponse([1]));
    const p = client(fetchImpl).downloadFile(OBJECT_URL, 25 * 1024 * 1024);
    await expect(p).rejects.toBeInstanceOf(McpToolError);
    await expect(p).rejects.toMatchObject({ hint: expect.stringContaining('MB') });
    // Only the driveItem call ran — the content fetch was skipped.
    expect(fetchImpl).toHaveBeenCalledTimes(1);
  });

  // Verified live 2026-11-09: a token captured from one OneDrive host returned
  // 200 on the other OneDrive region and on the team-site root. Per-host
  // capture made every new host wait for the user to open a file from it.
  it('captures one token and uses it for every SharePoint host', async () => {
    const capture = vi.fn(async () => jwt());
    // Fresh responses per call — a `Response` body can only be read once.
    const fetchImpl: FetchMock = vi.fn(async (input) =>
      String(input).includes('/_api/v2.1/shares/') ? driveItem() : bytesResponse([1]),
    );
    const c = client(fetchImpl, capture);
    await c.downloadFile(OBJECT_URL, 25 * 1024 * 1024);
    await c.downloadFile('https://contosoind-my.sharepoint.com/personal/someone/Documents/other.pdf', 25 * 1024 * 1024);
    await c.downloadFile('https://contoso.sharepoint.com/sites/Team/Shared Documents/deck.pptx', 25 * 1024 * 1024);
    expect(capture).toHaveBeenCalledTimes(1);
    // Each driveItem GET still goes to its file's own host.
    expect(urlOf(fetchImpl, 2)).toContain('https://contosoind-my.sharepoint.com/_api/v2.1/shares/');
  });

  it('captures from the hosts the bridge already granted, not a new file host', async () => {
    // Declaring a new host would widen the bridge scope and be refused until
    // the user approves it; the granted hosts already yield a usable token.
    const capture = vi.fn(async () => jwt());
    const fetchImpl = twoStep(driveItem(), bytesResponse([1]));
    await client(fetchImpl, capture, ['contoso-my.sharepoint.com']).downloadFile(
      'https://contosoind-my.sharepoint.com/personal/someone/Documents/other.pdf',
      25 * 1024 * 1024,
    );
    expect(capture).toHaveBeenCalledWith(['contoso-my.sharepoint.com']);
  });
});

describe('SharePointClient browser-download path', () => {
  let dir: string;
  afterEach(() => {
    if (dir) rmSync(dir, { recursive: true, force: true });
  });

  /** A real temp file holding `bytes`, returned as a browser download. */
  function savedFile(bytes: number[], mime?: string): { path: string; bytes: number; mime?: string } {
    dir = mkdtempSync(join(tmpdir(), 'teams-sp-dl-'));
    const path = join(dir, 'download.bin');
    writeFileSync(path, Buffer.from(bytes));
    return { path, bytes: bytes.length, ...(mime !== undefined ? { mime } : {}) };
  }

  function clientWithBrowser(
    browserDownload: (objectUrl: string) => Promise<{ path: string; bytes: number; mime?: string } | null>,
    fetchImpl: FetchMock = vi.fn(async () => bytesResponse([9])),
  ) {
    return new SharePointClient({
      env: env(),
      captureToken: async () => jwt(),
      knownHosts: () => [],
      browserDownload,
      fetchImpl: fetchImpl as unknown as typeof fetch,
    });
  }

  it('returns the browser-downloaded bytes without ever touching the bearer fetch', async () => {
    const saved = savedFile([1, 2, 3, 4], 'application/vnd.ms-excel');
    const fetchImpl = vi.fn(async () => bytesResponse([0]));
    const out = await clientWithBrowser(async () => saved, fetchImpl).downloadFile(OBJECT_URL, 25 * 1024 * 1024);

    expect(out).toEqual({ mimeType: 'application/vnd.ms-excel', data: Buffer.from([1, 2, 3, 4]), size: 4 });
    expect(fetchImpl).not.toHaveBeenCalled();
  });

  it('deletes the temp file it read', async () => {
    const saved = savedFile([1, 2, 3]);
    await clientWithBrowser(async () => saved).downloadFile(OBJECT_URL, 25 * 1024 * 1024);
    expect(existsSync(saved.path)).toBe(false);
  });

  it('defaults the mime type when the browser reports none', async () => {
    const saved = savedFile([5, 6]);
    const out = await clientWithBrowser(async () => saved).downloadFile(OBJECT_URL, 25 * 1024 * 1024);
    expect(out.mimeType).toBe('application/octet-stream');
  });

  it('rejects an oversize file by its reported size, without reading or falling back', async () => {
    const saved = savedFile([1, 2, 3]);
    const over = { ...saved, bytes: 50 * 1024 * 1024 };
    const fetchImpl = vi.fn(async () => bytesResponse([0]));
    const p = clientWithBrowser(async () => over, fetchImpl).downloadFile(OBJECT_URL, 25 * 1024 * 1024);
    await expect(p).rejects.toThrow(/larger than/);
    expect(fetchImpl).not.toHaveBeenCalled();
    expect(existsSync(saved.path)).toBe(false);
  });

  it('falls back to the bearer path when the browser download is unavailable (null)', async () => {
    const fetchImpl = twoStep(driveItem(), bytesResponse([7, 7]));
    const out = await clientWithBrowser(async () => null, fetchImpl).downloadFile(OBJECT_URL, 25 * 1024 * 1024);
    expect(out.data).toEqual(Buffer.from([7, 7]));
    expect(String(fetchImpl.mock.calls[0][0])).toContain('/_api/v2.1/shares/');
  });

  // Live 2026-11-30: on a SharePoint host the browser holds no session for (a
  // region host like `{tenant}ind-my`), `?download=1` answers with the
  // federated sign-in interstitial instead of the file, and chrome.downloads
  // saves THAT. It must never be handed back as the file.
  const INTERSTITIAL =
    '<html><head><title>Working...</title></head><body><form method="POST" name="hiddenform" ' +
    'action="https://contoso-my.sharepoint.com/_forms/default.aspx"><input type="hidden" name="ear_jwe" value="x"/>' +
    '</form></body></html>';

  it('falls back to the bearer path when the browser saved the sign-in interstitial, not the file', async () => {
    const saved = savedFile([...Buffer.from(INTERSTITIAL)], 'text/html');
    const fetchImpl = twoStep(driveItem(), bytesResponse([0x89, 0x50, 0x4e, 0x47]));
    const out = await clientWithBrowser(async () => saved, fetchImpl).downloadFile(OBJECT_URL, 25 * 1024 * 1024);
    expect(out.data).toEqual(Buffer.from([0x89, 0x50, 0x4e, 0x47]));
    expect(String(fetchImpl.mock.calls[0][0])).toContain('/_api/v2.1/shares/');
    expect(existsSync(saved.path)).toBe(false);
  });

  it('recognises the interstitial even when the browser reports no mime type', async () => {
    const saved = savedFile([...Buffer.from(INTERSTITIAL)]);
    const fetchImpl = twoStep(driveItem(), bytesResponse([1]));
    const out = await clientWithBrowser(async () => saved, fetchImpl).downloadFile(OBJECT_URL, 25 * 1024 * 1024);
    expect(out.data).toEqual(Buffer.from([1]));
  });

  // Live 2026-11-30: a file the user cannot open by its direct url answers with
  // SharePoint's access-denied page — script-first, no <html> up front.
  const ACCESS_DENIED =
    '<script type="text/javascript">\r\n\tvar g_requestAccessContext = {"listItemId":1};</script>' +
    '<div id="AccessDenied">You need permission</div>';

  // The browser asked as the user's own account and was refused; the bearer
  // token is that same account, so trying it only burns a capture timeout.
  it('fails fast with a 403 when the browser saved an access-denied page — no token capture', async () => {
    const saved = savedFile([...Buffer.from(ACCESS_DENIED)], 'text/html');
    const fetchImpl = vi.fn(async () => bytesResponse([2]));
    const captureToken = vi.fn(async () => jwt());
    const c = new SharePointClient({
      env: env(),
      captureToken,
      knownHosts: () => [],
      browserDownload: async () => saved,
      fetchImpl: fetchImpl as unknown as typeof fetch,
    });
    const err = (await c.downloadFile(OBJECT_URL, 25 * 1024 * 1024).catch((e: unknown) => e)) as McpToolError;
    expect(err).toBeInstanceOf(McpToolError);
    expect(err.status).toBe(403);
    expect(captureToken).not.toHaveBeenCalled();
    expect(fetchImpl).not.toHaveBeenCalled();
    expect(existsSync(saved.path)).toBe(false);
  });

  const HTML_URL = OBJECT_URL.replace(/report\.pdf$/, 'notes.html');

  it('still returns a genuinely shared HTML file as the file', async () => {
    const page = '<html><head><title>Release notes</title></head><body><p>hi</p></body></html>';
    const saved = savedFile([...Buffer.from(page)], 'text/html');
    const fetchImpl = vi.fn(async () => bytesResponse([0]));
    const out = await clientWithBrowser(async () => saved, fetchImpl).downloadFile(HTML_URL, 25 * 1024 * 1024);
    expect(out.data.toString()).toBe(page);
    expect(fetchImpl).not.toHaveBeenCalled();
  });

  it('treats a shared .html file that is really the sign-in interstitial as not the file', async () => {
    const saved = savedFile([...Buffer.from(INTERSTITIAL)], 'text/html');
    const fetchImpl = twoStep(driveItem(), bytesResponse([3]));
    const out = await clientWithBrowser(async () => saved, fetchImpl).downloadFile(HTML_URL, 25 * 1024 * 1024);
    expect(out.data).toEqual(Buffer.from([3]));
  });

  it('falls back to the bearer path when the browser download throws', async () => {
    const fetchImpl = twoStep(driveItem(), bytesResponse([8]));
    const out = await clientWithBrowser(async () => {
      throw new Error('no chrome.downloads here');
    }, fetchImpl).downloadFile(OBJECT_URL, 25 * 1024 * 1024);
    expect(out.data).toEqual(Buffer.from([8]));
  });

  it('adds "approve the download grant" to the bearer error when the browser path was refused for a missing grant', async () => {
    const fetchImpl = twoStep(driveItem(), bytesResponse([1]));
    const c = new SharePointClient({
      env: env(),
      // The bearer capture fails (the flaky path), surfacing an McpToolError.
      captureToken: async () => {
        throw new McpToolError('could not capture a SharePoint token (timed out).', { hint: 'Reload Teams.' });
      },
      knownHosts: () => [],
      browserDownload: async () => {
        throw new Error('capability "download" not granted (declared: [fetch, capture_request_header])');
      },
      fetchImpl: fetchImpl as unknown as typeof fetch,
    });
    const err = (await c.downloadFile(OBJECT_URL, 25 * 1024 * 1024).catch((e: unknown) => e)) as McpToolError;
    expect(err).toBeInstanceOf(McpToolError);
    expect(err.hint).toMatch(/approve the ContextMint Bridge grant/i);
    // The original hint is preserved alongside the new advice.
    expect(err.hint).toMatch(/Reload Teams/);
  });

  it('does NOT add the grant advice when the browser path failed for an ordinary reason', async () => {
    const fetchImpl = twoStep(driveItem(), bytesResponse([1]));
    const c = new SharePointClient({
      env: env(),
      captureToken: async () => {
        throw new McpToolError('could not capture a SharePoint token (timed out).', { hint: 'Reload Teams.' });
      },
      knownHosts: () => [],
      browserDownload: async () => {
        throw new Error('no chrome.downloads in this browser');
      },
      fetchImpl: fetchImpl as unknown as typeof fetch,
    });
    const err = (await c.downloadFile(OBJECT_URL, 25 * 1024 * 1024).catch((e: unknown) => e)) as McpToolError;
    expect(err.hint).not.toMatch(/approve the ContextMint Bridge grant/i);
  });

  it('falls back to the bearer path when the saved file is not on this machine', async () => {
    const fetchImpl = twoStep(driveItem(), bytesResponse([3]));
    const out = await clientWithBrowser(async () => ({ path: '/no/such/teams-mcp/file.bin', bytes: 10 }), fetchImpl).downloadFile(
      OBJECT_URL,
      25 * 1024 * 1024,
    );
    expect(out.data).toEqual(Buffer.from([3]));
  });

  it('enforces the cap on the real length when the browser could not report the size', async () => {
    const saved = savedFile([1, 2, 3, 4, 5]);
    const unknownSize = { ...saved, bytes: 0 };
    await expect(clientWithBrowser(async () => unknownSize).downloadFile(OBJECT_URL, 3)).rejects.toThrow(/larger than/);
  });

  describe('opening a sign-in tab', () => {
    const PNG = [0x89, 0x50, 0x4e, 0x47];

    /** A browser download that answers each call with the next of `pages` (the last repeats). */
    function browserSequence(pages: Array<'sign-in' | 'access-denied' | number[]>) {
      let i = 0;
      return vi.fn(async () => {
        const p = pages[Math.min(i++, pages.length - 1)];
        if (p === 'sign-in') return savedFile([...Buffer.from(INTERSTITIAL)], 'text/html');
        if (p === 'access-denied') return savedFile([...Buffer.from(ACCESS_DENIED)], 'text/html');
        return savedFile(p, 'image/png');
      });
    }

    function clientWithTab(
      browserDownload: ReturnType<typeof browserSequence>,
      openInBrowser: ((url: string) => Promise<boolean>) | null,
      fetchImpl: FetchMock = twoStep(driveItem(), bytesResponse([9])),
      captureToken = vi.fn(async () => jwt()),
    ) {
      return new SharePointClient({
        env: env(),
        captureToken,
        knownHosts: () => [],
        browserDownload,
        openInBrowser,
        signInPollMs: 1,
        signInTimeoutMs: 5,
        sleep: async () => {},
        fetchImpl: fetchImpl as unknown as typeof fetch,
      });
    }

    it('opens the file in a browser tab on the sign-in page, then retries and returns the file', async () => {
      const browserDownload = browserSequence(['sign-in', 'sign-in', PNG]);
      const openInBrowser = vi.fn(async () => true);
      const fetchImpl = vi.fn(async () => bytesResponse([0]));
      const out = await clientWithTab(browserDownload, openInBrowser, fetchImpl).downloadFile(OBJECT_URL, 25 * 1024 * 1024);

      expect(out.data).toEqual(Buffer.from(PNG));
      expect(openInBrowser).toHaveBeenCalledTimes(1);
      expect(openInBrowser).toHaveBeenCalledWith(OBJECT_URL);
      expect(browserDownload).toHaveBeenCalledTimes(3);
      expect(fetchImpl).not.toHaveBeenCalled();
    });

    it('falls back to the bearer path when the session never appears within the wait', async () => {
      const browserDownload = browserSequence(['sign-in']);
      const openInBrowser = vi.fn(async () => true);
      const out = await clientWithTab(browserDownload, openInBrowser).downloadFile(OBJECT_URL, 25 * 1024 * 1024);

      expect(out.data).toEqual(Buffer.from([9]));
      expect(openInBrowser).toHaveBeenCalledTimes(1);
      // The first try, then a bounded number of retries (timeout / poll).
      expect(browserDownload.mock.calls.length).toBeLessThanOrEqual(1 + 5);
    });

    it('opens at most one tab per host, however many files on it hit the sign-in page', async () => {
      const browserDownload = browserSequence(['sign-in']);
      const openInBrowser = vi.fn(async () => true);
      const c = clientWithTab(browserDownload, openInBrowser, twoStep(driveItem(), bytesResponse([1])));
      await c.downloadFile(OBJECT_URL, 25 * 1024 * 1024);
      // A second file on the same host: the first tab did not bring a session,
      // and a second would not either. (Its bearer fallback outcome is not the point.)
      await c.downloadFile(OBJECT_URL.replace('report.pdf', 'other.pdf'), 25 * 1024 * 1024).catch(() => {});
      expect(openInBrowser).toHaveBeenCalledTimes(1);
    });

    it('lets concurrent downloads on the same host share the one tab, then retry', async () => {
      const browserDownload = browserSequence(['sign-in', 'sign-in', PNG]);
      const openInBrowser = vi.fn(async () => true);
      const c = clientWithTab(browserDownload, openInBrowser, vi.fn(async () => bytesResponse([0])));
      const [a, b] = await Promise.all([
        c.downloadFile(OBJECT_URL, 25 * 1024 * 1024),
        c.downloadFile(OBJECT_URL.replace('report.pdf', 'other.pdf'), 25 * 1024 * 1024),
      ]);
      expect(openInBrowser).toHaveBeenCalledTimes(1);
      expect(a.data).toEqual(Buffer.from(PNG));
      expect(b.data).toEqual(Buffer.from(PNG));
    });

    it('fails fast with a 403 when the retry shows the file is not shared with the account', async () => {
      const browserDownload = browserSequence(['sign-in', 'access-denied']);
      const openInBrowser = vi.fn(async () => true);
      const captureToken = vi.fn(async () => jwt());
      const err = (await clientWithTab(browserDownload, openInBrowser, undefined, captureToken)
        .downloadFile(OBJECT_URL, 25 * 1024 * 1024)
        .catch((e: unknown) => e)) as McpToolError;
      expect(err).toBeInstanceOf(McpToolError);
      expect(err.status).toBe(403);
      expect(captureToken).not.toHaveBeenCalled();
    });

    it('falls straight back to the bearer path when no tab can be opened', async () => {
      const browserDownload = browserSequence(['sign-in']);
      const openInBrowser = vi.fn(async () => false);
      const out = await clientWithTab(browserDownload, openInBrowser).downloadFile(OBJECT_URL, 25 * 1024 * 1024);
      expect(out.data).toEqual(Buffer.from([9]));
      expect(browserDownload).toHaveBeenCalledTimes(1);
    });

    it('never opens a tab with the feature off (null opener)', async () => {
      const browserDownload = browserSequence(['sign-in']);
      const out = await clientWithTab(browserDownload, null).downloadFile(OBJECT_URL, 25 * 1024 * 1024);
      expect(out.data).toEqual(Buffer.from([9]));
      expect(browserDownload).toHaveBeenCalledTimes(1);
    });

    it('never opens a tab for an access-denied page or a file that came back', async () => {
      const openInBrowser = vi.fn(async () => true);
      await clientWithTab(browserSequence([PNG]), openInBrowser).downloadFile(OBJECT_URL, 25 * 1024 * 1024);
      await clientWithTab(browserSequence(['access-denied']), openInBrowser)
        .downloadFile(OBJECT_URL, 25 * 1024 * 1024)
        .catch(() => {});
      expect(openInBrowser).not.toHaveBeenCalled();
    });
  });
});

describe('SharePointClient configuration', () => {
  it('does not throw with the bridge disabled, and defers a no_credential error to downloadFile', async () => {
    const c = new SharePointClient({ env: env({ TEAMS_DISABLE_FETCHPROXY: '1' }) });
    const p = c.downloadFile(OBJECT_URL, 25 * 1024 * 1024);
    await expect(p).rejects.toBeInstanceOf(McpToolError);
    await expect(p).rejects.toMatchObject({ kind: 'no_credential' });
  });

  it('reports whether it is configured', () => {
    expect(new SharePointClient({ env: env() }).isConfigured()).toBe(true);
    expect(new SharePointClient({ env: env({ TEAMS_DISABLE_FETCHPROXY: '1' }) }).isConfigured()).toBe(false);
  });
});

/**
 * A file over the read-into-memory cap is no longer fetched and thrown away
 * (51 MB xlsx, 2026-12-04: the browser saved it, the size check refused it,
 * the temp file was deleted — on every call). With `diskMaxBytes` the client
 * hands it back as a file on disk instead, in ONE fetch.
 */
describe('SharePointClient keeps a large file on disk (diskMaxBytes)', () => {
  let dir: string;
  const made: string[] = [];
  afterEach(() => {
    if (dir) rmSync(dir, { recursive: true, force: true });
    for (const p of made.splice(0)) rmSync(p, { force: true });
  });

  function savedFile(bytes: number[], mime?: string): { path: string; bytes: number; mime?: string } {
    dir = mkdtempSync(join(tmpdir(), 'teams-sp-big-'));
    const path = join(dir, 'download.bin');
    writeFileSync(path, Buffer.from(bytes));
    return { path, bytes: bytes.length, ...(mime !== undefined ? { mime } : {}) };
  }

  function c(
    browserDownload: (u: string) => Promise<{ path: string; bytes: number; mime?: string } | null>,
    fetchImpl: FetchMock = vi.fn(async () => bytesResponse([0])),
  ) {
    return new SharePointClient({
      env: env(),
      captureToken: async () => jwt(),
      knownHosts: () => [],
      browserDownload,
      fetchImpl: fetchImpl as unknown as typeof fetch,
    });
  }

  it('browser path: returns the saved file itself, unread and undeleted, when over maxBytes but within diskMaxBytes', async () => {
    const saved = savedFile([1, 2, 3, 4, 5], 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    const browserDownload = vi.fn(async () => saved);
    const fetchImpl = vi.fn(async () => bytesResponse([0]));
    const out = await c(browserDownload, fetchImpl).downloadFile(OBJECT_URL, 3, { diskMaxBytes: 10 });

    expect(out).toEqual({
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      path: saved.path,
      size: 5,
    });
    expect('data' in out).toBe(false);
    expect(existsSync(saved.path)).toBe(true);
    expect(browserDownload).toHaveBeenCalledTimes(1);
    expect(fetchImpl).not.toHaveBeenCalled();
  });

  it('browser path: still returns bytes in memory when the file fits maxBytes', async () => {
    const saved = savedFile([1, 2]);
    const out = await c(async () => saved).downloadFile(OBJECT_URL, 3, { diskMaxBytes: 10 });
    expect(out).toMatchObject({ data: Buffer.from([1, 2]), size: 2 });
    expect(existsSync(saved.path)).toBe(false);
  });

  it('browser path: refuses past diskMaxBytes with a too_large error naming both sizes', async () => {
    const saved = savedFile([1, 2, 3]);
    const over = { ...saved, bytes: 60 * 1024 * 1024 };
    const err = await c(async () => over)
      .downloadFile(OBJECT_URL, 25 * 1024 * 1024, { diskMaxBytes: 50 * 1024 * 1024 })
      .catch((e: unknown) => e);
    expect(err).toBeInstanceOf(McpToolError);
    expect((err as McpToolError).kind).toBe('too_large');
    expect((err as McpToolError).message).toMatch(/60 MB.*50 MB/);
    expect(existsSync(saved.path)).toBe(false);
  });

  it('browser path: a sign-in page saved in place of a large file is still recognised (head sniffed from disk)', async () => {
    const page = Array.from(Buffer.from('<html><body><form action="/_forms/default.aspx"></form></body></html>'));
    const saved = savedFile(page, 'text/html');
    // Over maxBytes so it would be kept on disk — but it is a page, not the file.
    const fetchImpl = twoStep(driveItem(DOWNLOAD_URL, { size: 2 }), bytesResponse([7, 7]));
    const out = await c(async () => saved, fetchImpl).downloadFile(OBJECT_URL, 4, { diskMaxBytes: 1000 });
    expect(out).toMatchObject({ data: Buffer.from([7, 7]) });
  });

  it('bearer path: streams a file over maxBytes straight to a temp file, in one content fetch', async () => {
    const payload = Array.from({ length: 64 }, (_, i) => i);
    const fetchImpl = twoStep(driveItem(DOWNLOAD_URL, { size: payload.length }), bytesResponse(payload, 'application/zip'));
    const out = await c(async () => null, fetchImpl).downloadFile(OBJECT_URL, 10, { diskMaxBytes: 1000 });

    expect(out).toMatchObject({ mimeType: 'application/zip', size: 64 });
    const path = (out as { path: string }).path;
    made.push(path);
    const { readFileSync } = await import('node:fs');
    expect(readFileSync(path)).toEqual(Buffer.from(payload));
    const contentFetches = fetchImpl.mock.calls.filter(([u]) => !String(u).includes('/_api/v2.1/shares/'));
    expect(contentFetches).toHaveLength(1);
  });

  it('bearer path: refuses before fetching content when the driveItem size is past diskMaxBytes', async () => {
    const fetchImpl = twoStep(driveItem(DOWNLOAD_URL, { size: 5000 }), bytesResponse([1]));
    const err = await c(async () => null, fetchImpl)
      .downloadFile(OBJECT_URL, 10, { diskMaxBytes: 1000 })
      .catch((e: unknown) => e);
    expect((err as McpToolError).kind).toBe('too_large');
    const contentFetches = fetchImpl.mock.calls.filter(([u]) => !String(u).includes('/_api/v2.1/shares/'));
    expect(contentFetches).toHaveLength(0);
  });
});

/**
 * On a hosted install the browser saves the file on the USER's machine, which
 * the server can never read — so the browser path only ever cost one wasted
 * full download per call before falling back. Hosted goes straight to bearer.
 */
describe('SharePointClient on a hosted install', () => {
  it('never asks the browser to download (its saved file is unreachable from the host)', async () => {
    const browserDownload = vi.fn(async () => ({ path: '/nowhere/download.bin', bytes: 3 }));
    const fetchImpl = twoStep(driveItem(), bytesResponse([1, 2, 3]));
    const c = new SharePointClient({
      env: env({ MCP_DATA_DIR: '/data' }),
      captureToken: async () => jwt(),
      knownHosts: () => [],
      browserDownload,
      fetchImpl: fetchImpl as unknown as typeof fetch,
    });
    const out = await c.downloadFile(OBJECT_URL, 25 * 1024 * 1024);
    expect(out).toMatchObject({ data: Buffer.from([1, 2, 3]) });
    expect(browserDownload).not.toHaveBeenCalled();
  });
});

/** Auto-review #166: the client's too-large hint is shown by teams_export_messages too, which has no max_bytes. */
describe('SharePointClient too-large hint', () => {
  it('names no teams_get_attachment-only argument (export shows it too)', async () => {
    const fetchImpl = twoStep(driveItem(DOWNLOAD_URL, { size: 5000 }), bytesResponse([1]));
    const err = (await client(fetchImpl).downloadFile(OBJECT_URL, 10).catch((e: unknown) => e)) as McpToolError;
    expect(err.kind).toBe('too_large');
    expect(err.hint ?? '').not.toMatch(/max_bytes|save: true|TEAMS_MAX_DOWNLOAD_BYTES/);
  });
});
