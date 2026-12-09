import { describe, expect, it, vi } from 'vitest';
import { McpToolError } from '@chrischall/mcp-utils';
import {
  CHAT_FILES_FOLDER,
  channelDestination,
  CHUNK_BYTES,
  filesProperty,
  oneDriveDestination,
  SharePointUploader,
  SIMPLE_UPLOAD_MAX,
  type SharePointRequester,
  type UploadedFile,
} from '../src/file-upload.js';
import { SharePointClient } from '../src/sharepoint.js';
import type { RawConversation } from '../src/chatsvc.js';

const MY = 'contoso-my.sharepoint.com';
const DRIVE_WEB = `https://${MY}/personal/me_contoso_com/Documents`;
const SITE = `https://${MY}/personal/me_contoso_com`;
const UNIQUE = '0a1b2c3d-0000-4000-8000-00000000abcd';

const json = (status: number, body: unknown) => ({ status, body: JSON.stringify(body) });

/** A requester that answers by URL pattern and records every call. */
function fakeSp(routes: Array<[RegExp, (init: { method: string; body?: unknown }) => { status: number; body: string }]>) {
  const calls: Array<{ url: string; method: string; body?: unknown; headers?: Record<string, string> }> = [];
  const spRequest = vi.fn(async (url: string, init: { method: string; headers?: Record<string, string>; body?: Uint8Array | string }) => {
    calls.push({ url, method: init.method, body: init.body, ...(init.headers ? { headers: init.headers } : {}) });
    const hit = routes.find(([re]) => re.test(`${init.method} ${url}`));
    if (!hit) return { status: 599, body: '' };
    return hit[1](init);
  });
  const sp: SharePointRequester = { spRequest, grantedScopes: async () => 'AllSites.Read MyFiles.Read' };
  return { sp, calls, spRequest };
}

const driveRoute: [RegExp, () => { status: number; body: string }] = [
  /^GET https:\/\/contoso-my\.sharepoint\.com\/_api\/v2\.0\/me\/drive\b/,
  () => json(200, { id: 'b!drive1', webUrl: DRIVE_WEB }),
];

const item = (name: string, size: number) => ({
  id: '01ITEMID',
  name,
  size,
  webUrl: `${DRIVE_WEB}/Microsoft%20Teams%20Chat%20Files/${encodeURIComponent(name)}`,
  eTag: `"{${UNIQUE.toUpperCase()}},1"`,
});

describe('oneDriveDestination', () => {
  it('takes TEAMS_ONEDRIVE_HOST first', () => {
    expect(oneDriveDestination({ TEAMS_ONEDRIVE_HOST: 'Fabrikam-my.sharepoint.com' }, [])).toEqual({
      kind: 'onedrive',
      host: 'fabrikam-my.sharepoint.com',
      folder: CHAT_FILES_FOLDER,
    });
  });

  it('else derives the OneDrive host from a SharePoint host the bridge already granted', () => {
    expect(oneDriveDestination({}, ['contoso.sharepoint.com']).host).toBe(MY);
    expect(oneDriveDestination({}, ['contoso.sharepoint.com', MY]).host).toBe(MY);
  });

  it('refuses, naming TEAMS_ONEDRIVE_HOST, when no host is known', () => {
    expect(() => oneDriveDestination({}, [])).toThrow(/TEAMS_ONEDRIVE_HOST/);
  });

  it('refuses a TEAMS_ONEDRIVE_HOST that is not a SharePoint host', () => {
    expect(() => oneDriveDestination({ TEAMS_ONEDRIVE_HOST: 'evil.example.com' }, [])).toThrow(/sharepoint\.com/);
  });
});

describe('channelDestination', () => {
  const CHANNEL = '19:chan@thread.tacv2';
  const TEAM = '19:team@thread.tacv2';
  const conv = (id: string, tp: Record<string, string>): RawConversation => ({ id, threadProperties: tp });

  it("uses the team's SharePoint site and the channel's name as the folder", () => {
    const all = [conv(TEAM, { spaceId: TEAM, sharepointSiteUrl: 'https://contoso.sharepoint.com/sites/Falcon' }), conv(CHANNEL, { spaceId: TEAM })];
    expect(channelDestination(all[1], all, 'Design')).toEqual({
      kind: 'channel',
      siteUrl: 'https://contoso.sharepoint.com/sites/Falcon',
      folder: 'Design',
    });
  });

  it('refuses with a named error when the site is not on the thread', () => {
    const all = [conv(CHANNEL, {})];
    const err = (() => {
      try {
        channelDestination(all[0], all, 'Design');
      } catch (e) {
        return e;
      }
    })();
    expect(err).toBeInstanceOf(McpToolError);
    expect((err as Error).message).toMatch(/SharePoint site/);
  });

  it('refuses a site url that is not https *.sharepoint.com', () => {
    const all = [conv(CHANNEL, { sharepointSiteUrl: 'http://evil.example.com/sites/x' })];
    expect(() => channelDestination(all[0], all, 'Design')).toThrow(/SharePoint site/);
  });
});

describe('SharePointUploader — OneDrive', () => {
  it('uploads a small file with one PUT into Microsoft Teams Chat Files, renaming on conflict', async () => {
    const { sp, calls } = fakeSp([
      driveRoute,
      [/^PUT .*\/content\?/, () => json(201, item('notes.txt', 5))],
    ]);
    const up = new SharePointUploader(sp, { fetchImpl: vi.fn() as unknown as typeof fetch });
    const f = await up.upload(oneDriveDestination({}, [MY]), { fileName: 'notes.txt', mimeType: 'text/plain', bytes: Buffer.from('hello') });

    const put = calls.find((c) => c.method === 'PUT')!;
    expect(put.url).toBe(
      `${SITE}/_api/v2.0/drives/b!drive1/root:/Microsoft%20Teams%20Chat%20Files/notes.txt:/content?@microsoft.graph.conflictBehavior=rename`,
    );
    expect(Buffer.from(put.body as Uint8Array).toString()).toBe('hello');
    expect(put.headers?.['content-type']).toBe('text/plain');
    expect(f).toEqual({
      name: 'notes.txt',
      size: 5,
      fileType: 'txt',
      driveId: 'b!drive1',
      itemId: '01ITEMID',
      uniqueId: UNIQUE,
      siteUrl: SITE,
      objectUrl: `${DRIVE_WEB}/Microsoft%20Teams%20Chat%20Files/notes.txt`,
      webUrl: item('notes.txt', 5).webUrl,
    });
  });

  it('keeps the name SharePoint gave on a conflict (rename)', async () => {
    const { sp } = fakeSp([driveRoute, [/^PUT .*\/content\?/, () => json(201, item('notes 1.txt', 5))]]);
    const up = new SharePointUploader(sp, { fetchImpl: vi.fn() as unknown as typeof fetch });
    const f = await up.upload(oneDriveDestination({}, [MY]), { fileName: 'notes.txt', mimeType: 'text/plain', bytes: Buffer.from('hello') });
    expect(f.name).toBe('notes 1.txt');
    expect(f.objectUrl).toBe(`${DRIVE_WEB}/Microsoft%20Teams%20Chat%20Files/notes%201.txt`);
  });

  it('uses an upload session, in 320 KiB-multiple chunks with no bearer, for a file over the simple-upload size', async () => {
    const size = SIMPLE_UPLOAD_MAX + 1;
    const uploadUrl = `https://${MY}/personal/me_contoso_com/_api/v2.0/drives/b!drive1/items/x/uploadSession?guid=abc`;
    const { sp, calls } = fakeSp([
      driveRoute,
      [/^POST .*createUploadSession$/, () => json(200, { uploadUrl })],
    ]);
    expect(CHUNK_BYTES % (320 * 1024)).toBe(0);
    const ranges: string[] = [];
    const fetchImpl = vi.fn(async (url: RequestInfo | URL, init?: RequestInit) => {
      expect(String(url)).toBe(uploadUrl);
      const h = new Headers(init?.headers);
      expect(h.get('authorization')).toBeNull();
      ranges.push(h.get('content-range')!);
      const end = Number(/bytes \d+-(\d+)\//.exec(h.get('content-range')!)![1]);
      return end + 1 === size
        ? new Response(JSON.stringify(item('big.bin', size)), { status: 201 })
        : new Response(JSON.stringify({ nextExpectedRanges: [`${end + 1}-`] }), { status: 202 });
    });
    const up = new SharePointUploader(sp, { fetchImpl: fetchImpl as unknown as typeof fetch });
    const f = await up.upload(oneDriveDestination({}, [MY]), { fileName: 'big.bin', mimeType: 'application/octet-stream', bytes: Buffer.alloc(size) });

    const session = calls.find((c) => c.method === 'POST')!;
    expect(session.url).toBe(`${SITE}/_api/v2.0/drives/b!drive1/root:/Microsoft%20Teams%20Chat%20Files/big.bin:/createUploadSession`);
    expect(JSON.parse(String(session.body))).toEqual({ item: { '@microsoft.graph.conflictBehavior': 'rename' } });
    expect(ranges).toEqual([`bytes 0-${CHUNK_BYTES - 1}/${size}`, `bytes ${CHUNK_BYTES}-${size - 1}/${size}`]);
    expect(f.size).toBe(size);
  });

  it('refuses an upload session url that is not a SharePoint host', async () => {
    const { sp } = fakeSp([driveRoute, [/^POST .*createUploadSession$/, () => json(200, { uploadUrl: 'https://evil.example.com/up' })]]);
    const fetchImpl = vi.fn();
    const up = new SharePointUploader(sp, { fetchImpl: fetchImpl as unknown as typeof fetch });
    await expect(
      up.upload(oneDriveDestination({}, [MY]), { fileName: 'big.bin', mimeType: 'application/octet-stream', bytes: Buffer.alloc(SIMPLE_UPLOAD_MAX + 1) }),
    ).rejects.toThrow(/upload session/i);
    expect(fetchImpl).not.toHaveBeenCalled();
  });

  it('names the missing write permission on a 403', async () => {
    const { sp } = fakeSp([driveRoute, [/^PUT /, () => json(403, { error: { code: 'accessDenied' } })]]);
    const up = new SharePointUploader(sp, { fetchImpl: vi.fn() as unknown as typeof fetch });
    const err = await up
      .upload(oneDriveDestination({}, [MY]), { fileName: 'a.txt', mimeType: 'text/plain', bytes: Buffer.from('a') })
      .catch((e: unknown) => e);
    expect(err).toBeInstanceOf(McpToolError);
    expect((err as Error).message).toMatch(/MyFiles\.Write/);
    expect((err as McpToolError).hint).toMatch(/AllSites\.Read MyFiles\.Read/);
  });
});

describe('SharePointUploader — channel', () => {
  it("uploads into the channel's folder of the team site's default library", async () => {
    const TEAM_SITE = 'https://contoso.sharepoint.com/sites/Falcon';
    const { sp, calls } = fakeSp([
      [/^GET https:\/\/contoso\.sharepoint\.com\/sites\/Falcon\/_api\/v2\.0\/drive\b/, () => json(200, { id: 'b!team', webUrl: `${TEAM_SITE}/Shared%20Documents` })],
      [/^PUT /, () => json(201, { ...item('plan.pdf', 3), webUrl: `${TEAM_SITE}/Shared%20Documents/Design/plan.pdf` })],
    ]);
    const up = new SharePointUploader(sp, { fetchImpl: vi.fn() as unknown as typeof fetch });
    const f = await up.upload({ kind: 'channel', siteUrl: TEAM_SITE, folder: 'Design' }, { fileName: 'plan.pdf', mimeType: 'application/pdf', bytes: Buffer.from('pdf') });
    expect(calls.find((c) => c.method === 'PUT')!.url).toBe(
      `${TEAM_SITE}/_api/v2.0/drives/b!team/root:/Design/plan.pdf:/content?@microsoft.graph.conflictBehavior=rename`,
    );
    expect(f.siteUrl).toBe(TEAM_SITE);
    expect(f.objectUrl).toBe(`${TEAM_SITE}/Shared%20Documents/Design/plan.pdf`);
  });
});

describe('SharePointUploader.share', () => {
  const uploaded: UploadedFile = {
    name: 'a.txt', size: 1, fileType: 'txt', driveId: 'b!drive1', itemId: '01ITEMID', uniqueId: UNIQUE,
    siteUrl: SITE, objectUrl: `${DRIVE_WEB}/Microsoft%20Teams%20Chat%20Files/a.txt`, webUrl: 'x',
  };

  it('grants the chat members view access by object id, with no invitation mail', async () => {
    const { sp, calls } = fakeSp([[/^POST .*\/invite$/, () => json(200, { value: [] })]]);
    const up = new SharePointUploader(sp, { fetchImpl: vi.fn() as unknown as typeof fetch });
    await up.share(uploaded, ['00000000-0000-0000-0000-0000000000b2']);
    expect(calls[0].url).toBe(`${SITE}/_api/v2.0/drives/b!drive1/items/01ITEMID/invite`);
    expect(JSON.parse(String(calls[0].body))).toEqual({
      requireSignIn: true,
      sendInvitation: false,
      roles: ['read'],
      recipients: [{ objectId: '00000000-0000-0000-0000-0000000000b2' }],
    });
  });

  it('does nothing when there is no one to share with (the self-chat)', async () => {
    const { sp, spRequest } = fakeSp([]);
    await new SharePointUploader(sp, { fetchImpl: vi.fn() as unknown as typeof fetch }).share(uploaded, []);
    expect(spRequest).not.toHaveBeenCalled();
  });

  it('names the sharing permission on a 403', async () => {
    const { sp } = fakeSp([[/invite$/, () => json(403, {})]]);
    const up = new SharePointUploader(sp, { fetchImpl: vi.fn() as unknown as typeof fetch });
    await expect(up.share(uploaded, ['x'])).rejects.toThrow(/share/i);
  });
});

describe('filesProperty', () => {
  it('writes Teams file cards as a JSON string, in the shape received messages carry', () => {
    const f: UploadedFile = {
      name: 'notes.txt', size: 5, fileType: 'txt', driveId: 'b!drive1', itemId: '01ITEMID', uniqueId: UNIQUE,
      siteUrl: SITE, objectUrl: `${DRIVE_WEB}/Microsoft%20Teams%20Chat%20Files/notes.txt`, webUrl: 'https://share',
    };
    const [card] = JSON.parse(filesProperty([f])) as Record<string, unknown>[];
    expect(card).toMatchObject({
      '@type': 'http://schema.skype.com/File',
      version: 2,
      id: UNIQUE,
      itemid: UNIQUE,
      fileName: 'notes.txt',
      title: 'notes.txt',
      fileType: 'txt',
      type: 'txt',
      state: 'active',
      objectUrl: f.objectUrl,
      baseUrl: `${SITE}/`,
      fileInfo: { itemId: null, fileUrl: f.objectUrl, siteUrl: `${SITE}/`, serverRelativeUrl: '', shareUrl: 'https://share', shareId: null },
    });
  });
});

describe('SharePointClient.spRequest', () => {
  const jwt = () => {
    const b64 = (o: unknown) => Buffer.from(JSON.stringify(o)).toString('base64url');
    return `${b64({ alg: 'none' })}.${b64({ exp: Math.floor(Date.now() / 1000) + 3000, scp: 'MyFiles.Write' })}.x`;
  };
  const client = (fetchImpl: typeof fetch) =>
    new SharePointClient({
      env: { TEAMS_TOKEN_CACHE: 'false', TEAMS_OPEN_SIGNIN_TAB: 'false' },
      captureToken: async () => jwt(),
      knownHosts: () => [MY],
      browserDownload: async () => null,
      fetchImpl,
    });

  it('sends the bearer, never follows a redirect, and returns status and body', async () => {
    const fetchImpl = vi.fn(async () => new Response('{"ok":1}', { status: 200 }));
    const r = await client(fetchImpl as unknown as typeof fetch).spRequest(`https://${MY}/_api/v2.0/me/drive`, { method: 'GET' });
    expect(r).toEqual({ status: 200, body: '{"ok":1}' });
    const init = (fetchImpl.mock.calls[0] as unknown as [string, RequestInit])[1];
    expect(new Headers(init.headers).get('authorization')).toMatch(/^Bearer /);
    expect(init.redirect).toBe('error');
  });

  it('refuses to send the token to a host that is not SharePoint', async () => {
    const fetchImpl = vi.fn();
    await expect(client(fetchImpl as unknown as typeof fetch).spRequest('https://evil.example.com/x', { method: 'GET' })).rejects.toThrow(
      /Refusing/,
    );
    expect(fetchImpl).not.toHaveBeenCalled();
  });

  it("reports the token's scopes", async () => {
    expect(await client(vi.fn() as unknown as typeof fetch).grantedScopes()).toBe('MyFiles.Write');
  });
});

describe('SharePointUploader without a SharePoint token', () => {
  const file = { fileName: 'a.txt', mimeType: 'text/plain', bytes: new Uint8Array([1]) };
  const dest = oneDriveDestination({ TEAMS_ONEDRIVE_HOST: MY }, []);

  it('fails fast with an actionable error instead of waiting out the whole capture window', async () => {
    const sp: SharePointRequester = { spRequest: () => new Promise(() => {}), grantedScopes: async () => undefined };
    const started = Date.now();
    const err = await new SharePointUploader(sp, { tokenWaitMs: 30 }).upload(dest, file).catch((e) => e);
    expect(Date.now() - started).toBeLessThan(2000);
    expect(err).toBeInstanceOf(McpToolError);
    expect(err.message).toMatch(/SharePoint token/);
    expect(err.hint).toMatch(/Reload your signed-in Teams tab/);
    expect(err.hint).toMatch(/Nothing was (sent|uploaded)/);
  });

  it('turns a capture failure (a plain Error) into the same actionable error', async () => {
    const sp: SharePointRequester = {
      spRequest: async () => {
        throw new Error('timed out waiting for the browser');
      },
      grantedScopes: async () => undefined,
    };
    const err = await new SharePointUploader(sp).upload(dest, file).catch((e) => e);
    expect(err).toBeInstanceOf(McpToolError);
    expect(err.message).toMatch(/SharePoint token/);
    expect(err.message).toMatch(/timed out waiting for the browser/);
  });

  it('leaves a typed error from the requester alone', async () => {
    const typed = new McpToolError('SharePoint returned HTTP 403.', { status: 403, kind: 'http' });
    const sp: SharePointRequester = {
      spRequest: async () => {
        throw typed;
      },
      grantedScopes: async () => undefined,
    };
    await expect(new SharePointUploader(sp).upload(dest, file)).rejects.toBe(typed);
  });
});
