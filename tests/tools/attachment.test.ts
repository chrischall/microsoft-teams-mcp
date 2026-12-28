import { afterEach, beforeEach, describe, it, expect, vi } from 'vitest';
import { existsSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createTestHarness, parseToolResult } from '@chrischall/mcp-utils/test';
import { McpToolError } from '@chrischall/mcp-utils';
import { registerAttachmentTools } from '../../src/tools/attachment.js';
import type { ChatServiceClient, GetMessagesOptions, RawMessage } from '../../src/chatsvc.js';
import type { SharePointClient } from '../../src/sharepoint.js';
import { fakeChatsvc, messagesFrom, rawConv, rawMsg } from './fake-chatsvc.js';

const T0 = 1_760_000_000_000;
const MIN = 60_000;
const GROUP = '19:group0001@thread.v2';

const IMAGE_REF = '0-eus-d1-00000000000000000000000000000abc';
const IMAGE_URL = `https://us-api.asm.skype.com/v1/objects/${IMAGE_REF}/views/imgo`;
const PNG_BYTES = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);

const FILE_NAME = 'Example plan.docx';
const FILE_OPEN_URL = 'https://example.sharepoint.com/:w:/r/sites/demo/Example%20plan.docx';
const FILE_URL = 'https://example.sharepoint.com/sites/demo/Shared%20Documents/Example%20plan.docx';
const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
/** 25 MiB — must match MAX_FILE_BYTES in the tool. */
const MAX_FILE_BYTES = 25 * 1024 * 1024;
/** 1 GiB — must match DEFAULT_MAX_DOWNLOAD_BYTES in the tool. */
const DEFAULT_MAX_DOWNLOAD_BYTES = 1024 ** 3;
/** 100 MiB — must match DEFAULT_HOSTED_MAX_DOWNLOAD_BYTES in the tool. */
const DEFAULT_HOSTED_MAX_DOWNLOAD_BYTES = 100 * 1024 ** 2;

const FILES = JSON.stringify([
  {
    fileName: FILE_NAME,
    fileType: 'docx',
    openUrl: FILE_OPEN_URL,
    objectUrl: FILE_URL,
  },
]);

/** A message carrying one inline image and one shared file. */
function withAttachments(at: number): RawMessage {
  return {
    ...rawMsg(at, { text: `<p>look at this</p><img src="${IMAGE_URL}" alt="image">` }),
    messagetype: 'RichText/Html',
    properties: { files: FILES },
  };
}

const TARGET = T0 + 2 * MIN;
const MSGS = [rawMsg(T0 + 1 * MIN), withAttachments(TARGET), rawMsg(T0 + 3 * MIN), rawMsg(T0 + 4 * MIN)];

function chatsvcWith(messages = MSGS, overrides: Record<string, unknown> = {}): ChatServiceClient {
  return fakeChatsvc([], {
    getMessages: messagesFrom(messages),
    fetchImage: vi.fn().mockResolvedValue({ mimeType: 'image/png', data: PNG_BYTES }),
    ...overrides,
  });
}

/**
 * A stub `SharePointClient` — the tool only ever calls `downloadFile`, so that
 * is all it carries. By default it rejects (no SP token in a test), which is the
 * graceful-degrade path; a test that exercises a download injects its own.
 */
function fakeSharepoint(
  downloadFile: SharePointClient['downloadFile'] = vi.fn().mockRejectedValue(new Error('no token in tests')),
): SharePointClient {
  return { downloadFile } as unknown as SharePointClient;
}

async function call(
  chatsvc: ChatServiceClient,
  args: Record<string, unknown>,
  sharepoint: SharePointClient = fakeSharepoint(),
) {
  const harness = await createTestHarness((server) => registerAttachmentTools(server, { chatsvc, sharepoint }));
  try {
    return await harness.callTool('teams_get_attachment', args);
  } finally {
    await harness.close();
  }
}

function errorText(result: { content?: unknown[] }): string {
  return (result.content?.[0] as { text?: string })?.text ?? '';
}

/** 10 MiB — the most a result may carry inline (mcp-utils' INLINE_DELIVERY_MAX_BYTES). */
const INLINE_MAX = 10 * 1024 * 1024;
const BLOB_BASE = 'https://host.example/b/reg123';

let outDir: string;
beforeEach(() => {
  outDir = realpathSync(mkdtempSync(join(tmpdir(), 'teams-attachment-')));
  vi.stubEnv('TEAMS_OUTPUT_DIR', outDir);
  vi.stubEnv('MCP_BLOB_BASE_URL', '');
  vi.stubEnv('MCP_BLOB_SIGNING_KEY', '');
  vi.stubEnv('MCP_DATA_DIR', '');
});
afterEach(() => {
  vi.unstubAllEnvs();
  vi.unstubAllGlobals();
  rmSync(outDir, { recursive: true, force: true });
});

/** Point the blob store at a fake gateway; returns the PUTs it received. */
function stubBlobStore(): { url: string; bytes: number; type: string }[] {
  vi.stubEnv('MCP_BLOB_BASE_URL', BLOB_BASE);
  vi.stubEnv('MCP_BLOB_SIGNING_KEY', 'k'.repeat(32));
  const puts: { url: string; bytes: number; type: string }[] = [];
  vi.stubGlobal(
    'fetch',
    vi.fn(async (url: string | URL | Request, init?: RequestInit) => {
      puts.push({
        url: String(url),
        bytes: (init?.body as Uint8Array).byteLength,
        type: new Headers(init?.headers).get('content-type') ?? '',
      });
      return new Response(null, { status: 201 });
    }),
  );
  return puts;
}

/** No content block of a result may carry more than INLINE_MAX raw bytes. */
function expectNothingInlineOverCap(content: Block[]): void {
  for (const block of content) {
    const b64 = block.data ?? block.resource?.blob;
    if (b64 !== undefined) expect(Buffer.from(b64, 'base64').length).toBeLessThanOrEqual(INLINE_MAX);
  }
}

type Block = { type: string; text?: string; data?: string; mimeType?: string; resource?: { uri: string; mimeType?: string; blob?: string } };

describe('teams_get_attachment', () => {
  it('returns an inline image as MCP image content plus an untrusted caption', async () => {
    const chatsvc = chatsvcWith();
    const result = await call(chatsvc, { conversation: GROUP, message_id: String(TARGET), ref: IMAGE_REF });

    expect(result.isError).toBeFalsy();
    const content = result.content as Block[];
    expect(content[0]).toEqual({ type: 'image', data: PNG_BYTES.toString('base64'), mimeType: 'image/png' });
    expect(content[1].type).toBe('text');
    const caption = JSON.parse(content[1].text!) as Record<string, unknown>;
    expect(caption.untrusted_content).toBe(true);
    expect(JSON.stringify(caption)).toContain(IMAGE_REF);
    expect(chatsvc.fetchImage).toHaveBeenCalledWith(IMAGE_URL);
    expect(chatsvc.getMessages).toHaveBeenCalledWith(GROUP, expect.anything());
  });

  describe('names the conversation in its caption, as the listing tools do', () => {
    const listed = () => [rawConv(GROUP, { sender: 'Example Person' })];

    it('titles an untitled group chat by its participants, beside its id', async () => {
      const chatsvc = chatsvcWith(MSGS, { listConversations: vi.fn().mockResolvedValue(listed()) });
      const image = await call(chatsvc, { conversation: GROUP, message_id: String(TARGET), ref: IMAGE_REF });
      const imageCaption = JSON.parse((image.content as Block[])[1].text!) as Record<string, unknown>;
      expect(imageCaption).toMatchObject({ conversation: GROUP, title: 'Group chat: Example Person', participants: ['Example Person'] });

      const downloadFile = vi.fn().mockResolvedValue({ mimeType: DOCX_MIME, data: Buffer.from('x'), size: 1 });
      const file = await call(chatsvc, { conversation: GROUP, message_id: String(TARGET), ref: FILE_NAME }, fakeSharepoint(downloadFile));
      const fileCaption = JSON.parse((file.content as Block[])[1].text!) as Record<string, unknown>;
      expect(fileCaption).toMatchObject({ conversation: GROUP, title: 'Group chat: Example Person', participants: ['Example Person'] });
    });

    it('still returns the attachment when the conversation cannot be named', async () => {
      const chatsvc = chatsvcWith(MSGS, { listConversations: vi.fn().mockRejectedValue(new Error('down')) });
      const result = await call(chatsvc, { conversation: GROUP, message_id: String(TARGET), ref: IMAGE_REF });
      expect(result.isError).toBeFalsy();
      const caption = JSON.parse((result.content as Block[])[1].text!) as Record<string, unknown>;
      expect(caption.conversation).toBe(GROUP);
      expect(caption).not.toHaveProperty('title');
    });
  });

  it('stops paging once it is past the message, so an old message does not read the whole history', async () => {
    const chatsvc = chatsvcWith();
    await call(chatsvc, { conversation: GROUP, message_id: String(TARGET), ref: IMAGE_REF });

    const opts = vi.mocked(chatsvc.getMessages).mock.calls[0][1] as GetMessagesOptions;
    expect(opts.stopAt?.(rawMsg(T0 + 3 * MIN))).toBe(false);
    expect(opts.stopAt?.(rawMsg(TARGET))).toBe(false);
    expect(opts.stopAt?.(rawMsg(T0 + 1 * MIN))).toBe(true);
  });

  it('downloads a shared file as an MCP embedded resource plus an untrusted caption', async () => {
    const bytes = Buffer.from('PK\u0003\u0004 pretend docx body');
    const downloadFile = vi.fn().mockResolvedValue({ mimeType: DOCX_MIME, data: bytes, size: bytes.length });
    const result = await call(
      chatsvcWith(),
      { conversation: GROUP, message_id: String(TARGET), ref: FILE_NAME },
      fakeSharepoint(downloadFile),
    );

    expect(result.isError).toBeFalsy();
    const content = result.content as Block[];
    expect(content[0].type).toBe('resource');
    expect(content[0].resource).toEqual({ uri: FILE_OPEN_URL, mimeType: DOCX_MIME, blob: bytes.toString('base64') });
    expect(content[1].type).toBe('text');
    const caption = JSON.parse(content[1].text!) as Record<string, unknown>;
    expect(caption.untrusted_content).toBe(true);
    expect(caption.mimeType).toBe(DOCX_MIME);
    expect(caption.bytes).toBe(bytes.length);
    // A successful download carries content_available:true (the degrade path is false).
    expect(caption.content_available).toBe(true);
    expect(JSON.stringify(caption)).toContain(FILE_NAME);
    expect(downloadFile).toHaveBeenCalledWith(FILE_URL, MAX_FILE_BYTES, { diskMaxBytes: DEFAULT_MAX_DOWNLOAD_BYTES });
  });

  it('downloads a shared file that is an image as MCP image content', async () => {
    const downloadFile = vi.fn().mockResolvedValue({ mimeType: 'image/png', data: PNG_BYTES, size: PNG_BYTES.length });
    const result = await call(
      chatsvcWith(),
      { conversation: GROUP, message_id: String(TARGET), ref: FILE_NAME },
      fakeSharepoint(downloadFile),
    );

    expect(result.isError).toBeFalsy();
    const content = result.content as Block[];
    expect(content[0]).toEqual({ type: 'image', data: PNG_BYTES.toString('base64'), mimeType: 'image/png' });
    expect(content[1].type).toBe('text');
  });

  it('degrades a forbidden file to metadata and its link, not a thrown error', async () => {
    const downloadFile = vi.fn().mockRejectedValue(
      new McpToolError('SharePoint refused access to the file (403).', {
        status: 403,
        kind: 'http',
        hint: 'Your account cannot open this file.',
      }),
    );
    const result = await call(
      chatsvcWith(),
      { conversation: GROUP, message_id: String(TARGET), ref: FILE_NAME },
      fakeSharepoint(downloadFile),
    );

    expect(result.isError).toBeFalsy();
    const data = parseToolResult(result) as Record<string, unknown>;
    expect(data).toMatchObject({ name: FILE_NAME, openUrl: FILE_OPEN_URL, content_available: false });
    expect(data.hint).toMatch(/cannot open/i);
  });

  it('says which host could not be reached, and why, when a file degrades on a network failure', async () => {
    const downloadFile = vi.fn().mockRejectedValue(
      new McpToolError('Could not reach SharePoint at contoso.sharepoint.com (ECONNREFUSED: connect ECONNREFUSED).', {
        kind: 'transport',
        hint: 'The connection to contoso.sharepoint.com was refused — set HTTPS_PROXY and NODE_USE_ENV_PROXY=1.',
      }),
    );
    const result = await call(
      chatsvcWith(),
      { conversation: GROUP, message_id: String(TARGET), ref: FILE_NAME },
      fakeSharepoint(downloadFile),
    );

    expect(result.isError).toBeFalsy();
    const data = parseToolResult(result) as Record<string, unknown>;
    expect(data).toMatchObject({ name: FILE_NAME, content_available: false });
    expect(data.hint).toContain('contoso.sharepoint.com');
    expect(data.hint).toContain('ECONNREFUSED');
    expect(data.hint).toContain('NODE_USE_ENV_PROXY');
    expect(data.hint).not.toMatch(/open the (shared )?file once/i);
  });

  it('names the image host and cause when an inline image cannot be reached', async () => {
    const chatsvc = chatsvcWith();
    chatsvc.fetchImage = vi.fn().mockRejectedValue(
      new McpToolError("Could not reach Teams' image store at in-api.asm.skype.com (ENOTFOUND).", {
        kind: 'transport',
        hint: 'This machine could not resolve in-api.asm.skype.com. Check DNS and VPN.',
      }),
    );
    const result = await call(chatsvc, { conversation: GROUP, message_id: String(TARGET), ref: IMAGE_REF });
    expect(result.isError).toBe(true);
    const text = JSON.stringify(result.content);
    expect(text).toContain('in-api.asm.skype.com');
    expect(text).toContain('ENOTFOUND');
    expect(text).not.toMatch(/: fetch failed/);
  });

  it('degrades a token-capture failure to metadata and its link, not a thrown error', async () => {
    const downloadFile = vi
      .fn()
      .mockRejectedValue(
        new Error('could not capture a SharePoint token from the browser (timeout). Reload your signed-in Teams tab and retry while it loads.'),
      );
    const result = await call(
      chatsvcWith(),
      { conversation: GROUP, message_id: String(TARGET), ref: FILE_NAME },
      fakeSharepoint(downloadFile),
    );

    expect(result.isError).toBeFalsy();
    const data = parseToolResult(result) as Record<string, unknown>;
    expect(data).toMatchObject({ name: FILE_NAME, content_available: false });
    expect(data.hint).toMatch(/reload your signed-in Teams tab/i);
  });

  // The capture layer throws plain Errors whose message is the only record of
  // why: replacing it sent users to "open the file" for a refusal no file opens.
  it('keeps the real reason when the bridge refuses the capture scope', async () => {
    const refusal =
      'could not capture a SharePoint token for contoso-my.sharepoint.com from the browser ((host, path, headerName) ' +
      'not in declared captureHeaders — Revoke this MCP in the ContextMint Bridge extension popup, then re-run).';
    const result = await call(
      chatsvcWith(),
      { conversation: GROUP, message_id: String(TARGET), ref: FILE_NAME },
      fakeSharepoint(vi.fn().mockRejectedValue(new Error(refusal))),
    );

    const data = parseToolResult(result) as Record<string, unknown>;
    expect(data).toMatchObject({ content_available: false, hint: refusal });
  });

  it('reports a SharePoint failure that carries no hint instead of blaming the token', async () => {
    const result = await call(
      chatsvcWith(),
      { conversation: GROUP, message_id: String(TARGET), ref: FILE_NAME },
      fakeSharepoint(vi.fn().mockRejectedValue(new McpToolError('SharePoint returned HTTP 400.', { status: 400, kind: 'http' }))),
    );

    const data = parseToolResult(result) as Record<string, unknown>;
    expect(data.hint).toBe('SharePoint returned HTTP 400.');
  });

  it('falls back to the reload-Teams hint when the failure has no message', async () => {
    const result = await call(
      chatsvcWith(),
      { conversation: GROUP, message_id: String(TARGET), ref: FILE_NAME },
      fakeSharepoint(vi.fn().mockRejectedValue('nope')),
    );

    const data = parseToolResult(result) as Record<string, unknown>;
    expect(data.hint).toMatch(/reload your signed-in Teams tab/i);
    expect(data.hint).not.toMatch(/open the (shared )?file once/i);
  });

  it('errors when the message is not in the conversation', async () => {
    const chatsvc = chatsvcWith();
    const result = await call(chatsvc, { conversation: GROUP, message_id: String(T0 + 99 * MIN), ref: IMAGE_REF });

    expect(result.isError).toBe(true);
    expect(errorText(result)).toMatch(/message .* not found/i);
    expect(errorText(result)).toMatch(/teams_list_messages/);
  });

  it('errors when the message has no attachment with that ref or name', async () => {
    const chatsvc = chatsvcWith();
    const result = await call(chatsvc, { conversation: GROUP, message_id: String(TARGET), ref: 'nope.pdf' });

    expect(result.isError).toBe(true);
    expect(errorText(result)).toMatch(/no attachment/i);
    expect(chatsvc.fetchImage).not.toHaveBeenCalled();
  });

  it('refuses to return a non-image response as image content', async () => {
    const chatsvc = chatsvcWith(MSGS, {
      fetchImage: vi.fn().mockResolvedValue({ mimeType: 'text/html', data: Buffer.from('<html></html>') }),
    });
    const result = await call(chatsvc, { conversation: GROUP, message_id: String(TARGET), ref: IMAGE_REF });

    expect(result.isError).toBe(true);
    expect(errorText(result)).toMatch(/not an image/i);
  });

  it('passes an already-actionable image-fetch error through unchanged', async () => {
    const chatsvc = chatsvcWith(MSGS, {
      fetchImage: vi.fn().mockRejectedValue(new McpToolError('Teams chat service returned HTTP 404.', { status: 404 })),
    });
    const result = await call(chatsvc, { conversation: GROUP, message_id: String(TARGET), ref: IMAGE_REF });

    expect(result.isError).toBe(true);
    expect(errorText(result)).toMatch(/HTTP 404/);
  });

  it('turns a token-capture failure into the open-a-Teams-tab hint', async () => {
    const chatsvc = chatsvcWith(MSGS, {
      getMessages: vi.fn().mockRejectedValue(new Error('could not capture a Teams token from the browser (timed out).')),
    });
    const result = await call(chatsvc, { conversation: GROUP, message_id: String(TARGET), ref: IMAGE_REF });

    expect(result.isError).toBe(true);
    expect(errorText(result)).toMatch(/click into any chat/i);
  });
});

describe('teams_get_attachment never inlines more than 10 MiB', () => {
  const fileArgs = { conversation: GROUP, message_id: String(TARGET), ref: FILE_NAME };
  const imageArgs = { conversation: GROUP, message_id: String(TARGET), ref: IMAGE_REF };
  const docx = (n: number) => vi.fn().mockResolvedValue({ mimeType: DOCX_MIME, data: Buffer.alloc(n, 1), size: n });
  /** A PNG signature padded out to `n` bytes. */
  const png = (n: number) => Buffer.concat([PNG_BYTES, Buffer.alloc(n - PNG_BYTES.length)]);

  it('returns a shared file of exactly 10 MiB inline', async () => {
    const result = await call(chatsvcWith(), fileArgs, fakeSharepoint(docx(INLINE_MAX)));
    expect(result.isError).toBeFalsy();
    const content = result.content as Block[];
    expect(content[0].type).toBe('resource');
    expect(content[0].resource?.uri).toBe(FILE_OPEN_URL);
    const caption = JSON.parse(content[1].text!) as Record<string, unknown>;
    expect(caption).toMatchObject({ via: 'resource', bytes: INLINE_MAX, content_available: true });
    expect(caption).not.toHaveProperty('downloadUrl');
  });

  it('marks a small inline image as delivered as an image', async () => {
    const result = await call(chatsvcWith(), imageArgs);
    const caption = JSON.parse((result.content as Block[])[1].text!) as Record<string, unknown>;
    expect(caption.via).toBe('image');
  });

  it('returns an over-cap shared file as a signed download link when hosted, keeping its open link', async () => {
    const puts = stubBlobStore();
    const size = INLINE_MAX + 1;
    const result = await call(chatsvcWith(), fileArgs, fakeSharepoint(docx(size)));

    expect(result.isError).toBeFalsy();
    const content = result.content as Block[];
    expectNothingInlineOverCap(content);
    expect(content.map((b) => b.type)).toEqual(['text']);
    const caption = (JSON.parse(content[0].text!) as { data: Record<string, unknown> }).data;
    expect(caption).toMatchObject({
      name: FILE_NAME,
      openUrl: FILE_OPEN_URL,
      content_available: true,
      via: 'link',
      mimeType: DOCX_MIME,
      bytes: size,
    });
    expect(caption.downloadUrl).toMatch(new RegExp(`^${BLOB_BASE}/attachments/[0-9a-f-]+/Example_plan\\.docx\\?exp=\\d+&sig=`));
    expect(Date.parse(caption.downloadExpiresAt as string)).toBeGreaterThan(Date.now());
    expect(caption.note).toMatch(/too large to return inline/);
    expect(puts).toHaveLength(1);
    expect(puts[0]).toMatchObject({ bytes: size, type: DOCX_MIME });
    expect(readdirSync(outDir)).toHaveLength(0);
  });

  it('returns an over-cap inline image as a signed download link when hosted', async () => {
    const puts = stubBlobStore();
    const big = png(INLINE_MAX + 1);
    const chatsvc = chatsvcWith(MSGS, { fetchImage: vi.fn().mockResolvedValue({ mimeType: 'image/png', data: big }) });
    const result = await call(chatsvc, imageArgs);

    expect(result.isError).toBeFalsy();
    const content = result.content as Block[];
    expectNothingInlineOverCap(content);
    expect(content.map((b) => b.type)).toEqual(['text']);
    const caption = (JSON.parse(content[0].text!) as { data: Record<string, unknown> }).data;
    expect(caption).toMatchObject({ ref: IMAGE_REF, via: 'link', mimeType: 'image/png', bytes: big.length });
    expect(caption.downloadUrl).toMatch(new RegExp(`^${BLOB_BASE}/attachments/`));
    expect(puts).toHaveLength(1);
  });

  it('saves an over-cap shared file to the download folder on a local install, never overwriting', async () => {
    const size = INLINE_MAX + 1;
    const first = await call(chatsvcWith(), fileArgs, fakeSharepoint(docx(size)));
    const second = await call(chatsvcWith(), fileArgs, fakeSharepoint(docx(size)));

    for (const result of [first, second]) {
      expect(result.isError).toBeFalsy();
      expectNothingInlineOverCap(result.content as Block[]);
    }
    const a = (parseToolResult(first) as { data: Record<string, unknown> }).data;
    const b = (parseToolResult(second) as { data: Record<string, unknown> }).data;
    expect(a).toMatchObject({ via: 'disk', openUrl: FILE_OPEN_URL, content_available: true });
    expect(a.path).toMatch(new RegExp(`^${outDir.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}`));
    expect(b.path).not.toBe(a.path);
    expect(readdirSync(outDir)).toHaveLength(2);
    expect(readFileSync(a.path as string).length).toBe(size);
  });

  it('refuses an over-cap file with a clear error on a hosted install with no blob store, naming its open link', async () => {
    vi.stubEnv('MCP_DATA_DIR', '/data');
    const result = await call(chatsvcWith(), fileArgs, fakeSharepoint(docx(INLINE_MAX + 1)));

    expect(result.isError).toBe(true);
    const text = JSON.stringify(result.content);
    expect(text).toMatch(/over the 10485760-byte inline limit/);
    expect(text).toContain(FILE_OPEN_URL);
    expect(readdirSync(outDir)).toHaveLength(0);
  });

  it('refuses an over-cap inline image with a clear error on a hosted install with no blob store', async () => {
    vi.stubEnv('MCP_DATA_DIR', '/data');
    const chatsvc = chatsvcWith(MSGS, {
      fetchImage: vi.fn().mockResolvedValue({ mimeType: 'image/png', data: png(INLINE_MAX + 1) }),
    });
    const result = await call(chatsvc, imageArgs);

    expect(result.isError).toBe(true);
    expect(JSON.stringify(result.content)).toMatch(/inline limit/);
  });

  it('saves to ~/Downloads/microsoft-teams-mcp when TEAMS_OUTPUT_DIR is unset', async () => {
    // A sandboxed HOME: the default dir is under homedir(), and this writes a >10 MiB file.
    const home = mkdtempSync(join(tmpdir(), 'teams-home-'));
    try {
      vi.stubEnv('HOME', home);
      vi.stubEnv('TEAMS_OUTPUT_DIR', '');
      const result = await call(chatsvcWith(), fileArgs, fakeSharepoint(docx(INLINE_MAX + 1)));
      const data = (parseToolResult(result) as { data: Record<string, unknown> }).data;
      expect(data.via).toBe('disk');
      expect(data.path).toMatch(new RegExp(`^${join(home, 'Downloads', 'microsoft-teams-mcp')}/Example plan`));
      expect(readdirSync(join(home, 'Downloads', 'microsoft-teams-mcp'))).toHaveLength(1);
    } finally {
      rmSync(home, { recursive: true, force: true });
    }
  });

  it('refuses an over-cap file that has no open link with the plain too-large error', async () => {
    vi.stubEnv('MCP_DATA_DIR', '/data');
    const noOpenUrl = {
      ...withAttachments(TARGET),
      properties: { files: JSON.stringify([{ fileName: FILE_NAME, fileType: 'docx', objectUrl: FILE_URL }]) },
    };
    const msgs = [rawMsg(T0 + 1 * MIN), noOpenUrl, rawMsg(T0 + 3 * MIN)];
    const result = await call(chatsvcWith(msgs), fileArgs, fakeSharepoint(docx(INLINE_MAX + 1)));

    expect(result.isError).toBe(true);
    const text = JSON.stringify(result.content);
    expect(text).toMatch(/inline limit/);
    expect(text).not.toContain('Open it in SharePoint');
  });
});

describe('teams_get_attachment finds a file by a looser name', () => {
  const ok = () => vi.fn().mockResolvedValue({ mimeType: DOCX_MIME, data: Buffer.from('x'), size: 1 });

  it.each([
    ['ignoring case', 'EXAMPLE PLAN.DOCX'],
    ['without its extension', 'Example plan'],
    ['without its extension, ignoring case', 'example PLAN'],
  ])('matches a shared file %s', async (_label, ref) => {
    const downloadFile = ok();
    const result = await call(chatsvcWith(), { conversation: GROUP, message_id: String(TARGET), ref }, fakeSharepoint(downloadFile));
    expect(result.isError).toBeFalsy();
    expect(downloadFile).toHaveBeenCalledWith(FILE_URL, MAX_FILE_BYTES, { diskMaxBytes: DEFAULT_MAX_DOWNLOAD_BYTES });
  });

  it('matches an inline image ref ignoring case', async () => {
    const chatsvc = chatsvcWith();
    const result = await call(chatsvc, { conversation: GROUP, message_id: String(TARGET), ref: IMAGE_REF.toUpperCase() });
    expect(result.isError).toBeFalsy();
    expect(chatsvc.fetchImage).toHaveBeenCalledWith(IMAGE_URL);
  });

  it('matches a dotted name given without its extension', async () => {
    const files = JSON.stringify([{ fileName: 'v1.2 notes.pdf', fileType: 'pdf', objectUrl: FILE_URL }]);
    const msgs = [{ ...withAttachments(TARGET), properties: { files } }];
    const downloadFile = ok();
    const result = await call(chatsvcWith(msgs), { conversation: GROUP, message_id: String(TARGET), ref: 'v1.2 Notes' }, fakeSharepoint(downloadFile));
    expect(result.isError).toBeFalsy();
    expect(downloadFile).toHaveBeenCalledWith(FILE_URL, MAX_FILE_BYTES, { diskMaxBytes: DEFAULT_MAX_DOWNLOAD_BYTES });
  });

  // macOS screenshot names carry U+202F (narrow no-break space) before AM/PM;
  // a caller typing the name sends a plain space. Verified live 2026-11-12: the
  // refusal's own hint listed a name that looked identical to the ref.
  it.each([
    ['a narrow no-break space', 'Screenshot 2026-11-11 at 11.13.39\u202fAM.png', 'Screenshot 2026-11-11 at 11.13.39 AM.png'],
    ['a no-break space', 'Q3\u00a0plan.pdf', 'Q3 plan.pdf'],
    ['a zero-width space', 'budget\u200b.xlsx', 'budget.xlsx'],
    ['a doubled space', 'two  spaces.txt', 'two spaces.txt'],
    ['a narrow no-break space, without its extension', 'Shot 9.41.02\u202fPM.png', 'shot 9.41.02 pm'],
    ['a plain space for a name with one, given U+202F', 'At 1 PM.png', 'At 1\u202fPM.png'],
  ])('matches a name with %s when the ref differs only in whitespace', async (_label, fileName, ref) => {
    const files = JSON.stringify([{ fileName, fileType: 'png', objectUrl: FILE_URL }]);
    const msgs = [{ ...withAttachments(TARGET), properties: { files } }];
    const downloadFile = ok();
    const result = await call(chatsvcWith(msgs), { conversation: GROUP, message_id: String(TARGET), ref }, fakeSharepoint(downloadFile));
    expect(result.isError).toBeFalsy();
    expect(downloadFile).toHaveBeenCalledWith(FILE_URL, MAX_FILE_BYTES, { diskMaxBytes: DEFAULT_MAX_DOWNLOAD_BYTES });
  });

  it('refuses a whitespace-loose ref that matches more than one file', async () => {
    const files = JSON.stringify([
      { fileName: 'a\u202fb.png', fileType: 'png', objectUrl: FILE_URL },
      { fileName: 'a\u00a0b.png', fileType: 'png', objectUrl: `${FILE_URL}2` },
    ]);
    const msgs = [{ ...withAttachments(TARGET), properties: { files } }];
    const downloadFile = ok();
    const result = await call(chatsvcWith(msgs), { conversation: GROUP, message_id: String(TARGET), ref: 'a b.png' }, fakeSharepoint(downloadFile));
    expect(result.isError).toBe(true);
    expect(downloadFile).not.toHaveBeenCalled();
  });

  it('names an invisible character in the no-match hint, so the caller can see why', async () => {
    const files = JSON.stringify([{ fileName: 'Shot 1.02\u202fPM.png', fileType: 'png', objectUrl: FILE_URL }]);
    const msgs = [{ ...withAttachments(TARGET), properties: { files } }];
    const result = await call(chatsvcWith(msgs), { conversation: GROUP, message_id: String(TARGET), ref: 'nope.png' });
    expect(result.isError).toBe(true);
    expect(JSON.stringify(result.content)).toContain('\\\\u202f');
  });

  it('prefers an exact name over a looser match', async () => {
    const files = JSON.stringify([
      { fileName: 'report', fileType: '', objectUrl: `${FILE_URL}-bare` },
      { fileName: 'report.csv', fileType: 'csv', objectUrl: FILE_URL },
    ]);
    const msgs = [{ ...withAttachments(TARGET), properties: { files } }];
    const downloadFile = ok();
    await call(chatsvcWith(msgs), { conversation: GROUP, message_id: String(TARGET), ref: 'report' }, fakeSharepoint(downloadFile));
    expect(downloadFile).toHaveBeenCalledWith(`${FILE_URL}-bare`, MAX_FILE_BYTES, { diskMaxBytes: DEFAULT_MAX_DOWNLOAD_BYTES });
  });

  it('refuses a name that matches more than one file, listing them', async () => {
    const files = JSON.stringify([
      { fileName: 'report.csv', fileType: 'csv', objectUrl: FILE_URL },
      { fileName: 'report.xlsx', fileType: 'xlsx', objectUrl: `${FILE_URL}x` },
    ]);
    const msgs = [{ ...withAttachments(TARGET), properties: { files } }];
    const downloadFile = ok();
    const result = await call(chatsvcWith(msgs), { conversation: GROUP, message_id: String(TARGET), ref: 'report' }, fakeSharepoint(downloadFile));

    expect(result.isError).toBe(true);
    const text = JSON.stringify(result.content);
    expect(text).toContain('report.csv');
    expect(text).toContain('report.xlsx');
    expect(downloadFile).not.toHaveBeenCalled();
  });

  it('lists the attachment names when nothing matches', async () => {
    const result = await call(chatsvcWith(), { conversation: GROUP, message_id: String(TARGET), ref: 'nope.pdf' });
    expect(result.isError).toBe(true);
    expect(JSON.stringify(result.content)).toContain(FILE_NAME);
  });
});

describe('teams_get_attachment with save', () => {
  const small = Buffer.from('PK\u0003\u0004 small docx');
  /**
   * The caption's fields, from the result's last text block. They sit under
   * `data` when they carry a `note` (deliverFile's), which would collide with
   * the untrusted envelope's own `note`.
   */
  const captionOf = (result: { content?: unknown[] }) => {
    const c = JSON.parse((result.content as Block[]).filter((b) => b.type === 'text').at(-1)!.text!) as {
      data?: Record<string, unknown>;
    } & Record<string, unknown>;
    return c.data ?? c;
  };
  const docx = () => vi.fn().mockResolvedValue({ mimeType: DOCX_MIME, data: small, size: small.length });

  it('writes a small shared file to TEAMS_OUTPUT_DIR and returns its path instead of the bytes', async () => {
    const result = await call(
      chatsvcWith(),
      { conversation: GROUP, message_id: String(TARGET), ref: FILE_NAME, save: true },
      fakeSharepoint(docx()),
    );

    expect(result.isError).toBeFalsy();
    const content = result.content as Block[];
    expect(content.map((b) => b.type)).toEqual(['text']);
    const data = captionOf(result);
    expect(data).toMatchObject({ via: 'disk', name: FILE_NAME, content_available: true, bytes: small.length });
    expect(data.path).toBe(join(outDir, FILE_NAME));
    expect(readFileSync(data.path as string)).toEqual(small);
  });

  it('writes an inline image to the same folder, named by its ref', async () => {
    const result = await call(chatsvcWith(), { conversation: GROUP, message_id: String(TARGET), ref: IMAGE_REF, save: true });

    const data = captionOf(result);
    expect(data).toMatchObject({ via: 'disk', ref: IMAGE_REF });
    expect(data.path).toBe(join(outDir, `${IMAGE_REF}.png`));
    expect(readFileSync(data.path as string)).toEqual(PNG_BYTES);
  });

  it('names a saved JPEG .jpg', async () => {
    const jpeg = Buffer.from([0xff, 0xd8, 0xff, 0xe0, 0, 16]);
    const chatsvc = { ...chatsvcWith(), fetchImage: vi.fn().mockResolvedValue({ mimeType: 'image/jpeg', data: jpeg }) } as unknown as ChatServiceClient;
    const data = captionOf(await call(chatsvc, { conversation: GROUP, message_id: String(TARGET), ref: IMAGE_REF, save: true }));
    expect(data.path).toBe(join(outDir, `${IMAGE_REF}.jpg`));
  });

  it('fails clearly when a hosted server can neither save nor link, instead of returning the image as if saved', async () => {
    vi.stubEnv('MCP_DATA_DIR', '/data');
    const result = await call(chatsvcWith(), { conversation: GROUP, message_id: String(TARGET), ref: IMAGE_REF, save: true });
    expect(result.isError).toBe(true);
    expect(JSON.stringify(result.content)).toMatch(/could not be saved/);
  });

  it('does not save the same attachment twice: the repeat returns the existing path with alreadySaved', async () => {
    const args = { conversation: GROUP, message_id: String(TARGET), ref: FILE_NAME, save: true };
    const first = await call(chatsvcWith(), args, fakeSharepoint(docx()));
    const second = await call(chatsvcWith(), args, fakeSharepoint(docx()));
    const a = captionOf(first);
    const b = captionOf(second);
    expect(a.alreadySaved).toBeUndefined();
    expect(b).toMatchObject({ via: 'disk', path: a.path, alreadySaved: true });
    expect(readdirSync(outDir)).toHaveLength(1);
  });

  it('does not save an inline image twice either', async () => {
    const args = { conversation: GROUP, message_id: String(TARGET), ref: IMAGE_REF, save: true };
    const a = captionOf(await call(chatsvcWith(), args));
    const b = captionOf(await call(chatsvcWith(), args));
    expect(b).toMatchObject({ path: a.path, alreadySaved: true });
    expect(readdirSync(outDir)).toHaveLength(1);
  });

  it('never overwrites a different file that has the same name', async () => {
    const args = { conversation: GROUP, message_id: String(TARGET), ref: FILE_NAME, save: true };
    const first = captionOf(await call(chatsvcWith(), args, fakeSharepoint(docx())));
    const other = Buffer.from('PK changed contents');
    const second = captionOf(
      await call(chatsvcWith(), args, fakeSharepoint(vi.fn().mockResolvedValue({ mimeType: DOCX_MIME, data: other, size: other.length }))),
    );
    expect(second.path).not.toBe(first.path);
    expect(second.alreadySaved).toBeUndefined();
    expect(readdirSync(outDir)).toHaveLength(2);
    expect(readFileSync(first.path as string)).toEqual(small);
  });

  it('dest saves into that folder (created if needed), and a repeat there is not duplicated', async () => {
    const dest = join(outDir, 'worktree', 'inbox', 'teams');
    const args = { conversation: GROUP, message_id: String(TARGET), ref: IMAGE_REF, save: true, dest };
    const a = captionOf(await call(chatsvcWith(), args));
    expect(a.path).toBe(join(dest, `${IMAGE_REF}.png`));
    expect(readFileSync(a.path as string)).toEqual(PNG_BYTES);
    const b = captionOf(await call(chatsvcWith(), args));
    expect(b).toMatchObject({ path: a.path, alreadySaved: true });
    expect(readdirSync(dest)).toHaveLength(1);
  });

  it('dest outside the folders exports may use is refused, writing nothing', async () => {
    const result = await call(chatsvcWith(), { conversation: GROUP, message_id: String(TARGET), ref: IMAGE_REF, save: true, dest: '/etc' });
    expect(result.isError).toBe(true);
    expect(JSON.stringify(result.content)).toMatch(/outside the (folders|directories)/);
  });

  it('dest accepts a git worktree under the home folder', async () => {
    const wt = join(process.env.HOME!, 'wt');
    mkdirSync(wt, { recursive: true });
    writeFileSync(join(wt, '.git'), 'gitdir: /elsewhere\n');
    vi.stubEnv('TEAMS_OUTPUT_DIR', '');
    const result = await call(chatsvcWith(), { conversation: GROUP, message_id: String(TARGET), ref: IMAGE_REF, save: true, dest: join(wt, 'out') });
    expect(result.isError).toBeFalsy();
    expect(captionOf(result).path).toBe(join(realpathSync(wt), 'out', `${IMAGE_REF}.png`));
  });

  it('hands back a download link instead when hosted, since the server disk is unreachable', async () => {
    const puts = stubBlobStore();
    const result = await call(
      chatsvcWith(),
      { conversation: GROUP, message_id: String(TARGET), ref: FILE_NAME, save: true },
      fakeSharepoint(docx()),
    );

    const data = captionOf(result);
    expect(data.via).toBe('link');
    expect(data.downloadUrl).toMatch(new RegExp(`^${BLOB_BASE}/attachments/`));
    expect(puts).toHaveLength(1);
    expect(readdirSync(outDir)).toHaveLength(0);
  });
});

/**
 * A shared file over the 25 MiB read cap (51 MB xlsx, 2026-12-04): fetched
 * ONCE, kept on disk and handed over — never fetched, refused and discarded.
 */
describe('teams_get_attachment hands a large shared file over on disk', () => {
  const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  const fileArgs = { conversation: GROUP, message_id: String(TARGET), ref: FILE_NAME };
  let tmp: string;
  beforeEach(() => {
    tmp = mkdtempSync(join(tmpdir(), 'teams-bigfile-src-'));
  });
  afterEach(() => rmSync(tmp, { recursive: true, force: true }));

  /** The caption: the envelope nests it under data only when a key (note) collides. */
  function captionOf(result: unknown): Record<string, unknown> {
    const parsed = parseToolResult(result as never) as Record<string, unknown>;
    return (parsed.data as Record<string, unknown> | undefined) ?? parsed;
  }

  /** A downloadFile that hands back a temp file on disk, as the client does for a large file. */
  function onDisk(bytes: Buffer) {
    const path = join(tmp, 'download.bin');
    writeFileSync(path, bytes);
    return vi.fn().mockResolvedValue({ mimeType: XLSX_MIME, path, size: bytes.length });
  }

  it('save: true moves the downloaded file into the download folder and returns its path, in one fetch', async () => {
    const bytes = Buffer.from('pretend-51-MB-workbook');
    const downloadFile = onDisk(bytes);
    const result = await call(chatsvcWith(), { ...fileArgs, save: true, convert: 'none' }, fakeSharepoint(downloadFile));

    expect(result.isError).toBeFalsy();
    const data = captionOf(result);
    expect(data).toMatchObject({ via: 'disk', content_available: true, bytes: bytes.length, mimeType: XLSX_MIME });
    expect(String(data.path).startsWith(outDir)).toBe(true);
    expect(String(data.path)).toMatch(/Example plan\.docx$/);
    expect(readFileSync(String(data.path))).toEqual(bytes);
    expect(existsSync(join(tmp, 'download.bin'))).toBe(false);
    expect(downloadFile).toHaveBeenCalledTimes(1);
    expect(downloadFile).toHaveBeenCalledWith(FILE_URL, MAX_FILE_BYTES, { diskMaxBytes: DEFAULT_MAX_DOWNLOAD_BYTES });
  });

  it('never overwrites a file already in the download folder', async () => {
    writeFileSync(join(outDir, 'Example plan.docx'), 'older');
    const result = await call(chatsvcWith(), { ...fileArgs, save: true }, fakeSharepoint(onDisk(Buffer.from('new'))));
    const data = captionOf(result);
    expect(data.path).not.toBe(join(outDir, 'Example plan.docx'));
    expect(readFileSync(join(outDir, 'Example plan.docx'), 'utf8')).toBe('older');
    expect(readFileSync(String(data.path), 'utf8')).toBe('new');
  });

  it('a repeat save of the same large file returns the existing path, alreadySaved, and cleans up the new download', async () => {
    const bytes = Buffer.from('pretend-51-MB-workbook');
    const first = captionOf(await call(chatsvcWith(), { ...fileArgs, save: true, convert: 'none' }, fakeSharepoint(onDisk(bytes))));
    const second = captionOf(await call(chatsvcWith(), { ...fileArgs, save: true, convert: 'none' }, fakeSharepoint(onDisk(bytes))));
    expect(second).toMatchObject({ path: first.path, alreadySaved: true });
    expect(readdirSync(outDir)).toHaveLength(1);
    expect(existsSync(join(tmp, 'download.bin'))).toBe(false);
  });

  it('without save, a file over the read cap is saved rather than refused, saying conversion was skipped', async () => {
    const result = await call(chatsvcWith(), fileArgs, fakeSharepoint(onDisk(Buffer.from('big'))));
    expect(result.isError).toBeFalsy();
    const data = captionOf(result);
    expect(data).toMatchObject({ via: 'disk', content_available: true });
    expect(String(data.note)).toMatch(/25 MB/);
  });

  it('max_bytes raises the on-disk cap', async () => {
    const downloadFile = onDisk(Buffer.from('x'));
    await call(chatsvcWith(), { ...fileArgs, save: true, max_bytes: 3 * 1024 ** 3 }, fakeSharepoint(downloadFile));
    expect(downloadFile).toHaveBeenCalledWith(FILE_URL, MAX_FILE_BYTES, { diskMaxBytes: 3 * 1024 ** 3 });
  });

  it('max_bytes below 25 MiB is honoured, not silently raised to the read cap (#166)', async () => {
    const downloadFile = onDisk(Buffer.from('x'));
    await call(chatsvcWith(), { ...fileArgs, save: true, max_bytes: 1000 }, fakeSharepoint(downloadFile));
    expect(downloadFile).toHaveBeenCalledWith(FILE_URL, 1000, { diskMaxBytes: 1000 });
  });

  it('a too_large refusal tells the caller about max_bytes and the env var (#166)', async () => {
    const downloadFile = vi.fn().mockRejectedValue(
      new McpToolError('The file is 2048 MB, larger than the 1024 MB download limit.', { kind: 'too_large', hint: 'Open it with its link.' }),
    );
    const result = await call(chatsvcWith(), { ...fileArgs, save: true }, fakeSharepoint(downloadFile));
    expect(result.isError).toBe(true);
    expect(errorText(result)).toMatch(/max_bytes/);
    expect(errorText(result)).toMatch(/TEAMS_MAX_DOWNLOAD_BYTES/);
  });

  it('TEAMS_MAX_DOWNLOAD_BYTES sets the default on-disk cap', async () => {
    vi.stubEnv('TEAMS_MAX_DOWNLOAD_BYTES', '123456789');
    const downloadFile = onDisk(Buffer.from('x'));
    await call(chatsvcWith(), { ...fileArgs, save: true }, fakeSharepoint(downloadFile));
    expect(downloadFile).toHaveBeenCalledWith(FILE_URL, MAX_FILE_BYTES, { diskMaxBytes: 123456789 });
  });

  it('a file refused for its size is a clear error naming the size and limit, not content_available: false', async () => {
    const downloadFile = vi.fn().mockRejectedValue(
      new McpToolError('The file is 2048 MB, larger than the 1024 MB download limit.', { kind: 'too_large', hint: 'raise max_bytes' }),
    );
    const result = await call(chatsvcWith(), { ...fileArgs, save: true }, fakeSharepoint(downloadFile));
    expect(result.isError).toBe(true);
    expect(errorText(result)).toMatch(/2048 MB.*1024 MB/);
    expect(errorText(result)).not.toMatch(/content_available/);
  });

  it('on a hosted install, streams a large file to the host and hands it over as a download link', async () => {
    const puts = stubBlobStore();
    vi.stubEnv('MCP_DATA_DIR', '/data');
    const bytes = Buffer.from('pretend-51-MB-workbook');
    const downloadFile = onDisk(bytes);
    const result = await call(chatsvcWith(), { ...fileArgs, save: true }, fakeSharepoint(downloadFile));

    expect(result.isError).toBeFalsy();
    const data = captionOf(result);
    expect(data).toMatchObject({ via: 'link', content_available: true, bytes: bytes.length });
    expect(String(data.downloadUrl)).toMatch(new RegExp(`^${BLOB_BASE}/attachments/`));
    expect(puts).toHaveLength(1);
    expect(puts[0].bytes).toBe(bytes.length);
    expect(existsSync(join(tmp, 'download.bin'))).toBe(false);
    expect(downloadFile).toHaveBeenCalledWith(FILE_URL, MAX_FILE_BYTES, { diskMaxBytes: DEFAULT_HOSTED_MAX_DOWNLOAD_BYTES });
  });
});

describe('a shared image SharePoint refuses, with a Teams preview', () => {
  const SHOT = 'Screenshot at 12.36.04\u202fPM.png';
  const PREVIEW_REF = '0-wus-d10-0123456789abcdef0123456789abcdef';
  const PREVIEW = `https://in-api.asm.skype.com/v1/objects/${PREVIEW_REF}/views`;
  const REFUSED = new McpToolError('Refused (403).', { status: 403, kind: 'http' });

  function shared(over: Record<string, unknown> = {}): RawMessage {
    const file = {
      fileName: SHOT,
      fileType: 'png',
      openUrl: 'https://example-my.sharepoint.com/:i:/g/shot',
      objectUrl: 'https://example-my.sharepoint.com/personal/x/shot.png',
      filePreview: { previewUrl: `${PREVIEW}/imgo`, previewWidth: 3008, previewHeight: 1652 },
      ...over,
    };
    return { ...rawMsg(TARGET, { text: 'see' }), properties: { files: JSON.stringify([file]) } };
  }
  const get = (chatsvc: ChatServiceClient, download: unknown, args: Record<string, unknown> = {}, ref = SHOT) =>
    call(chatsvc, { conversation: GROUP, message_id: String(TARGET), ref, ...args }, fakeSharepoint(download as SharePointClient['downloadFile']));
  const lastText = (r: { content?: unknown[] }) => JSON.parse((r.content!.at(-1) as { text: string }).text) as Record<string, any>;

  it('returns the full-size preview, labelled as one, with why the original was refused', async () => {
    const chatsvc = chatsvcWith([shared()]);
    const result = await get(chatsvc, vi.fn().mockRejectedValue(REFUSED));
    expect(chatsvc.fetchImage).toHaveBeenCalledTimes(1);
    expect(chatsvc.fetchImage).toHaveBeenCalledWith(`${PREVIEW}/imgpsh_fullsize`, MAX_FILE_BYTES);
    expect((result.content as Block[])[0]).toEqual({ type: 'image', data: PNG_BYTES.toString('base64'), mimeType: 'image/png' });
    expect(lastText(result)).toMatchObject({
      name: SHOT,
      content_available: false,
      content_source: 'preview',
      width: 3008,
      height: 1652,
      original_unavailable: expect.stringMatching(/cannot open this file on example-my\.sharepoint\.com/),
      message_id: String(TARGET),
    });
  });

  it('saves it under a name that says it is a preview', async () => {
    const out = lastText(await get(chatsvcWith([shared()]), vi.fn().mockRejectedValue(REFUSED), { save: true }));
    expect(out.path).toMatch(/PM \(Teams preview\)\.png$/);
    expect(readFileSync(out.path)).toEqual(PNG_BYTES);
  });

  it('asks for no preview when the original downloads', async () => {
    const chatsvc = chatsvcWith([shared()]);
    const result = await get(chatsvc, vi.fn().mockResolvedValue({ mimeType: 'image/png', data: PNG_BYTES, size: 8 }));
    expect(chatsvc.fetchImage).not.toHaveBeenCalled();
    expect(lastText(result)).toMatchObject({ content_available: true });
    expect(lastText(result).content_source).toBeUndefined();
  });

  it.each([
    ['the message carries none', { filePreview: null }],
    ['it is on another host', { filePreview: { previewUrl: 'https://evil.example/v1/objects/x/views/imgo' } }],
    ['the file is not an image', { fileType: 'pdf', fileName: 'Plan.pdf' }],
  ])('keeps the details and link when %s', async (_why, over) => {
    const chatsvc = chatsvcWith([shared(over)]);
    const out = parseToolResult(await get(chatsvc, vi.fn().mockRejectedValue(REFUSED), {}, (over as { fileName?: string }).fileName)) as Record<string, any>;
    expect(chatsvc.fetchImage).not.toHaveBeenCalled();
    expect(out).toMatchObject({ content_available: false, hint: expect.stringMatching(/cannot open this file/) });
    expect(out.content_source).toBeUndefined();
  });

  it('uses the preview only when access is refused, not for another failure', async () => {
    const chatsvc = chatsvcWith([shared()]);
    const out = parseToolResult(await get(chatsvc, vi.fn().mockRejectedValue(new Error('no token')))) as Record<string, any>;
    expect(chatsvc.fetchImage).not.toHaveBeenCalled();
    expect(out.content_available).toBe(false);
  });

  it.each([
    ['fails', vi.fn().mockRejectedValue(new McpToolError('Teams answered 404.', { status: 404 })), /404/],
    ['is not an image', vi.fn().mockResolvedValue({ mimeType: 'text/html', data: Buffer.from('x') }), /text\/html/],
  ])('keeps the details and link, saying so, when the preview %s', async (_why, fetchImage, why) => {
    const out = parseToolResult(await get(chatsvcWith([shared()], { fetchImage }), vi.fn().mockRejectedValue(REFUSED))) as Record<string, any>;
    expect(out).toMatchObject({ content_available: false, hint: expect.stringMatching(/cannot open this file/) });
    expect(out.preview_error).toMatch(why);
  });
});
