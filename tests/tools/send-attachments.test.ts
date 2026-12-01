import { mkdirSync, mkdtempSync, writeFileSync } from 'node:fs';
import { homedir } from 'node:os';
import { join } from 'node:path';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createTestHarness, parseToolResult } from '@chrischall/mcp-utils/test';
import { McpToolError } from '@chrischall/mcp-utils';
import { registerSendTools } from '../../src/tools/send.js';
import { registerEditTools } from '../../src/tools/edit.js';
import type { ChatServiceClient, RawMessage } from '../../src/chatsvc.js';
import type { AttachmentUploader, Destination, UploadedFile } from '../../src/file-upload.js';
import { ME, OTHER, fakeChatsvc, rawConv, rawMsg } from './fake-chatsvc.js';

const T0 = 1_760_000_000_000;
const GROUP = '19:group0001@thread.v2';
const CHANNEL = '19:chan0001@thread.tacv2';
const MY = 'contoso-my.sharepoint.com';
const EMPTY_ZIP = Buffer.from([0x50, 0x4b, 0x05, 0x06, ...new Array(18).fill(0)]);

const CONVS = [rawConv(GROUP, { topic: 'Project Falcon', at: T0 }), rawConv(CHANNEL, { topic: 'Design', at: T0 })];

/** An uploader that records what it was asked and "stores" each file. */
function fakeUploader(opts: { failUpload?: Error; failShare?: Error } = {}) {
  const uploads: Array<{ dest: Destination; fileName: string; size: number }> = [];
  const upload = vi.fn(async (dest: Destination, f: { fileName: string; mimeType: string; bytes: Uint8Array }): Promise<UploadedFile> => {
    if (opts.failUpload) throw opts.failUpload;
    uploads.push({ dest, fileName: f.fileName, size: f.bytes.length });
    const site = `https://${MY}/personal/me_contoso_com`;
    return {
      name: f.fileName,
      size: f.bytes.length,
      fileType: f.fileName.split('.').pop() ?? '',
      driveId: 'b!d',
      itemId: `item-${uploads.length}`,
      uniqueId: `0000000${uploads.length}-0000-4000-8000-000000000000`,
      siteUrl: site,
      objectUrl: `${site}/Documents/Microsoft%20Teams%20Chat%20Files/${encodeURIComponent(f.fileName)}`,
      webUrl: `${site}/Documents/Microsoft%20Teams%20Chat%20Files/${encodeURIComponent(f.fileName)}?web=1`,
    };
  });
  const share = vi.fn(async (_f: UploadedFile, _ids: readonly string[]) => {
    if (opts.failShare) throw opts.failShare;
  });
  const uploader: AttachmentUploader = { upload, share };
  return { uploader, upload, share, uploads };
}

type SendBody = { content: string; clientmessageid: string; properties: Record<string, unknown> };

function chat(extra: Record<string, unknown> = {}) {
  const stored: RawMessage[] = [rawMsg(T0, { text: 'hi' })];
  const sendMessage = vi.fn(async (conv: string, body: SendBody) => {
    stored.push({ ...rawMsg(T0 + 1000, { text: body.content, fromMe: true, conv }), clientmessageid: body.clientmessageid });
    return { id: String(T0 + 1000) };
  });
  const chatsvc = fakeChatsvc(CONVS, {
    meDisplayName: vi.fn().mockResolvedValue('Me Myself'),
    sendMessage,
    getMessages: vi.fn(async () => [...stored].reverse()),
    getThread: vi.fn(async () => ({ id: GROUP, members: [{ id: ME }, { id: OTHER }, { id: '28:bot-id' }] })),
    ...extra,
  });
  return { chatsvc, sendMessage, stored };
}

const ENV = { TEAMS_ONEDRIVE_HOST: MY };

async function run(chatsvc: ChatServiceClient, files: AttachmentUploader, tool: string, args: Record<string, unknown>) {
  const h = await createTestHarness((server) => {
    registerSendTools(server, { chatsvc, files, env: ENV });
    registerEditTools(server, { chatsvc, files, env: ENV });
  });
  try {
    const first = await h.callTool(tool, args);
    if (first.isError) return { first, second: undefined, preview: undefined, data: undefined };
    const preview = parseToolResult<{ confirmToken?: string; preview?: Record<string, unknown> }>(first);
    const second = await h.callTool(tool, { ...args, confirmToken: preview.confirmToken });
    return { first, second, preview, data: second.isError ? undefined : (parseToolResult(second) as Record<string, unknown>) };
  } finally {
    await h.close();
  }
}

/** Phase 1 only — the dry-run preview. */
async function previewOnly(chatsvc: ChatServiceClient, files: AttachmentUploader, tool: string, args: Record<string, unknown>) {
  const h = await createTestHarness((server) => {
    registerSendTools(server, { chatsvc, files, env: ENV });
    registerEditTools(server, { chatsvc, files, env: ENV });
  });
  try {
    return await h.callTool(tool, args);
  } finally {
    await h.close();
  }
}

const errorText = (r: { content?: unknown[] }) => (r.content?.[0] as { text?: string })?.text ?? '';
const unwrap = (d: Record<string, unknown> | undefined) => {
  const { untrusted_content: _u, note: _n, ...rest } = d ?? {};
  return rest;
};

const dir = () => mkdtempSync(join(homedir(), 'send-attach-'));

const ENV_KEYS = ['MCP_CONFIRM_MODE', 'MCP_CONFIRM_TTL_SECONDS', 'MCP_CONFIRM_SECRET'] as const;
let saved: Record<string, string | undefined>;
beforeEach(() => {
  saved = Object.fromEntries(ENV_KEYS.map((k) => [k, process.env[k]]));
  for (const k of ENV_KEYS) delete process.env[k];
});
afterEach(() => {
  for (const k of ENV_KEYS) (saved[k] === undefined ? delete process.env[k] : (process.env[k] = saved[k]));
});

describe('teams_send_message — attachments', () => {
  it('dry-run preview lists each file (name, size, type, destination) and uploads and sends nothing', async () => {
    const d = dir();
    writeFileSync(join(d, 'notes.txt'), 'hello');
    writeFileSync(join(d, 'bundle.zip'), EMPTY_ZIP);
    const { chatsvc, sendMessage } = chat();
    const { uploader, upload, share } = fakeUploader();
    const r = await previewOnly(chatsvc, uploader, 'teams_send_message', {
      conversation: GROUP,
      text: 'files',
      attachments: [{ path: join(d, 'notes.txt') }, { path: join(d, 'bundle.zip') }],
    });
    expect(r.isError).toBeFalsy();
    const p = parseToolResult<{ confirmToken?: string; preview?: Record<string, unknown> }>(r);
    expect(p.confirmToken).toBeTruthy();
    const files = p.preview?.attachments as Array<Record<string, unknown>>;
    expect(files).toEqual([
      expect.objectContaining({ name: 'notes.txt', size_bytes: 5, type: 'text/plain', destination: `OneDrive (${MY}) › Microsoft Teams Chat Files/notes.txt` }),
      expect.objectContaining({ name: 'bundle.zip', size_bytes: EMPTY_ZIP.length, type: 'application/zip' }),
    ]);
    expect(files[0].sha256).toMatch(/^[0-9a-f]{64}$/);
    expect(String(p.preview?.shared_with)).toMatch(/1 chat member/);
    expect(String(p.preview?.not_shared_with)).toContain('28:bot-id');
    expect(upload).not.toHaveBeenCalled();
    expect(share).not.toHaveBeenCalled();
    expect(sendMessage).not.toHaveBeenCalled();
  });

  it('on confirm uploads a single small file, shares it with the members, and posts it as a file card', async () => {
    const d = dir();
    writeFileSync(join(d, 'notes.txt'), 'hello');
    const { chatsvc, sendMessage } = chat();
    const { uploader, uploads, share } = fakeUploader();
    const { data } = await run(chatsvc, uploader, 'teams_send_message', {
      conversation: GROUP,
      text: 'here you go',
      attachments: [{ path: join(d, 'notes.txt') }],
    });
    expect(uploads).toEqual([{ dest: { kind: 'onedrive', host: MY, folder: 'Microsoft Teams Chat Files' }, fileName: 'notes.txt', size: 5 }]);
    expect(share.mock.calls[0][1]).toEqual([OTHER.slice('8:orgid:'.length)]);
    const [, body] = sendMessage.mock.calls[0]!;
    const cards = JSON.parse(body.properties.files as string) as Array<Record<string, unknown>>;
    expect(cards).toHaveLength(1);
    expect(cards[0]).toMatchObject({ '@type': 'http://schema.skype.com/File', fileName: 'notes.txt', fileType: 'txt' });
    const out = unwrap(data);
    expect(out).toMatchObject({ status: 'sent', message_id: String(T0 + 1000) });
    expect(out.attachments).toEqual([
      { name: 'notes.txt', size_bytes: 5, url: expect.stringContaining('notes.txt') },
    ]);
  });

  it('sends a zip, and a file-only message with no text', async () => {
    const d = dir();
    writeFileSync(join(d, 'bundle.zip'), EMPTY_ZIP);
    const { chatsvc, sendMessage } = chat();
    const { uploader } = fakeUploader();
    const { data } = await run(chatsvc, uploader, 'teams_send_message', { conversation: GROUP, attachments: [{ path: join(d, 'bundle.zip') }] });
    expect(unwrap(data).status).toBe('sent');
    const [, body] = sendMessage.mock.calls[0]!;
    expect(JSON.parse(body.properties.files as string)[0].fileName).toBe('bundle.zip');
  });

  it('refuses a call with neither text nor attachments', async () => {
    const { chatsvc } = chat();
    const r = await previewOnly(chatsvc, fakeUploader().uploader, 'teams_send_message', { conversation: GROUP });
    expect(r.isError).toBe(true);
    expect(errorText(r)).toMatch(/text or attachments/i);
  });

  it('refuses an over-limit file at preview, before anything is uploaded or sent', async () => {
    const d = dir();
    writeFileSync(join(d, 'big.bin'), Buffer.alloc(16));
    const { chatsvc, sendMessage } = chat();
    const { uploader, upload } = fakeUploader();
    const h = await createTestHarness((server) => registerSendTools(server, { chatsvc, files: uploader, env: ENV, maxAttachmentBytes: 8 }));
    try {
      const r = await h.callTool('teams_send_message', { conversation: GROUP, text: 'x', attachments: [{ path: join(d, 'big.bin') }] });
      expect(r.isError).toBe(true);
      expect(errorText(r)).toMatch(/over the .*limit/i);
    } finally {
      await h.close();
    }
    expect(upload).not.toHaveBeenCalled();
    expect(sendMessage).not.toHaveBeenCalled();
  });

  it('refuses a missing path', async () => {
    const { chatsvc } = chat();
    const r = await previewOnly(chatsvc, fakeUploader().uploader, 'teams_send_message', {
      conversation: GROUP,
      text: 'x',
      attachments: [{ path: join(dir(), 'missing.pdf') }],
    });
    expect(r.isError).toBe(true);
    expect(errorText(r)).toMatch(/missing\.pdf.*does not exist/i);
  });

  it('refuses a directory', async () => {
    const d = dir();
    mkdirSync(join(d, 'folder'));
    const { chatsvc } = chat();
    const r = await previewOnly(chatsvc, fakeUploader().uploader, 'teams_send_message', {
      conversation: GROUP,
      text: 'x',
      attachments: [{ path: join(d, 'folder') }],
    });
    expect(r.isError).toBe(true);
    expect(errorText(r)).toMatch(/directory/i);
  });

  it('refuses on confirm when the file changed after the preview', async () => {
    const d = dir();
    const p = join(d, 'notes.txt');
    writeFileSync(p, 'v1');
    const { chatsvc, sendMessage } = chat();
    const { uploader, upload } = fakeUploader();
    const h = await createTestHarness((server) => registerSendTools(server, { chatsvc, files: uploader, env: ENV }));
    try {
      const args = { conversation: GROUP, text: 'x', attachments: [{ path: p }] };
      const first = parseToolResult<{ confirmToken?: string }>(await h.callTool('teams_send_message', args));
      writeFileSync(p, 'v2 changed');
      const second = await h.callTool('teams_send_message', { ...args, confirmToken: first.confirmToken });
      expect(second.isError).toBe(true);
      expect(errorText(second)).toMatch(/DRAFT_CHANGED/);
    } finally {
      await h.close();
    }
    expect(upload).not.toHaveBeenCalled();
    expect(sendMessage).not.toHaveBeenCalled();
  });

  it('never sends without the file: an upload failure is the error, and nothing is posted', async () => {
    const d = dir();
    writeFileSync(join(d, 'a.txt'), 'a');
    const { chatsvc, sendMessage } = chat();
    const { uploader } = fakeUploader({
      failUpload: new McpToolError('SharePoint refused to save "a.txt" (403): this needs write access to your OneDrive (delegated permission MyFiles.Write).', { status: 403 }),
    });
    const { second } = await run(chatsvc, uploader, 'teams_send_message', { conversation: GROUP, text: 'x', attachments: [{ path: join(d, 'a.txt') }] });
    expect(second?.isError).toBe(true);
    expect(errorText(second!)).toMatch(/MyFiles\.Write/);
    expect(sendMessage).not.toHaveBeenCalled();
  });

  it('a sharing failure stops the send and says which files were already uploaded', async () => {
    const d = dir();
    writeFileSync(join(d, 'a.txt'), 'a');
    const { chatsvc, sendMessage } = chat();
    const { uploader } = fakeUploader({ failShare: new McpToolError('SharePoint refused to share "a.txt" (403).', { status: 403 }) });
    const { second } = await run(chatsvc, uploader, 'teams_send_message', { conversation: GROUP, text: 'x', attachments: [{ path: join(d, 'a.txt') }] });
    expect(second?.isError).toBe(true);
    expect(errorText(second!)).toMatch(/share/i);
    expect(errorText(second!)).toMatch(/a\.txt/);
    expect(sendMessage).not.toHaveBeenCalled();
  });

  it('shares nothing in the self-chat', async () => {
    const d = dir();
    writeFileSync(join(d, 'a.txt'), 'a');
    const { chatsvc } = chat();
    const { uploader, share } = fakeUploader();
    const { data } = await run(chatsvc, uploader, 'teams_send_message', { conversation: '48:notes', attachments: [{ path: join(d, 'a.txt') }] });
    expect(unwrap(data).status).toBe('sent');
    expect(share.mock.calls.every((c) => c[1].length === 0)).toBe(true);
  });

  it("refuses a channel whose team site is unknown, naming the problem, before uploading", async () => {
    const d = dir();
    writeFileSync(join(d, 'a.txt'), 'a');
    const { chatsvc } = chat();
    const { uploader, upload } = fakeUploader();
    const r = await previewOnly(chatsvc, uploader, 'teams_send_message', { conversation: CHANNEL, text: 'x', attachments: [{ path: join(d, 'a.txt') }] });
    expect(r.isError).toBe(true);
    expect(errorText(r)).toMatch(/SharePoint site/);
    expect(upload).not.toHaveBeenCalled();
  });

  it('accepts inline base64', async () => {
    const { chatsvc, sendMessage } = chat();
    const { uploader } = fakeUploader();
    const { data } = await run(chatsvc, uploader, 'teams_send_message', {
      conversation: GROUP,
      text: 'x',
      attachments: [{ inline: { filename: 'hi.txt', contentBase64: Buffer.from('hi').toString('base64') } }],
    });
    expect(unwrap(data).status).toBe('sent');
    expect(JSON.parse(sendMessage.mock.calls[0]![1].properties.files as string)[0].fileName).toBe('hi.txt');
  });
});

describe('teams_edit_message — attachments', () => {
  it('adds the files to the message, keeping the files it already had', async () => {
    const d = dir();
    writeFileSync(join(d, 'b.txt'), 'b');
    const old = JSON.stringify([{ fileName: 'old.pdf', itemid: 'x' }]);
    const mine: RawMessage = { ...rawMsg(T0 + 5, { text: 'original', fromMe: true }), messagetype: 'RichText/Html', properties: { files: old } };
    let current = mine;
    const editMessage = vi.fn(async (_c: string, _id: string, body: { content: string }) => {
      current = { ...current, content: body.content };
    });
    const { chatsvc } = chat({ getMessage: vi.fn(async () => current), editMessage });
    const { uploader } = fakeUploader();
    const { data, preview } = await run(chatsvc, uploader, 'teams_edit_message', {
      conversation: GROUP,
      message_id: mine.id,
      text: 'original',
      attachments: [{ path: join(d, 'b.txt') }],
    });
    expect((preview?.preview?.attachments as unknown[]).length).toBe(1);
    const body = editMessage.mock.calls[0]![2] as unknown as { properties: { files: string } };
    expect((JSON.parse(body.properties.files) as Array<{ fileName: string }>).map((f) => f.fileName)).toEqual(['old.pdf', 'b.txt']);
    expect(unwrap(data)).toMatchObject({ status: 'edited', attachments: [{ name: 'b.txt', size_bytes: 1 }] });
  });
});
