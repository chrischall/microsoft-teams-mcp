import { mkdirSync, mkdtempSync, symlinkSync, writeFileSync } from 'node:fs';
import { homedir, tmpdir } from 'node:os';
import { join } from 'node:path';
import { createHash } from 'node:crypto';
import { describe, expect, it } from 'vitest';
import {
  attachmentRoots,
  MAX_ATTACHMENT_BYTES,
  resolveAttachments,
  type AttachmentInput,
} from '../src/attachments.js';

/** A fresh directory under the (per-test-run, throwaway) HOME. */
function homeDir(): string {
  return mkdtempSync(join(homedir(), 'attach-'));
}

const sha = (b: Buffer) => createHash('sha256').update(b).digest('hex');

/** A minimal but real zip: an empty archive's end-of-central-directory record. */
const EMPTY_ZIP = Buffer.from([0x50, 0x4b, 0x05, 0x06, ...new Array(18).fill(0)]);

const env = (extra: Record<string, string> = {}): NodeJS.ProcessEnv => ({ ...extra });
const resolve = (items: AttachmentInput[], extra: Record<string, string> = {}, maxBytes?: number) =>
  resolveAttachments(items, { env: env(extra), hosted: false, store: null, ...(maxBytes !== undefined ? { maxBytes } : {}) });

describe('resolveAttachments — local paths', () => {
  it('reads a single small file named by path: name, size, type and SHA-256', async () => {
    const dir = homeDir();
    const p = join(dir, 'notes.txt');
    writeFileSync(p, 'hello teams');
    const [f] = await resolve([{ path: p }]);
    expect(f.fileName).toBe('notes.txt');
    expect(f.sizeBytes).toBe(11);
    expect(f.mimeType).toBe('text/plain');
    expect(f.sha256).toBe(sha(Buffer.from('hello teams')));
    expect(f.origin).toBe('path');
    expect(Buffer.from(f.bytes).toString()).toBe('hello teams');
  });

  it('accepts any file type — a zip — with no MIME allowlist', async () => {
    const dir = homeDir();
    const p = join(dir, 'bundle.zip');
    writeFileSync(p, EMPTY_ZIP);
    const [f] = await resolve([{ path: p }]);
    expect(f.fileName).toBe('bundle.zip');
    expect(f.mimeType).toBe('application/zip');
    expect(f.sizeBytes).toBe(EMPTY_ZIP.length);
  });

  it('accepts a file with no extension, sent as application/octet-stream', async () => {
    const dir = homeDir();
    const p = join(dir, 'Makefile');
    writeFileSync(p, 'all:\n');
    const [f] = await resolve([{ path: p }]);
    expect(f.mimeType).toBe('application/octet-stream');
  });

  it('renames the file when name is given', async () => {
    const dir = homeDir();
    const p = join(dir, 'a.txt');
    writeFileSync(p, 'x');
    const [f] = await resolve([{ path: p, name: 'Q3 report.txt' }]);
    expect(f.fileName).toBe('Q3 report.txt');
  });

  it('refuses a file over the size limit before reading it', async () => {
    const dir = homeDir();
    const p = join(dir, 'big.bin');
    writeFileSync(p, Buffer.alloc(2048));
    await expect(resolve([{ path: p }], {}, 1024)).rejects.toThrow(/over the .*limit/i);
  });

  it('has a fleet-sane default cap', () => {
    expect(MAX_ATTACHMENT_BYTES).toBe(100 * 1024 * 1024);
  });

  it('refuses a missing path, naming it', async () => {
    const p = join(homeDir(), 'nope.txt');
    await expect(resolve([{ path: p }])).rejects.toThrow(/nope\.txt.*(does not exist|cannot be read)/i);
  });

  it('refuses a directory', async () => {
    const dir = homeDir();
    mkdirSync(join(dir, 'folder'));
    await expect(resolve([{ path: join(dir, 'folder') }])).rejects.toThrow(/is a directory/i);
  });

  it('refuses a path outside the home and temp folders', async () => {
    await expect(resolve([{ path: '/etc/hosts' }])).rejects.toThrow(/outside/i);
  });

  it('accepts a file in the OS temp folder by default (where agent tools stage files)', async () => {
    const staged = mkdtempSync(join(tmpdir(), 'staged-'));
    const p = join(staged, 'table.png');
    writeFileSync(p, 'x');
    const [f] = await resolve([{ path: p }]);
    expect(f.fileName).toBe('table.png');
  });

  it('refuses the temp folder once TEAMS_UPLOAD_DIRS names other folders', async () => {
    const staged = mkdtempSync(join(tmpdir(), 'staged-'));
    const p = join(staged, 'table.png');
    writeFileSync(p, 'x');
    await expect(resolve([{ path: p }], { TEAMS_UPLOAD_DIRS: '/nonexistent-allowed' })).rejects.toThrow(/outside/i);
  });

  it('accepts a path outside home when TEAMS_UPLOAD_DIRS allows its directory', async () => {
    const outside = mkdtempSync(join(tmpdir(), 'allowed-'));
    const p = join(outside, 'x.txt');
    writeFileSync(p, 'x');
    const [f] = await resolve([{ path: p }], { TEAMS_UPLOAD_DIRS: outside });
    expect(f.fileName).toBe('x.txt');
  });

  it('refuses a symlink that leads out of the allowed folders', async () => {
    const outside = mkdtempSync(join(tmpdir(), 'target-'));
    writeFileSync(join(outside, 'secret.txt'), 's');
    const dir = homeDir();
    symlinkSync(join(outside, 'secret.txt'), join(dir, 'link.txt'));
    await expect(resolve([{ path: join(dir, 'link.txt') }])).rejects.toThrow(/outside|symbolic link/i);
  });

  it('refuses hidden files and files in hidden folders (credential stores)', async () => {
    const dir = homeDir();
    mkdirSync(join(dir, '.ssh'));
    writeFileSync(join(dir, '.ssh', 'id_ed25519.txt'), 'k');
    writeFileSync(join(dir, '.env'), 'k');
    await expect(resolve([{ path: join(dir, '.ssh', 'id_ed25519.txt') }])).rejects.toThrow(/hidden/i);
    await expect(resolve([{ path: join(dir, '.env') }])).rejects.toThrow(/hidden/i);
  });

  it('refuses a relative path (only explicit absolute or ~ paths are read)', async () => {
    await expect(resolve([{ path: 'notes.txt' }])).rejects.toThrow(/absolute/i);
  });

  it('refuses a path on a hosted deployment, pointing at teams_upload_slots', async () => {
    const dir = homeDir();
    const p = join(dir, 'a.txt');
    writeFileSync(p, 'x');
    await expect(resolveAttachments([{ path: p }], { env: env(), hosted: true, store: null })).rejects.toThrow(/remote|inline/i);
  });

  it('refuses two attachments with the same name', async () => {
    const dir = homeDir();
    writeFileSync(join(dir, 'a.txt'), 'x');
    await expect(resolve([{ path: join(dir, 'a.txt') }, { inline: { filename: 'a.txt', contentBase64: 'eA==' } }])).rejects.toThrow(
      /same name/i,
    );
  });

  it('refuses an item that names no source, or two', async () => {
    await expect(resolve([{} as AttachmentInput])).rejects.toThrow(/exactly one/i);
    await expect(resolve([{ path: '/x', blobKey: 'uploads/x' } as AttachmentInput])).rejects.toThrow(/exactly one/i);
  });
});

describe('resolveAttachments — inline and blob', () => {
  it('decodes an inline file strictly and infers its type from the name', async () => {
    const [f] = await resolve([{ inline: { filename: 'hi.txt', contentBase64: Buffer.from('hi').toString('base64') } }]);
    expect(f.fileName).toBe('hi.txt');
    expect(f.mimeType).toBe('text/plain');
    expect(f.origin).toBe('inline');
  });

  it('refuses an oversize inline file', async () => {
    await expect(
      resolve([{ inline: { filename: 'x.bin', contentBase64: Buffer.alloc(4096).toString('base64') } }], {}, 1024),
    ).rejects.toThrow(/limit|larger|over/i);
  });

  it('refuses a blobKey when there is no blob store', async () => {
    await expect(resolve([{ blobKey: 'uploads/x/eA' }])).rejects.toThrow(/blob store/i);
  });
});

describe('attachmentRoots', () => {
  it('defaults to the home folder and the OS temp folder (where agent tools write, e.g. /private/var/folders/... on macOS)', () => {
    expect(attachmentRoots({})).toEqual([homedir(), tmpdir()]);
  });

  it('takes TEAMS_UPLOAD_DIRS, path-delimiter separated, instead', () => {
    expect(attachmentRoots({ TEAMS_UPLOAD_DIRS: '/a:/b' })).toEqual(['/a', '/b']);
  });
});
