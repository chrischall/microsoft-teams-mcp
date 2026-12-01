/**
 * Attachments for `teams_send_message` and `teams_edit_message`: plan them
 * (resolve and vet every file, pick where they go and who gets access) on
 * every call — the preview binds each file's SHA-256, so a file that changed
 * between preview and confirm is refused by the gate — then, only on the
 * confirmed call, upload and share them and hand back the file cards.
 *
 * Never sends without a file: an upload or share failure throws before the
 * message is posted, naming any file already uploaded.
 */
import { McpToolError } from '@chrischall/mcp-utils';
import { blobStoreFromEnv, isHostedEnv } from '@chrischall/mcp-utils/export';
import { resolveAttachments, MAX_ATTACHMENT_BYTES, type AttachmentInput, type ResolvedAttachment } from '../attachments.js';
import { knownSharePointHosts } from '../bridge-scope.js';
import type { ChatServiceClient } from '../chatsvc.js';
import {
  channelDestination,
  filesProperty,
  oneDriveDestination,
  type AttachmentUploader,
  type Destination,
  type UploadedFile,
} from '../file-upload.js';
import { oneOnOnePeerMri } from '../model.js';
import type { Target } from './send.js';

/** What the tools take besides the chat service. */
export interface AttachOptions {
  /** The uploader. Without one, attachments are refused. */
  files?: AttachmentUploader;
  /** Environment (TEAMS_UPLOAD_DIRS, TEAMS_ONEDRIVE_HOST, hosted detection). Default `process.env`. */
  env?: NodeJS.ProcessEnv;
  /** Per-file cap. Default {@link MAX_ATTACHMENT_BYTES}. */
  maxAttachmentBytes?: number;
}

export interface AttachmentPlan {
  files: ResolvedAttachment[];
  destination: Destination;
  /** Entra object ids of the chat members to grant view access. */
  shareWith: string[];
  /** Members who cannot be granted access by object id (bots, guests from outside the directory). */
  notSharedWith: string[];
  /** The preview's (bound) view of the plan. */
  preview: Record<string, unknown>;
}

const ORGID = /^8:orgid:([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})$/i;

function humanSize(n: number): string {
  if (n < 1024) return `${n} B`;
  if (n < 1024 * 1024) return `${(n / 1024).toFixed(1)} KiB`;
  return `${(n / (1024 * 1024)).toFixed(1)} MiB`;
}

function destinationLabel(d: Destination, name: string): string {
  return d.kind === 'onedrive' ? `OneDrive (${d.host}) › ${d.folder}/${name}` : `${d.siteUrl} › Shared Documents/${d.folder}/${name}`;
}

/** The chat's members other than the user, split into grantable object ids and the rest. */
async function members(chatsvc: ChatServiceClient, target: Target, me: string): Promise<{ ids: string[]; others: string[] }> {
  if (target.kind === 'self' || target.kind === 'channel') return { ids: [], others: [] };
  let mris: string[];
  const peer = target.kind === 'oneOnOne' ? oneOnOnePeerMri(target.id, me) : undefined;
  if (peer !== undefined) {
    mris = [peer];
  } else {
    const thread = await chatsvc.getThread(target.id);
    mris = (thread.members ?? []).map((m) => m.id);
  }
  const ids: string[] = [];
  const others: string[] = [];
  for (const mri of mris) {
    if (mri.toLowerCase() === me.toLowerCase()) continue;
    const m = ORGID.exec(mri);
    if (m) ids.push(m[1].toLowerCase());
    else others.push(mri);
  }
  return { ids: [...new Set(ids)], others };
}

/**
 * Resolve and vet the files and decide where they go. Runs on the preview
 * call and again on the confirmed one; uploads nothing.
 */
export async function planAttachments(
  chatsvc: ChatServiceClient,
  opts: AttachOptions,
  target: Target,
  items: readonly AttachmentInput[],
  me: string,
): Promise<AttachmentPlan> {
  if (opts.files === undefined) {
    throw new McpToolError('This server cannot attach files (no uploader is configured).', { kind: 'unknown' });
  }
  const env = opts.env ?? process.env;
  const files = await resolveAttachments(items, {
    env,
    maxBytes: opts.maxAttachmentBytes ?? MAX_ATTACHMENT_BYTES,
    hosted: isHostedEnv(env),
    store: blobStoreFromEnv(env) ?? null,
  });

  let destination: Destination;
  if (target.kind === 'channel') {
    const all = await chatsvc.listConversations();
    const raw = all.find((c) => c.id === target.id) ?? { id: target.id };
    destination = channelDestination(raw, all, target.title);
  } else {
    destination = oneDriveDestination(env, knownSharePointHosts(env));
  }
  const { ids, others } = await members(chatsvc, target, me);

  const sharing =
    target.kind === 'channel'
      ? "the team's members (the channel's files folder)"
      : target.kind === 'self'
        ? 'no one (your own notes chat)'
        : `${ids.length} chat member${ids.length === 1 ? '' : 's'} (view access, no email)`;
  return {
    files,
    destination,
    shareWith: ids,
    notSharedWith: others,
    preview: {
      attachments: files.map((f) => ({
        name: f.fileName,
        size_bytes: f.sizeBytes,
        size: humanSize(f.sizeBytes),
        type: f.mimeType,
        sha256: f.sha256,
        source: f.source,
        destination: destinationLabel(destination, f.fileName),
      })),
      shared_with: sharing,
      ...(others.length > 0
        ? { not_shared_with: `${others.join(', ')} — not granted access to the files (not a directory account).` }
        : {}),
    },
  };
}

/**
 * Upload every file and share it — the confirmed call only. Throws (with the
 * files already uploaded named) on the first failure, so the caller never
 * posts a message without its files.
 */
export async function deliverAttachments(opts: AttachOptions, plan: AttachmentPlan): Promise<UploadedFile[]> {
  const uploader = opts.files!;
  const done: UploadedFile[] = [];
  try {
    for (const f of plan.files) {
      const up = await uploader.upload(plan.destination, { fileName: f.fileName, mimeType: f.mimeType, bytes: f.bytes });
      done.push(up);
      await uploader.share(up, plan.shareWith);
    }
  } catch (err) {
    const left =
      done.length > 0
        ? ` Already uploaded (not sent, still in ${plan.destination.kind === 'onedrive' ? 'your OneDrive' : 'the channel folder'}): ${done
            .map((u) => `"${u.name}"`)
            .join(', ')}.`
        : '';
    const e = err instanceof McpToolError ? err : new McpToolError((err as Error).message ?? String(err), { kind: 'unknown' });
    throw new McpToolError(`${e.message} The message was NOT sent.${left}`, {
      ...(e.kind !== undefined ? { kind: e.kind } : {}),
      ...(e.status !== undefined ? { status: e.status } : {}),
      ...(e.hint !== undefined ? { hint: e.hint } : {}),
      cause: err,
    });
  }
  return done;
}

/** The file cards for a message (merged after any it already had). */
export function mergedFilesProperty(existing: unknown, uploaded: readonly UploadedFile[]): string {
  let before: unknown[] = [];
  if (typeof existing === 'string') {
    try {
      const p = JSON.parse(existing) as unknown;
      if (Array.isArray(p)) before = p;
    } catch {
      before = [];
    }
  } else if (Array.isArray(existing)) {
    before = existing;
  }
  return JSON.stringify([...before, ...(JSON.parse(filesProperty(uploaded)) as unknown[])]);
}

/**
 * After the message is posted: delete blob-store uploads (only when the write
 * is known to have landed — `release`), and say per file what was attached
 * (name, size, link).
 */
export async function attachmentResult(
  plan: AttachmentPlan,
  uploaded: readonly UploadedFile[],
  release = true,
): Promise<Record<string, unknown>> {
  const releases = await Promise.all(plan.files.map((f) => (release && f.origin === 'blob' ? f.release().then((r) => ({ key: f.source, ...r })) : undefined)));
  const blob = releases.filter((r) => r !== undefined);
  return {
    attachments: uploaded.map((u) => ({ name: u.name, size_bytes: u.size, ...(u.webUrl ? { url: u.webUrl } : {}) })),
    ...(blob.length > 0 ? { blob_uploads: blob } : {}),
  };
}
