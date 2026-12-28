/**
 * `teams_export_messages` with `attachments: true` — the inline images and
 * shared files of the messages being exported, written into the export beside
 * the conversation files.
 *
 * Each attachment goes to `attachments/<conversation short id>/<message id>-<name>`
 * (an inline image is named `image-<ref>.<ext>`), and the message's record lists
 * it with that path relative to the export root, or with `skipped: <reason>`.
 * The fetching is `teams_get_attachment`'s: an inline image through
 * `chatsvc.fetchImage` (which vets the host before the bearer goes anywhere), a
 * shared file through `sharepoint.downloadFile` capped at the same 25 MB, and a
 * shared file that cannot be fetched is explained with the same
 * {@link degradeHint}. An image SharePoint refuses is saved as the preview Teams
 * shows of it (`preview.ts`), named and listed as one, apart from the originals
 * and from what was not saved. One attachment failing never fails the export; at most
 * {@link ATTACHMENT_CONCURRENCY} downloads run at once.
 */
import { currentCallSignal, mapWithConcurrency, throwIfCancelled } from '@chrischall/mcp-utils';
import { sanitizeExportFileName, type ExportSink } from '@chrischall/mcp-utils/export';
import type { ChatServiceClient } from '../chatsvc.js';
import type { FileAttachment, ImageAttachment, NormalisedMessage } from '../model.js';
import type { SharePointClient } from '../sharepoint.js';
import { degradeHint, hostOf, imageExt, MAX_FILE_BYTES } from './attachment.js';
import { wrapApiError } from './errors.js';
import { previewFileName, previewOfRefused, previewSize } from './preview.js';

/** Downloads in flight at once. */
export const ATTACHMENT_CONCURRENCY = 4;

/** What an exported attachment adds to its listing: where it was written, or why it was not. */
export interface ExportedAttachmentFields {
  /** Relative to the export root, `/`-separated. */
  path?: string;
  bytes?: number;
  mimeType?: string;
  skipped?: string;
  /** Set when only the Teams preview of a refused image was saved: at `preview_path`, never `path`. */
  content_source?: 'preview';
  preview_path?: string;
  original_unavailable?: string;
}

export type ExportedFile = FileAttachment & ExportedAttachmentFields;
export type ExportedImage = ImageAttachment & ExportedAttachmentFields;

/** A message as an export writes it: its attachments carry their export paths (or skip reasons). */
export type ExportMessage = Omit<NormalisedMessage, 'attachments'> & {
  attachments: { files: ExportedFile[]; images: ExportedImage[] };
};

/** One attachment written into the export, for the manifest. */
export interface WrittenAttachment {
  name: string;
  bytes: number;
  conversation: string;
  message_id: string;
}

/** An attachment a message names that the export could not save. */
export interface UnsavedAttachment {
  conversation: string;
  message_id: string;
  /** What teams_get_attachment takes as `ref`: an inline image's ref, a shared file's name. */
  ref: string;
  name: string;
  reason: string;
}

/** A refused image saved as its Teams preview. */
export interface PreviewAttachment {
  conversation: string;
  message_id: string;
  /** The shared file's name, which teams_get_attachment takes as `ref`. */
  ref: string;
  /** Where the preview was written, relative to the export root. */
  name: string;
  bytes: number;
  width?: number;
  height?: number;
  /** Why the original was refused. */
  reason: string;
}

export interface AttachmentOutcome {
  messages: ExportMessage[];
  written: WrittenAttachment[];
  skipped: number;
  unsaved: UnsavedAttachment[];
  previews: PreviewAttachment[];
}

/** Why a fetch failed, in one line: the error and its hint. */
function reason(err: unknown, what: string): string {
  const e = wrapApiError(err, what);
  return e.hint !== undefined ? `${e.message} ${e.hint}` : e.message;
}

/**
 * Fetch every attachment of `messages` (one conversation's) into `sink`, and
 * return the messages with each attachment's export path or skip reason.
 * Rejects only when the call is cancelled.
 */
export async function exportAttachments(
  deps: { chatsvc: Pick<ChatServiceClient, 'fetchImage'>; sharepoint: Pick<SharePointClient, 'downloadFile'> },
  sink: Pick<ExportSink, 'addFile'>,
  convShort: string,
  conversationId: string,
  messages: readonly NormalisedMessage[],
): Promise<AttachmentOutcome> {
  const out: ExportMessage[] = messages.map((m) => ({
    ...m,
    attachments: { files: m.attachments.files.map((f) => ({ ...f })), images: m.attachments.images.map((i) => ({ ...i })) },
  }));
  const used = new Set<string>();
  /** A unique relative path for `name` under this conversation's folder. */
  const pathFor = (messageId: string, name: string): string => {
    const stem = sanitizeExportFileName(`${messageId}-${name}`);
    let candidate = stem;
    for (let n = 2; used.has(candidate); n++) {
      const dot = stem.lastIndexOf('.');
      candidate = dot > 0 ? `${stem.slice(0, dot)}-${n}${stem.slice(dot)}` : `${stem}-${n}`;
    }
    used.add(candidate);
    return `attachments/${convShort}/${candidate}`;
  };

  type Job = { message: ExportMessage } & ({ image: ExportedImage } | { file: ExportedFile });
  const jobs: Job[] = [];
  for (const message of out) {
    for (const image of message.attachments.images) jobs.push({ message, image });
    for (const file of message.attachments.files) jobs.push({ message, file });
  }

  const written: WrittenAttachment[] = [];
  const previews: PreviewAttachment[] = [];
  let skipped = 0;
  await mapWithConcurrency(jobs, ATTACHMENT_CONCURRENCY, async (job) => {
    throwIfCancelled();
    const target: ExportedAttachmentFields = 'image' in job ? job.image : job.file;
    try {
      let mimeType: string;
      let data: Uint8Array;
      let name: string;
      if ('image' in job) {
        ({ mimeType, data } = await deps.chatsvc.fetchImage(job.image.url));
        if (!mimeType.startsWith('image/')) {
          target.skipped = `Not an image (the image store returned ${mimeType}).`;
          skipped++;
          return;
        }
        name = `image-${job.image.ref}.${imageExt(mimeType)}`;
      } else {
        const url = job.file.url;
        if (url === undefined) {
          target.skipped = 'No download link in the message; open it in Teams with openUrl.';
          skipped++;
          return;
        }
        try {
          ({ mimeType, data } = await deps.sharepoint.downloadFile(url, MAX_FILE_BYTES));
        } catch (err) {
          if (currentCallSignal()?.aborted) throw err;
          const refused = degradeHint(err, hostOf(url));
          const shown = await previewOfRefused(deps.chatsvc, job.file, err, MAX_FILE_BYTES);
          if (shown === undefined || 'error' in shown) {
            target.skipped = shown === undefined ? refused : `${refused} Its Teams preview could not be saved: ${shown.error}`;
            skipped++;
            return;
          }
          const saved = await sink.addFile(
            pathFor(job.message.id, previewFileName(job.file.name, imageExt(shown.mimeType))),
            shown.data,
            shown.mimeType,
          );
          Object.assign(target, {
            content_source: 'preview',
            preview_path: saved.name,
            bytes: saved.bytes,
            mimeType: shown.mimeType,
            original_unavailable: refused,
          } satisfies ExportedAttachmentFields);
          previews.push({
            conversation: conversationId,
            message_id: job.message.id,
            ref: job.file.name,
            name: saved.name,
            bytes: saved.bytes,
            ...previewSize(shown.preview),
            reason: refused,
          });
          return;
        }
        name = job.file.name;
      }
      const rel = pathFor(job.message.id, name);
      const rec = await sink.addFile(rel, data, mimeType);
      target.path = rec.name;
      target.bytes = rec.bytes;
      target.mimeType = mimeType;
      written.push({ name: rec.name, bytes: rec.bytes, conversation: conversationId, message_id: job.message.id });
    } catch (err) {
      if (currentCallSignal()?.aborted) throw err;
      target.skipped = reason(err, 'fetch the attachment');
      skipped++;
    }
  });
  const unsaved: UnsavedAttachment[] = [];
  for (const job of jobs) {
    const reasonSkipped = ('image' in job ? job.image : job.file).skipped;
    if (reasonSkipped === undefined) continue;
    unsaved.push({
      conversation: conversationId,
      message_id: job.message.id,
      ref: 'image' in job ? job.image.ref : job.file.name,
      name: 'image' in job ? `image-${job.image.ref}` : job.file.name,
      reason: reasonSkipped,
    });
  }
  return { messages: out, written, skipped, unsaved, previews };
}
