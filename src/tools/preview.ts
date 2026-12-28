/**
 * The stand-in for a shared image SharePoint refuses to hand over: the preview
 * Teams itself shows of it in the chat (`FileAttachment.preview`).
 *
 * A file shared in a chat may not be shared with everyone in it: SharePoint then
 * refuses them the file (live, 2026-12-28: "You need access"), while Teams still
 * shows them its picture. The preview is what they already see in Teams, read
 * with the chat-service token from Teams' own image store; nothing is asked of SharePoint again. It is used only after a
 * 403, only for an image, and everything it is returned or saved as says that
 * it is a preview and not the file.
 */
import { currentCallSignal, errorStatusOf } from '@chrischall/mcp-utils';
import type { ChatServiceClient } from '../chatsvc.js';
import type { FileAttachment, FilePreview } from '../model.js';
import { wrapApiError } from './errors.js';

export type PreviewResult =
  | { preview: FilePreview; mimeType: string; data: Buffer }
  /** There is a preview, but it could not be read. */
  | { error: string };

/** The preview of `file` when `refusal` is SharePoint denying access to it; undefined when there is none to use. */
export async function previewOfRefused(
  chatsvc: Pick<ChatServiceClient, 'fetchImage'>,
  file: FileAttachment,
  refusal: unknown,
  maxBytes: number,
): Promise<PreviewResult | undefined> {
  const { preview } = file;
  if (preview === undefined || errorStatusOf(refusal) !== 403) return undefined;
  try {
    const { mimeType, data } = await chatsvc.fetchImage(preview.url, maxBytes);
    if (!mimeType.startsWith('image/')) return { error: `Teams returned ${mimeType} instead of the preview image.` };
    return { preview, mimeType, data };
  } catch (err) {
    if (currentCallSignal()?.aborted) throw err;
    return { error: wrapApiError(err, 'read the preview').message };
  }
}

/** `Shot.png` → `Shot (Teams preview).<ext>`: `ext` is the preview's own type, which may not be the file's. */
export function previewFileName(name: string, ext: string): string {
  const dot = name.lastIndexOf('.');
  return `${dot > 0 ? name.slice(0, dot) : name} (Teams preview).${ext}`;
}

/** The preview's size in pixels, where Teams says. */
export function previewSize({ width, height }: FilePreview): { width?: number; height?: number } {
  return { ...(width !== undefined ? { width } : {}), ...(height !== undefined ? { height } : {}) };
}
