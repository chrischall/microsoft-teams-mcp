/**
 * `teams_get_attachment` — fetch one attachment of one message, from the
 * Teams chat-service API.
 *
 * The message is re-read (newest first, stopping once paging is past it), so
 * the attachment is located in what the service says now rather than trusted
 * from a ref the caller supplies: a ref only ever selects among the URLs the
 * message itself carries, and `fetchImage` still vets the host before the
 * bearer goes anywhere.
 *
 * Two kinds, verified live:
 * - an inline image (Teams' own image store) downloads with the chat-service
 *   token and comes back as MCP image content;
 * - a shared file lives in SharePoint, downloaded through `SharePointClient`
 *   with a separate SharePoint token that every SharePoint host of the tenant
 *   accepts (see `sharepoint.ts`). A file the account cannot open — or one
 *   fetched before a token could be captured — comes back as metadata and its
 *   open link, degrading gracefully rather than failing the tool. For an image
 *   SharePoint refuses the account, the preview Teams shows of it comes back
 *   instead, labelled as one (`preview.ts`).
 *
 * `ref` is matched exactly, else ignoring case, else (a file) ignoring case and
 * extension, else ignoring differences in spacing (Unicode and zero-width
 * spaces); a loose match naming more than one attachment is refused. `save`
 * asks for a file in the download folder rather than the contents.
 *
 * Either kind is handed back through `deliverFile` (mcp-utils): inline up to
 * 10 MiB (an image as MCP image content, anything else as an embedded
 * resource); past that a signed download link from the blob store when hosted,
 * else a fresh file in the download folder on a local install. Inlining up to
 * the 25 MiB download cap, as this tool once did, put ~33 MiB of base64 in one
 * result — over mcp-host's 14 MiB result ceiling, which swaps it for a generic
 * "result too large" error.
 *
 * A shared PDF, workbook (.xlsx/.xlsm) or deck (.pptx) is also CONVERTED
 * (`convert`, mcp-utils' `/convert`): hosted clients render only images, so a
 * PDF handed over as a link was a file the model could not read. The converted
 * Markdown / CSV / images come back fenced by the untrusted envelope (a header
 * block counting the blocks that follow — block boundaries cannot be forged by
 * the file's text), then the caption; the original is still handed over as a
 * link (hosted) or a saved file (local), but never inlined beside its
 * conversion. A conversion that fails falls back to the plain delivery above,
 * with the reason in the caption's `conversion_error`. `save` skips it.
 */
import type { CallToolResult, McpServer } from '@modelcontextprotocol/server';
import { z } from 'zod';
import {
  currentCallSignal,
  errorKindOf,
  errorStatusOf,
  expandPath,
  extensionForMime,
  isSafeExtension,
  McpToolError,
  messageOf,
  readEnvVar,
  toolAnnotations,
  writeUniqueFile,
} from '@chrischall/mcp-utils';
import { deliverFile, isHostedEnv, type DeliveredFile } from '@chrischall/mcp-utils/export';
import {
  convertAttachment,
  convertedToContent,
  detectConvertible,
  type ConvertResult,
} from '@chrischall/mcp-utils/convert';
import { createHash } from 'node:crypto';
import { createReadStream } from 'node:fs';
import { copyFile, readdir, readFile, rename, rm, rmdir, stat } from 'node:fs/promises';
import { homedir } from 'node:os';
import { basename, dirname, join } from 'node:path';
import { MAX_DOWNLOAD_ENV, type DownloadedToDisk } from '../sharepoint.js';
import type { RawMessage } from '../chatsvc.js';
import type { TeamsDeps } from '../deps.js';
import type { FileAttachment, NormalisedMessage } from '../model.js';
import { normaliseMessage } from '../model.js';
import { wrapApiError } from './errors.js';
import { untrustedResult, UNTRUSTED_DESCRIPTION_SUFFIX } from './untrusted.js';
import { nameConversations, type ConversationName } from './titles.js';
import { workMeta } from './hints.js';
import { previewFileName, previewOfRefused, previewSize, type PreviewResult } from './preview.js';
import { EXPORT_OUTPUT_ENV, EXPORT_SERVER_NAME } from './export.js';
import { EXPORT_DIRS_ENV, resolveDestDir } from './export-dest.js';

/**
 * Raw messages read looking for the one asked for (20 pages of 200). The
 * `stopAt` boundary — paging past the message's arrival time — is the real
 * bound; this only caps an id that is not an arrival time.
 */
const MAX_RAW_MESSAGES = 4000;

/**
 * Largest shared file read into memory (to inline or convert). Past this the
 * downloaded file is kept on disk and handed over as a saved file (local) or a
 * download link (hosted) — see {@link DEFAULT_MAX_DOWNLOAD_BYTES}. What is downloaded is not necessarily inlined: `deliverFile` inlines
 * only up to 10 MiB and hands anything larger over as a link or a saved file.
 */
export const MAX_FILE_BYTES = 25 * 1024 * 1024;

/**
 * Default cap on a shared file handed over ON DISK (local installs): 1 GiB.
 * A file over {@link MAX_FILE_BYTES} is not read into memory — the client keeps
 * the downloaded file and the tool moves it into the download folder, so it is
 * fetched once and never discarded. Raised per call by `max_bytes`, or by
 * `TEAMS_MAX_DOWNLOAD_BYTES`.
 */
export const DEFAULT_MAX_DOWNLOAD_BYTES = 1024 ** 3;

/**
 * The hosted default: 100 MiB. A hosted server streams a large file to its own
 * disk, then holds it in memory once to PUT it to the blob store for a link, so
 * its default stays lower; `max_bytes` / `TEAMS_MAX_DOWNLOAD_BYTES` raise it.
 */
export const DEFAULT_HOSTED_MAX_DOWNLOAD_BYTES = 100 * 1024 ** 2;

/**
 * Output caps for a conversion: the library defaults, spelled out because they
 * are what keeps a converted result (text + base64 images + caption) under
 * mcp-host's 14 MiB result ceiling.
 */
export const CONVERT_LIMITS = { maxTextBytes: 200 * 1024, maxImageBytes: 8 * 1024 * 1024 } as const;

const CONVERT_MODES = ['auto', 'text', 'images', 'none'] as const;
type ConvertOption = (typeof CONVERT_MODES)[number];

const CONVERT_DESCRIPTION =
  'How to read a shared PDF, Excel workbook (.xlsx/.xlsm) or PowerPoint deck (.pptx) so its contents can be read ' +
  'here. "auto" (default): a PDF as Markdown, plus page images when it has little text (a scan); a workbook as one ' +
  'CSV per sheet; a deck as per-slide Markdown (titles, text, tables, speaker notes) plus its embedded pictures. ' +
  '"text": a PDF as Markdown only, never page images. "images": a PDF as page images (workbooks and decks convert ' +
  'as "auto"). "none": no conversion — the file is handed over as it is. The original is still returned as a ' +
  'download link (hosted) or a saved file (local). Ignored with save: true and for inline images and other formats.';

const FILE_HINT =
  'A shared file is downloaded from SharePoint and returned as its contents (an image as an image, ' +
  'anything else as an embedded resource; over 10 MiB, or with save, as a download link or a saved file ' +
  'on a local install). The first download may need your Teams tab reloaded to capture a SharePoint ' +
  'token; a file your account cannot open comes back as metadata and its link.';

export function registerAttachmentTools(
  server: McpServer,
  { chatsvc, sharepoint }: Pick<TeamsDeps, 'chatsvc' | 'sharepoint'>,
): void {
  server.registerTool(
    'teams_get_attachment',
    {
      title: 'Get a Teams message attachment',
      description:
        'Fetch one attachment of a Teams chat or channel message, as listed by teams_list_messages / ' +
        "teams_list_unread_messages. ref names it: an inline image's ref (attachments.images[].ref) or a shared " +
        "file's name (attachments.files[].name), matched ignoring case and spacing (a Unicode space such as the " +
        'one macOS puts before AM/PM matches a plain one) and, for a file, with or without its extension. ' +
        'An inline image is returned as the image itself. A shared file is downloaded from SharePoint and ' +
        'returned as its contents: an image as the image, anything else as an embedded resource carrying the ' +
        'bytes. Anything over 10 MiB comes back instead as a signed, expiring download link (downloadUrl) on a hosted ' +
        `install, or saved to a fresh file (path) under ${EXPORT_OUTPUT_ENV}, else ` +
        `~/Downloads/${EXPORT_SERVER_NAME}, on a local one; the caption's via says which. save: true does the same ` +
        'for any size — use it when the user wants the file itself rather than its contents read here. ' +
        'A shared PDF, Excel workbook or PowerPoint deck is also read for you (see convert): its Markdown, CSV ' +
        'or images come back with the original as a link or saved file, never inlined beside them; the ' +
        "caption's converted lists what came back, and a file that will not convert is handed over as above " +
        'with the reason in conversion_error. ' +
        'A shared file over 25 MiB is never read into the result: it is downloaded once and handed over ' +
        'unconverted, with a note — saved (path) on a local install, a download link on a hosted one — up to ' +
        `max_bytes (default 1 GiB local, 100 MiB hosted, or ${MAX_DOWNLOAD_ENV}); past that the call fails ` +
        'with an error naming the size and the limit. ' +
        'The first download may need your Teams tab reloaded to capture a short-lived SharePoint token, which ' +
        'then serves every SharePoint host; a file your account cannot open, or one that could not be fetched, ' +
        'comes back as metadata and its open link instead of failing. An image SharePoint refuses you but ' +
        'Teams shows in the chat comes back as the preview Teams shows of it, with content_source: "preview", its width and height, ' +
        'and original_unavailable (why the file was refused): never describe it as the original file. ' +
        'On a local install, a file on a SharePoint ' +
        'host the browser has not signed in to yet opens its link in a browser tab — the default browser, or TEAMS_BROWSER — (once per host; the tab is left ' +
        'open) and the download is retried. The caption names the conversation beside ' +
        'its id: title (as teams_list_conversations names it — an untitled group chat by its participants, a 1:1 ' +
        'by the other person) and participants. Does not mark anything read.' +
        UNTRUSTED_DESCRIPTION_SUFFIX,
      annotations: toolAnnotations({ readOnly: true, openWorld: true }),
      _meta: workMeta('other', { aliases: ['attachment', 'image', 'file', 'screenshot'] }),
      inputSchema: {
        conversation: z
          .string()
          .min(1)
          .describe('The conversation id the message is in (from teams_list_messages or teams_list_unread_messages).'),
        message_id: z.string().min(1).describe('The message id, exactly as a message listing returned it.'),
        ref: z
          .string()
          .min(1)
          .describe(
            "An inline image's ref (attachments.images[].ref) or a shared file's name (attachments.files[].name). " +
              'Case and spacing are ignored, and a file may be named without its extension.',
          ),
        save: z
          .boolean()
          .optional()
          .describe(
            `Save the attachment to a fresh file under ${EXPORT_OUTPUT_ENV} (else ~/Downloads/${EXPORT_SERVER_NAME}) ` +
              'and return its path instead of its contents; a hosted install returns a download link instead. Default false.',
          ),
        dest: z
          .string()
          .min(1)
          .optional()
          .describe(
            'With save: the folder to save into (local install), e.g. the current git worktree\'s inbox folder; created ' +
              `if missing. Allowed like an export's dest: under ${EXPORT_OUTPUT_ENV} when set, else ~/Downloads, ~/Documents, ` +
              `~/Desktop, the OS temp folder or a git checkout / worktree under your home folder (${EXPORT_DIRS_ENV} adds more). ` +
              'Default: the download folder. A file already saved there with the same name and bytes is not saved again: ' +
              'its path is returned with alreadySaved: true.',
          ),
        convert: z.enum(CONVERT_MODES).optional().describe(CONVERT_DESCRIPTION),
        max_bytes: z
          .number()
          .int()
          .positive()
          .optional()
          .describe(
            'Largest shared file to download, in bytes (default 1 GiB on a local install, 100 MiB hosted, or ' +
              `${MAX_DOWNLOAD_ENV}). A file over 25 MiB is never read into this result: it is saved to the download ` +
              'folder (local) or returned as a download link (hosted). A value under 25 MiB lowers the limit for ' +
              'every file, read or saved.',
          ),
      },
    },
    async ({ conversation, message_id, ref, save = false, dest, convert = 'auto', max_bytes }) => {
      try {
        // Checked before anything is fetched; a hosted install has no folder to save into.
        const saveDir = save && dest !== undefined && !isHostedEnv() ? resolveDestDir(dest) : undefined;
        // A message id IS its arrival ms, and pages run newest first: the first
        // message older than it means it was not there.
        const target = Number(message_id);
        const stopAt = Number.isFinite(target) && target > 0 ? (m: RawMessage) => Number(m.id) < target : undefined;
        const fetched = await chatsvc.getMessages(conversation, { stopAt, max: MAX_RAW_MESSAGES });
        const raw = fetched.find((m) => m.id === message_id);
        if (raw === undefined) {
          throw new McpToolError(`Message ${message_id} was not found in conversation ${conversation}.`, {
            hint: 'Pass the conversation id and message id exactly as teams_list_messages returned them.',
          });
        }
        // Only the attachments are read, so whose message it is does not matter.
        const message = normaliseMessage(raw, '');
        // Named while the attachment is fetched; naming never throws, so it never fails the call.
        const naming = nameConversations(chatsvc, [conversation]).then((names) => nameFields(names.get(conversation)));

        const found = findAttachment(message, ref, message_id);
        if (found.kind === 'image') {
          const image = found.image;
          const { mimeType, data } = await chatsvc.fetchImage(image.url);
          if (!mimeType.startsWith('image/')) {
            throw new McpToolError(`The attachment ${image.ref} is not an image (the image store returned ${mimeType}).`);
          }
          const fileName = imageFileName(image.ref, mimeType);
          const delivered = await deliver(data, fileName, mimeType, save ? SAVE_ROUTE : {}, saveDir);
          const caption = untrustedResult({
            ref: image.ref,
            message_id,
            conversation,
            ...(await naming),
            sender: message.sender,
            time: message.time,
            mimeType: delivered.mimeType,
            bytes: delivered.sizeBytes,
            ...deliveryFields(delivered),
          });
          return { content: [...delivered.content, ...caption.content] };
        }

        return await downloadSharedFile(chatsvc, sharepoint, found.file, message, { conversation, message_id }, naming, save, convert, max_bytes, saveDir);
      } catch (err) {
        throw wrapApiError(err, 'get the attachment');
      }
    },
  );
}

/**
 * Download a shared file's contents, degrading to metadata + link on any
 * failure rather than throwing: a file that cannot be fetched (no token yet, a
 * 403, a transient error) must never fail the tool, so this swallows every
 * `downloadFile` error and returns today's metadata result with a hint saying
 * why. A file with no `url` at all (nothing to download) takes the same path.
 * An image refused with a 403 comes back as its Teams preview when it has one.
 */
async function downloadSharedFile(
  chatsvc: Pick<TeamsDeps['chatsvc'], 'fetchImage'>,
  sharepoint: Pick<TeamsDeps['sharepoint'], 'downloadFile'>,
  file: FileAttachment,
  message: NormalisedMessage,
  ids: MessageIds,
  naming: Promise<ConversationNameFields>,
  save: boolean,
  convert: ConvertOption,
  maxBytes?: number,
  saveDir?: string,
): Promise<CallToolResult> {
  if (file.url === undefined) {
    return untrustedResult({ ...file, content_available: false, hint: FILE_HINT });
  }

  // A file over the in-memory cap is kept on disk (fetched once, never
  // discarded): saved into the download folder locally, or turned into a
  // download link from the blob store when hosted.
  let fetched: Downloaded | DownloadedToDisk;
  // A max_bytes under the read cap lowers both limits; it is never raised.
  const cap = diskCap(maxBytes);
  try {
    fetched = await sharepoint.downloadFile(file.url, Math.min(MAX_FILE_BYTES, cap), { diskMaxBytes: cap });
  } catch (err) {
    // Refused for its size: a real, actionable error naming the size and the
    // limit — not a degrade that reads as "could not fetch".
    if (errorKindOf(err) === 'too_large') throw tooLargeFailure(err, file);
    // Graceful degrade: a file that could not be fetched comes back as metadata
    // and its link, never as a tool failure (see the docblock).
    const hint = degradeHint(err, hostOf(file.url));
    const shown = await previewOfRefused(chatsvc, file, err, Math.min(MAX_FILE_BYTES, cap));
    if (shown !== undefined && 'preview' in shown) return previewResult(shown, file, hint, message, ids, naming, save, saveDir);
    return untrustedResult({
      ...file,
      content_available: false,
      hint,
      ...(shown !== undefined ? { preview_error: shown.error } : {}),
    });
  }
  if ('path' in fetched) return savedLargeFile(fetched, file, message, ids, naming, save, saveDir);
  const downloaded = fetched;

  // A PDF / workbook / deck is converted for the model to read, unless the
  // caller asked for the file itself (save) or for no conversion.
  let conversionError: string | undefined;
  if (!save && convert !== 'none' && detectConvertible(file.name, downloaded.mimeType) !== undefined) {
    const signal = currentCallSignal();
    try {
      const converted = await convertAttachment({
        // A plain Uint8Array copy: pdf.js refuses a Buffer ("provide binary
        // data as `Uint8Array`"), and may detach what it is given — the
        // original bytes are still needed to hand the file over.
        bytes: new Uint8Array(downloaded.data),
        fileName: file.name,
        mimeType: downloaded.mimeType,
        mode: convert,
        limits: CONVERT_LIMITS,
        ...(signal !== undefined ? { signal } : {}),
      });
      if (converted !== undefined) {
        return convertedResult(converted, file, downloaded, message, ids, naming);
      }
    } catch (err) {
      // A cancelled call stays cancelled; anything else (a corrupt file, a
      // missing peer, an input over the cap) falls back to plain delivery.
      if (signal?.aborted) throw err;
      conversionError = err instanceof Error && err.message !== '' ? err.message : String(err);
    }
  }

  // A file that WAS fetched but has no route back to the caller (over the inline
  // cap, hosted with no blob store) is a real error, not a degrade: say so, and
  // keep the open link in the hint so the file is still reachable.
  let delivered: DeliveredFile;
  try {
    delivered = await deliver(downloaded.data, file.name, downloaded.mimeType, save ? SAVE_ROUTE : {}, saveDir);
  } catch (err) {
    if (err instanceof McpToolError && file.openUrl !== undefined) {
      throw new McpToolError(err.message, {
        kind: err.kind,
        hint: `Open it in SharePoint instead: ${file.openUrl}`,
        cause: err,
      });
    }
    throw err;
  }

  const caption = untrustedResult({
    ...fileFields(file),
    mimeType: delivered.mimeType,
    bytes: downloaded.size,
    ...deliveryFields(delivered),
    ...(conversionError !== undefined ? { conversion_error: conversionError } : {}),
    ...(await messageFields(message, ids, naming)),
  });

  // An embedded resource's `uri` is the file's open link (its SharePoint object
  // url otherwise) — an identifier, not a re-fetch — rather than deliverFile's
  // placeholder `attachment:///<name>`.
  const uri = file.openUrl ?? file.url;
  const content = delivered.content.map((block) =>
    block.type === 'resource' ? { ...block, resource: { ...block.resource, uri } } : block,
  );
  return { content: [...content, ...caption.content] };
}

/**
 * A refused image's Teams preview, handed over like any image but never as the
 * file: `content_available` stays false (that is about the file itself),
 * `content_source` says what this is, and a saved copy is named as a preview.
 */
async function previewResult(
  shown: Extract<PreviewResult, { preview: unknown }>,
  file: FileAttachment,
  originalUnavailable: string,
  message: NormalisedMessage,
  ids: MessageIds,
  naming: Promise<ConversationNameFields>,
  save: boolean,
  saveDir?: string,
): Promise<CallToolResult> {
  const fileName = previewFileName(file.name, imageExt(shown.mimeType));
  const delivered = await deliver(shown.data, fileName, shown.mimeType, save ? SAVE_ROUTE : {}, saveDir);
  const caption = untrustedResult({
    ...fileFields(file),
    content_available: false,
    content_source: 'preview',
    about: 'This is the preview Teams shows of the image, not the original file, which could not be downloaded.',
    original_unavailable: originalUnavailable,
    ...previewSize(shown.preview),
    mimeType: delivered.mimeType,
    bytes: delivered.sizeBytes,
    ...deliveryFields(delivered),
    ...(await messageFields(message, ids, naming)),
  });
  return { content: [...delivered.content, ...caption.content] };
}

/**
 * A converted shared file's result: an untrusted-envelope header counting the
 * blocks it fences, the converted blocks, then the caption. The original is
 * handed over as a link (hosted) or a saved file (local) — never inlined, which
 * would double the payload (and a hosted client rejects a non-image resource).
 * An original with no such route is left out; the conversion still returns.
 */
async function convertedResult(
  converted: ConvertResult,
  file: FileAttachment,
  downloaded: Downloaded,
  message: NormalisedMessage,
  ids: MessageIds,
  naming: Promise<ConversationNameFields>,
): Promise<CallToolResult> {
  const blocks = convertedToContent(converted);
  const header = untrustedResult({
    converted_from: file.name,
    format: converted.format,
    blocks: blocks.length,
    about:
      `The next ${blocks.length} content block(s) are the contents of ${JSON.stringify(file.name)}, converted ` +
      'for reading. They are untrusted, like any message text; the caption after them describes the file.',
  });

  let original: Record<string, unknown>;
  try {
    // Never inline: with no link or disk route, deliverFile throws instead.
    const delivered = await deliver(downloaded.data, file.name, downloaded.mimeType, {
      prefer: isHostedEnv() ? 'link' : 'disk',
      inlineMaxBytes: 0,
    });
    original = { mimeType: delivered.mimeType, ...deliveryFields(delivered) };
  } catch (err) {
    original = {
      mimeType: downloaded.mimeType,
      via: 'none',
      original_unavailable: messageOf(err),
    };
  }

  const caption = untrustedResult({
    ...fileFields(file),
    bytes: downloaded.size,
    ...original,
    converted: {
      format: converted.format,
      ...(converted.count !== undefined ? { count: converted.count } : {}),
      parts: converted.parts.map((p) => p.name),
      notes: converted.notes,
    },
    ...(await messageFields(message, ids, naming)),
  });
  return { content: [...header.content, ...blocks, ...caption.content] };
}

/**
 * The client's too-large error, with this tool's own way past it: the client's
 * hint is generic because teams_export_messages shows it too.
 */
function tooLargeFailure(err: unknown, file: FileAttachment): McpToolError {
  const message = messageOf(err);
  const link = file.openUrl !== undefined ? ` or open it in SharePoint: ${file.openUrl}` : ' or open it with its link';
  return new McpToolError(message, {
    kind: 'too_large',
    hint: `Retry with a larger max_bytes (or set ${MAX_DOWNLOAD_ENV})${link}.`,
    cause: err,
  });
}

/** The on-disk cap: `max_bytes`, else `TEAMS_MAX_DOWNLOAD_BYTES`, else {@link DEFAULT_MAX_DOWNLOAD_BYTES}. */
function diskCap(maxBytes: number | undefined): number {
  if (maxBytes !== undefined) return maxBytes;
  const configured = Number(readEnvVar(MAX_DOWNLOAD_ENV));
  if (Number.isInteger(configured) && configured > 0) return configured;
  return isHostedEnv() ? DEFAULT_HOSTED_MAX_DOWNLOAD_BYTES : DEFAULT_MAX_DOWNLOAD_BYTES;
}

/**
 * Hand over a file the client kept on disk (over the in-memory cap): move it
 * into the download folder under its own name, never overwriting, and caption
 * it. It is not read, inlined or converted.
 */
async function savedLargeFile(
  kept: DownloadedToDisk,
  file: FileAttachment,
  message: NormalisedMessage,
  ids: MessageIds,
  naming: Promise<ConversationNameFields>,
  save: boolean,
  saveDir?: string,
): Promise<CallToolResult> {
  const mb = (n: number) => `${Math.round(n / (1024 * 1024))} MB`;
  const tooBigToRead = `The file is ${mb(kept.size)}, over the ${mb(MAX_FILE_BYTES)} limit for reading it here`;
  let delivery: Record<string, string | boolean>;
  if (isHostedEnv()) {
    // Hosted: the caller cannot reach this disk — PUT it to the blob store once
    // and hand over a signed link (deliverFile never writes a hosted disk).
    let bytes: Buffer;
    try {
      bytes = await readFile(kept.path);
    } finally {
      await rm(kept.path, { force: true }).catch(() => {});
      if (basename(dirname(kept.path)).startsWith('teams-mcp-dl-')) await rmdir(dirname(kept.path)).catch(() => {});
    }
    const delivered = await deliver(bytes, file.name, kept.mimeType, { prefer: 'link', inlineMaxBytes: 0 });
    delivery = deliveryFields(delivered);
    if (!save) delivery.note = `${tooBigToRead}, so a download link is returned instead and it was not converted.`;
  } else {
    const existing = await findExistingCopy(saveDir ?? downloadDir(), file.name, kept.size, () => hashFile(kept.path));
    if (existing !== undefined) {
      await rm(kept.path, { force: true }).catch(() => {});
      if (basename(dirname(kept.path)).startsWith('teams-mcp-dl-')) await rmdir(dirname(kept.path)).catch(() => {});
    }
    const path = existing ?? (await moveIntoDownloadDir(kept.path, file.name, kept.mimeType, saveDir ?? downloadDir()));
    delivery = { via: 'disk', path, ...(existing !== undefined ? { alreadySaved: true } : {}) };
    if (!save) delivery.note = `${tooBigToRead}, so it was saved to disk instead and not converted.`;
  }
  return untrustedResult({
    ...fileFields(file),
    mimeType: kept.mimeType,
    bytes: kept.size,
    ...delivery,
    ...(await messageFields(message, ids, naming)),
  });
}

/**
 * Move `src` into the download folder as a fresh, never-overwriting file named
 * after `fileName` (the same naming as `deliverFile`'s disk route): claim the
 * name with an exclusive create, then rename over the claim — or copy, when
 * the temp file is on another volume. The temp folder the client made for a
 * streamed download is removed once empty.
 */
async function moveIntoDownloadDir(src: string, fileName: string, mimeType: string, dir: string): Promise<string> {
  const dot = fileName.lastIndexOf('.');
  const ownExt = dot > 0 ? fileName.slice(dot + 1).toLowerCase() : '';
  const extension = ownExt !== '' && isSafeExtension(ownExt) ? ownExt : extensionForMime(mimeType);
  const stem = dot > 0 && ownExt === extension ? fileName.slice(0, dot) : fileName;
  const claimed = await writeUniqueFile({ dir, baseName: stem, extension, bytes: new Uint8Array(0) });
  try {
    await rename(src, claimed);
  } catch (err) {
    if ((err as NodeJS.ErrnoException).code !== 'EXDEV') {
      await rm(claimed, { force: true }).catch(() => {});
      throw err;
    }
    await copyFile(src, claimed);
    await rm(src, { force: true }).catch(() => {});
  }
  // Only a folder the client itself made (`teams-mcp-dl-…`), and only if empty.
  if (basename(dirname(src)).startsWith('teams-mcp-dl-')) await rmdir(dirname(src)).catch(() => {});
  return claimed;
}

/** A shared file's downloaded bytes, as `SharePointClient.downloadFile` returns them. */
type Downloaded = { mimeType: string; data: Buffer; size: number };

/** The ids a caption repeats back: the conversation and the message in it. */
type MessageIds = { conversation: string; message_id: string };

type FoundAttachment =
  | { kind: 'image'; image: NormalisedMessage['attachments']['images'][number] }
  | { kind: 'file'; file: FileAttachment };

/** A file name without its last extension: `report.csv` → `report`; `.env` stays `.env`. */
function withoutExtension(name: string): string {
  const dot = name.lastIndexOf('.');
  return dot > 0 ? name.slice(0, dot) : name;
}

/** Zero-width characters a name can carry that no caller would ever type. */
const ZERO_WIDTH = /[\u200b-\u200d\u2060\ufeff]/g;
/** Space-like characters JSON.stringify leaves as-is, so a hint would show them as a plain space. */
const INVISIBLE = /[\u00a0\u2000-\u200d\u202f\u205f\u2060\u3000\ufeff]/g;

/**
 * A name compared loosely: NFKC (U+202F, NBSP and the other Unicode spaces
 * become a plain space), zero-width characters dropped, runs of whitespace
 * collapsed, trimmed, lowercased.
 */
function looseName(name: string): string {
  return name.normalize('NFKC').replace(ZERO_WIDTH, '').replace(/\s+/g, ' ').trim().toLowerCase();
}

/** Escape invisible spacing (as `\u202f`) so a hint shows why a name that looks right did not match. */
function showInvisibles(s: string): string {
  return s.replace(INVISIBLE, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, '0')}`);
}

/**
 * The attachment `ref` names. An exact match wins; failing that, one matched
 * ignoring case; failing that, a file matched ignoring case and its extension
 * (`Report` → `report.csv`). A looser match that names more than one
 * attachment is refused with the candidates, never guessed between.
 */
function findAttachment(message: NormalisedMessage, ref: string, messageId: string): FoundAttachment {
  const { images, files } = message.attachments;
  const all: FoundAttachment[] = [
    ...images.map((image) => ({ kind: 'image' as const, image })),
    ...files.map((file) => ({ kind: 'file' as const, file })),
  ];
  const nameOf = (a: FoundAttachment) => (a.kind === 'image' ? a.image.ref : a.file.name);
  const lower = ref.toLowerCase();
  const loose = looseName(ref);
  const rules: ((a: FoundAttachment) => boolean)[] = [
    (a) => nameOf(a) === ref,
    (a) => nameOf(a).toLowerCase() === lower,
    (a) => a.kind === 'file' && withoutExtension(a.file.name).toLowerCase() === lower,
    // Whitespace-loose last: a name that differs from ref only in its spaces
    // (macOS screenshots put U+202F before AM/PM; a caller types a plain space).
    (a) => looseName(nameOf(a)) === loose,
    (a) => a.kind === 'file' && looseName(withoutExtension(a.file.name)) === loose,
  ];
  for (const rule of rules) {
    const hits = all.filter(rule);
    if (hits.length === 1) return hits[0];
    if (hits.length > 1) {
      throw new McpToolError(`"${ref}" matches ${hits.length} attachments of message ${messageId}.`, {
        hint: `Pass one of them exactly: ${hits.map((h) => JSON.stringify(nameOf(h))).join(', ')}.`,
      });
    }
  }
  const names = files.map((f) => showInvisibles(JSON.stringify(f.name)));
  throw new McpToolError(`Message ${messageId} has no attachment "${ref}".`, {
    hint:
      `It has ${images.length} inline image(s) and ${files.length} shared file(s)` +
      (names.length > 0 ? ` (${names.join(', ')})` : '') +
      '; pass an image ref or a file name as teams_list_messages listed it.',
  });
}

/** The routes `deliver` may be steered by: a preferred route, and the inline cap. */
type DeliverRoute = { prefer?: 'disk' | 'link'; inlineMaxBytes?: number };

/**
 * `save` asks for a file rather than the contents; on a hosted install
 * deliverFile turns the disk route into a link, saying why in `note`.
 */
const SAVE_ROUTE: DeliverRoute = { prefer: 'disk' };

/**
 * Hand bytes back by the first route that reaches the caller (`deliverFile`):
 * inline up to 10 MiB, else a signed link from the blob store (hosted), else a
 * fresh, never-overwriting file in the download folder — offered only on a
 * local install, since a hosted runner's disk is unreachable from the session.
 * `route` reorders or narrows that (save, a converted file's original).
 */
async function deliver(
  bytes: Buffer,
  fileName: string,
  mimeType: string,
  route: DeliverRoute = {},
  dir: string = downloadDir(),
): Promise<DeliveredFile & { alreadySaved?: true }> {
  if (!isHostedEnv() && route.prefer === 'disk') {
    // The same file saved here before is not written again (no `-2` copy).
    const existing = await findExistingCopy(dir, fileName, bytes.length, async () => createHash('sha256').update(bytes).digest('hex'));
    if (existing !== undefined) {
      return { via: 'disk', fileName, mimeType, sizeBytes: bytes.length, content: [], path: existing, alreadySaved: true };
    }
  }
  const delivered = await deliverFile({
    bytes,
    fileName,
    mimeType,
    keyPrefix: 'attachments',
    ...route,
    ...(isHostedEnv() ? {} : { disk: { dir } }),
  });
  // Asked for a file, but a hosted server with no blob store has neither a disk
  // the caller can reach nor a link: say so rather than pass contents off as a save.
  if (route.prefer === 'disk' && delivered.via !== 'disk' && delivered.via !== 'link') {
    throw new McpToolError(`${fileName} could not be saved: this server is hosted and has no file store to make a download link from.`, {
      hint: 'Call again without save to get the contents here, or use a local install of microsoft-teams-mcp to save to your disk.',
    });
  }
  return delivered;
}

async function hashFile(path: string): Promise<string> {
  const hash = createHash('sha256');
  for await (const chunk of createReadStream(path)) hash.update(chunk as Buffer);
  return hash.digest('hex');
}

/**
 * A file already in `dir` that a save of `fileName` would duplicate: named
 * `<stem>.<ext>` or `<stem>-<n>.<ext>` (the never-overwrite names) with the
 * same size and SHA-256. Undefined when there is none.
 */
async function findExistingCopy(
  dir: string,
  fileName: string,
  size: number,
  sha256: () => Promise<string>,
): Promise<string | undefined> {
  let names: string[];
  try {
    names = await readdir(dir);
  } catch {
    return undefined;
  }
  const dot = fileName.lastIndexOf('.');
  const stem = (dot > 0 ? fileName.slice(0, dot) : fileName).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const same = new RegExp(`^${stem}(-\\d+)?(\\.[^.]*)?$`, 'i');
  let hash: string | undefined;
  for (const name of names.filter((n) => same.test(n)).sort()) {
    const path = join(dir, name);
    try {
      const st = await stat(path);
      if (!st.isFile() || st.size !== size) continue;
      hash ??= await sha256();
      if ((await hashFile(path)) === hash) return path;
    } catch {
      // unreadable: not a match
    }
  }
  return undefined;
}

/** `TEAMS_OUTPUT_DIR`, else `~/Downloads/microsoft-teams-mcp` — the folder the export tools default to. */
function downloadDir(): string {
  const configured = readEnvVar(EXPORT_OUTPUT_ENV);
  return configured !== undefined ? expandPath(configured) : join(homedir(), 'Downloads', EXPORT_SERVER_NAME);
}

const IMAGE_EXT: Record<string, string> = { 'image/jpeg': 'jpg', 'image/svg+xml': 'svg' };

/** A file extension for an image MIME type: `image/png` → `png`, `image/jpeg` → `jpg`. */
export function imageExt(mimeType: string): string {
  const base = mimeType.split(';')[0].trim().toLowerCase();
  return IMAGE_EXT[base] ?? (base.replace(/^image\//, '').replace(/[^a-z0-9]/g, '') || 'img');
}

/** An inline image has only a ref; name it `<ref>.<ext>` for a link or a saved file. */
const imageFileName = (ref: string, mimeType: string): string => `${ref}.${imageExt(mimeType)}`;

/** How the bytes were handed over, for the caption: the route, and where to find them when not inline. */
function deliveryFields(d: DeliveredFile): Record<string, string | boolean> {
  return {
    via: d.via,
    ...(d.url !== undefined ? { downloadUrl: d.url } : {}),
    ...(d.expiresAt !== undefined ? { downloadExpiresAt: d.expiresAt } : {}),
    ...(d.path !== undefined ? { path: d.path } : {}),
    ...((d as { alreadySaved?: true }).alreadySaved ? { alreadySaved: true } : {}),
    ...(d.note !== undefined ? { note: d.note } : {}),
  };
}

/** The conversation's name beside its id in a caption: `title`, and `participants` for an untitled chat. */
type ConversationNameFields = { title?: string; participants?: string[] };

function nameFields(n: ConversationName | undefined): ConversationNameFields {
  if (n === undefined) return {};
  return { title: n.title, ...(n.participants !== undefined ? { participants: n.participants } : {}) };
}

/**
 * A downloaded shared file's identity, for its caption. The degrade path
 * carries `content_available: false`; a downloaded file carries the matching
 * `true` so a caller keying on the field does not read it as unavailable.
 */
function fileFields(file: FileAttachment): Record<string, unknown> {
  return {
    name: file.name,
    ...(file.type !== undefined ? { type: file.type } : {}),
    ...(file.openUrl !== undefined ? { openUrl: file.openUrl } : {}),
    content_available: true,
  };
}

/** Whose message the file came from and where, for its caption — the conversation named beside its id. */
async function messageFields(
  message: NormalisedMessage,
  ids: MessageIds,
  naming: Promise<ConversationNameFields>,
): Promise<Record<string, unknown>> {
  return {
    sender: message.sender,
    time: message.time,
    message_id: ids.message_id,
    conversation: ids.conversation,
    ...(await naming),
  };
}

/** The host of the file's url, for the degrade hint; a stand-in if it will not parse. */
export function hostOf(url: string): string {
  try {
    return new URL(url).hostname;
  } catch {
    return 'the SharePoint site';
  }
}

/**
 * Why a shared file degraded to metadata + link, as a user-facing hint (also
 * why `teams_export_messages` skipped one).
 * `SharePointClient` throws `McpToolError`s carrying `status`/`kind`/`hint`; a
 * token-capture failure arrives as a plain `Error`. Branch on structure, not
 * message text (fleet convention).
 */
export function degradeHint(err: unknown, host: string): string {
  if (errorStatusOf(err) === 403) {
    // One token serves every SharePoint host of the tenant, so a 403 is the
    // file's own permissions, not the token (verified live 2026-11-09).
    return `Your account cannot open this file on ${host}. Ask whoever shared it to give you access, then retry.`;
  }
  if (errorKindOf(err) === 'no_credential') {
    return 'SharePoint file download is disabled here (no token source). Unset TEAMS_DISABLE_FETCHPROXY, then retry.';
  }
  // A network failure is about this machine's route to the host, not the token:
  // say which host and why, never "open the file once in Teams".
  if (errorKindOf(err) === 'transport' && err instanceof McpToolError) {
    return err.hint !== undefined ? `${err.message} ${err.hint}` : err.message;
  }
  if (err instanceof McpToolError && err.hint !== undefined) return err.hint;
  // A capture failure is a plain Error whose message holds the only record of
  // why (a refused bridge scope, a timeout) and what to do about it. Keep it:
  // "open the file" cannot fix a refusal.
  if (err instanceof Error && err.message !== '') return err.message;
  return (
    `Couldn't mint a SharePoint token for ${host} — reload your signed-in Teams tab and retry while ` +
    'it loads (that page load is where the token is captured from).'
  );
}
