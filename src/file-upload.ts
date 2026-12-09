/**
 * Uploading an attached file where Teams keeps it, sharing it with the chat,
 * and the `properties.files` file cards that make it show in the message.
 *
 * Where Teams puts a file (the owner's spec, mirroring the Teams client):
 *  - a chat (1:1, group, meeting, the self-chat): the sender's OneDrive, in
 *    the "Microsoft Teams Chat Files" folder, then shared with the chat's
 *    members;
 *  - a channel: the team's SharePoint site, default library ("Shared
 *    Documents"), in the channel's folder; team members already have access.
 *
 * Wire design — the SharePoint "vroom" v2.0 API with the SharePoint token this
 * server already captures for downloads (`sharepoint.ts`; `aud` = SharePoint,
 * one token serves every host of the tenant — verified live 2026-11-09 for
 * reads). Executed live 2026-12-01 (`scripts/manual-send-attachment.mjs`):
 * `me/drive`, the small PUT (69 B), the upload session (4.5 MiB) and the
 * file cards, in the self-chat; and `invite` to the one other member of a 1:1
 * chat, which returned success. Not yet run live: the channel rows (the team
 * site url key below is still unverified), and a group chat's invite.
 *
 *   GET  https://{tenant}-my.sharepoint.com/_api/v2.0/me/drive          → {id, webUrl}   (OneDrive)
 *   GET  {teamSiteUrl}/_api/v2.0/drive                                   → {id, webUrl}   (channel)
 *   PUT  {siteUrl}/_api/v2.0/drives/{id}/root:/{folder}/{name}:/content?@microsoft.graph.conflictBehavior=rename
 *        (files up to {@link SIMPLE_UPLOAD_MAX})                         → driveItem
 *   POST {siteUrl}/_api/v2.0/drives/{id}/root:/{folder}/{name}:/createUploadSession → {uploadUrl}
 *   PUT  {uploadUrl} in {@link CHUNK_BYTES} chunks, Content-Range, NO bearer (pre-authenticated)
 *   POST {siteUrl}/_api/v2.0/drives/{id}/items/{itemId}/invite  {recipients:[{objectId}], roles:["read"], …}
 *
 * The file card shape mirrors what received messages carry in
 * `properties.files` (keys recorded live in docs/plans/2026-10-10-chatsvc-api.md:
 * fileName, fileType, title, objectUrl, baseUrl, id, itemid, type, state,
 * fileInfo{fileUrl,itemId,serverRelativeUrl,shareId,shareUrl,siteUrl}) — the
 * values this writes for them were inferred, and Teams stored them unchanged
 * and rendered them as file cards on 2026-12-01.
 */
import { fetchBounded, McpToolError, readEnvVar } from '@chrischall/mcp-utils';
import type { RawConversation } from './chatsvc.js';
import { isSharePointHost } from './bridge-scope.js';

/** The OneDrive folder Teams keeps chat files in. */
export const CHAT_FILES_FOLDER = 'Microsoft Teams Chat Files';

/** Largest file sent in one PUT; bigger ones go through an upload session. */
export const SIMPLE_UPLOAD_MAX = 4 * 1024 * 1024;

/** Upload-session chunk: a multiple of 320 KiB, as the API requires. */
export const CHUNK_BYTES = 10 * 320 * 1024;

/** Per-chunk deadline. */
const CHUNK_TIMEOUT_MS = 120_000;

/** Where a message's files go. */
export type Destination =
  | { kind: 'onedrive'; host: string; folder: string }
  | { kind: 'channel'; siteUrl: string; folder: string };

/** A file once it is in SharePoint. */
export interface UploadedFile {
  /** The name SharePoint stored it under (a conflict renames it). */
  name: string;
  size: number;
  /** The extension, lower case, no dot (`''` for none). */
  fileType: string;
  driveId: string;
  itemId: string;
  /** The list item's UniqueId (a GUID): the `id`/`itemid` of the file card. */
  uniqueId: string;
  /** The site the file's library belongs to, no trailing slash. */
  siteUrl: string;
  /** The file's absolute address (library url + folder + name). */
  objectUrl: string;
  /** SharePoint's web link to the file. */
  webUrl: string;
}

/** The two SharePointClient calls the uploader needs (injected in tests). */
export interface SharePointRequester {
  spRequest(
    url: string,
    init: { method: string; headers?: Record<string, string>; body?: Uint8Array | string },
  ): Promise<{ status: number; body: string }>;
  grantedScopes(): Promise<string | undefined>;
}

/** What send and edit upload through (injected in tests). */
export interface AttachmentUploader {
  upload(dest: Destination, file: { fileName: string; mimeType: string; bytes: Uint8Array }): Promise<UploadedFile>;
  /** Grant view access to these Entra object ids. A no-op for none. */
  share(file: UploadedFile, objectIds: readonly string[]): Promise<void>;
}

/** `contoso.sharepoint.com` / `contoso-my.sharepoint.com` → `contoso-my.sharepoint.com`. */
function myHostOf(host: string): string {
  const h = host.toLowerCase();
  if (/-my\.sharepoint\.com$/.test(h)) return h;
  const m = /^([a-z0-9][a-z0-9-]*)\.sharepoint\.com$/.exec(h);
  return m ? `${m[1]}-my.sharepoint.com` : h;
}

/**
 * The OneDrive a chat's files go to: `TEAMS_ONEDRIVE_HOST`, else the OneDrive
 * host of a SharePoint host the bridge has already granted (a `-my` one
 * first). Network-free, so a preview can refuse before anything is uploaded.
 */
export function oneDriveDestination(
  env: NodeJS.ProcessEnv,
  knownHosts: readonly string[],
): Extract<Destination, { kind: 'onedrive' }> {
  const set = readEnvVar('TEAMS_ONEDRIVE_HOST', { env });
  if (set !== undefined) {
    const h = set.trim().toLowerCase().replace(/^https:\/\//, '').replace(/\/.*$/, '');
    if (!isSharePointHost(h)) {
      throw new McpToolError(`TEAMS_ONEDRIVE_HOST "${set}" is not a *.sharepoint.com host.`, {
        kind: 'unknown',
        hint: 'Set it to your OneDrive host, e.g. contoso-my.sharepoint.com.',
      });
    }
    return { kind: 'onedrive', host: h, folder: CHAT_FILES_FOLDER };
  }
  const hosts = knownHosts.map((h) => h.toLowerCase()).filter(isSharePointHost);
  const host = hosts.find((h) => h.endsWith('-my.sharepoint.com')) ?? hosts[0];
  if (host === undefined) {
    throw new McpToolError('Cannot tell which OneDrive to upload the file to: no SharePoint host is known yet and TEAMS_ONEDRIVE_HOST is not set.', {
      kind: 'no_credential',
      hint:
        'Set TEAMS_ONEDRIVE_HOST to your OneDrive host (contoso-my.sharepoint.com — open OneDrive in the browser to see it), ' +
        'or fetch any shared file once with teams_get_attachment so the server learns it. Nothing was uploaded or sent.',
    });
  }
  return { kind: 'onedrive', host: myHostOf(host), folder: CHAT_FILES_FOLDER };
}

/** A thread property that should hold the team's SharePoint site url (UNVERIFIED key: see the module note). */
const SITE_KEYS = ['sharepointSiteUrl', 'spoSiteUrl'];

/**
 * A channel's files destination: the team's SharePoint site, read from the
 * channel's or its team's thread properties, and the channel's name as the
 * folder ("General" for the team's own thread). The property key is not
 * confirmed live, so a thread without it is a clear refusal, never a guess.
 */
export function channelDestination(channel: RawConversation, all: readonly RawConversation[], channelName: string): Destination {
  const tp = channel.threadProperties ?? {};
  const team = tp.spaceId !== undefined ? all.find((c) => c.id === tp.spaceId) : undefined;
  const raw = [channel, team]
    .flatMap((c) => SITE_KEYS.map((k) => c?.threadProperties?.[k]))
    .find((v): v is string => typeof v === 'string' && v !== '');
  let siteUrl: string | undefined;
  if (raw !== undefined) {
    try {
      const u = new URL(raw);
      if (u.protocol === 'https:' && isSharePointHost(u.hostname)) siteUrl = `${u.origin}${u.pathname.replace(/\/+$/, '')}`;
    } catch {
      siteUrl = undefined;
    }
  }
  if (siteUrl === undefined) {
    throw new McpToolError("Cannot attach files in this channel: its team's SharePoint site is not on the channel's details.", {
      kind: 'unknown',
      hint:
        'Channel attachments need the team site Teams lists for the channel (not found here — this part is not yet verified ' +
        'against a live tenant). Send the files in a chat instead, or post a link to them. Nothing was uploaded or sent.',
    });
  }
  return { kind: 'channel', siteUrl, folder: channelName };
}

/** Encode each path segment, keeping the slashes. */
const encodePath = (p: string) => p.split('/').map(encodeURIComponent).join('/');

/** The site of a library: its web url without the library segment. */
function siteOf(driveWebUrl: string): string {
  return driveWebUrl.replace(/\/+$/, '').replace(/\/[^/]+$/, '');
}

/** The extension of a name, lower case, no dot. */
function extOf(name: string): string {
  const dot = name.lastIndexOf('.');
  return dot > 0 ? name.slice(dot + 1).toLowerCase() : '';
}

const GUID = /\{?([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})\}?/i;

interface DriveItem {
  id?: string;
  name?: string;
  size?: number;
  webUrl?: string;
  eTag?: string;
  cTag?: string;
  sharepointIds?: { listItemUniqueId?: string };
}

const describeDest = (d: Destination) =>
  d.kind === 'onedrive' ? `your OneDrive (${d.host}, "${d.folder}")` : `the channel folder "${d.folder}" on ${d.siteUrl}`;

/**
 * How long the first call for a destination (which is where a SharePoint token
 * is captured from the browser) may take before the send fails with an
 * actionable error, rather than holding the tool for the whole capture window.
 * The capture keeps listening in the background, so a retry right after
 * reloading the Teams tab finds the token.
 */
export const DEFAULT_TOKEN_WAIT_MS = 8_000;

export interface SharePointUploaderOptions {
  /** Fetch for the pre-authenticated upload-session url (no bearer). */
  fetchImpl?: typeof fetch;
  /** Fail the first SharePoint call for a destination after this long (default {@link DEFAULT_TOKEN_WAIT_MS}; 0 = no limit). */
  tokenWaitMs?: number;
}

/** The error for a SharePoint token that did not arrive: what happened, and what to do. */
function noTokenError(why: string): McpToolError {
  return new McpToolError(`Could not get a SharePoint token to upload the attachment (${why}).`, {
    kind: 'no_credential',
    hint:
      'Nothing was sent. Reload your signed-in Teams tab in the browser paired with the ContextMint Bridge (the token is ' +
      'captured from the page load), then retry the send straight away. A local install has no other upload route; ' +
      'to avoid it, put a link to the file in the message instead.',
  });
}

export class SharePointUploader implements AttachmentUploader {
  readonly #sp: SharePointRequester;
  readonly #fetchImpl: typeof fetch;
  readonly #tokenWaitMs: number;
  /** Library per destination: one discovery per process. */
  readonly #drives = new Map<string, Promise<{ id: string; webUrl: string }>>();

  constructor(sp: SharePointRequester, opts: SharePointUploaderOptions = {}) {
    this.#sp = sp;
    this.#fetchImpl = opts.fetchImpl ?? ((input, init) => fetch(input, init));
    this.#tokenWaitMs = opts.tokenWaitMs ?? DEFAULT_TOKEN_WAIT_MS;
  }

  /**
   * The destination's first request, where a missing SharePoint token shows up:
   * bounded by `tokenWaitMs`, and a capture failure (a plain Error) becomes an
   * actionable error. A typed error from the requester passes through.
   */
  async #firstRequest(url: string, init: { method: string }): Promise<{ status: number; body: string }> {
    const call = this.#sp.spRequest(url, init);
    let timer: NodeJS.Timeout | undefined;
    try {
      if (this.#tokenWaitMs <= 0) return await call;
      const timeout = new Promise<never>((_, reject) => {
        timer = setTimeout(() => reject(noTokenError(`none arrived within ${Math.round(this.#tokenWaitMs / 1000)} s`)), this.#tokenWaitMs);
      });
      return await Promise.race([call, timeout]);
    } catch (err) {
      if (err instanceof McpToolError) throw err;
      throw noTokenError(err instanceof Error && err.message !== '' ? err.message : String(err));
    } finally {
      if (timer !== undefined) clearTimeout(timer);
      call.catch(() => {});
    }
  }

  async upload(dest: Destination, file: { fileName: string; mimeType: string; bytes: Uint8Array }): Promise<UploadedFile> {
    const drive = await this.#drive(dest);
    const site = siteOf(drive.webUrl);
    const itemPath = `${site}/_api/v2.0/drives/${encodeURIComponent(drive.id)}/root:/${encodePath(dest.folder)}/${encodeURIComponent(file.fileName)}:`;
    const item =
      file.bytes.length <= SIMPLE_UPLOAD_MAX
        ? await this.#simple(itemPath, file, dest)
        : await this.#session(itemPath, file, dest);
    return this.#uploaded(item, drive, dest, file);
  }

  async share(file: UploadedFile, objectIds: readonly string[]): Promise<void> {
    if (objectIds.length === 0) return;
    const url = `${file.siteUrl}/_api/v2.0/drives/${encodeURIComponent(file.driveId)}/items/${encodeURIComponent(file.itemId)}/invite`;
    const r = await this.#sp.spRequest(url, {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({
        requireSignIn: true,
        sendInvitation: false,
        roles: ['read'],
        recipients: objectIds.map((objectId) => ({ objectId })),
      }),
    });
    if (r.status >= 200 && r.status < 300) return;
    throw await this.#refused(r.status, `share "${file.name}" with the chat's members`, 'permission to share files with people in your organisation (Sites.Manage / AllSites.Manage, and a tenant sharing policy that allows it)');
  }

  /** The library a destination writes to: `{id, webUrl}`. */
  #drive(dest: Destination): Promise<{ id: string; webUrl: string }> {
    const key = dest.kind === 'onedrive' ? `od:${dest.host}` : `ch:${dest.siteUrl}`;
    let p = this.#drives.get(key);
    if (p === undefined) {
      p = this.#discover(dest);
      this.#drives.set(key, p);
      p.catch(() => this.#drives.delete(key));
    }
    return p;
  }

  async #discover(dest: Destination): Promise<{ id: string; webUrl: string }> {
    const url =
      dest.kind === 'onedrive'
        ? `https://${dest.host}/_api/v2.0/me/drive?$select=id,webUrl`
        : `${dest.siteUrl}/_api/v2.0/drive?$select=id,webUrl`;
    const r = await this.#firstRequest(url, { method: 'GET' });
    if (r.status < 200 || r.status >= 300) {
      throw await this.#refused(r.status, `find ${describeDest(dest)}`, writeScopeFor(dest));
    }
    const d = parse<{ id?: string; webUrl?: string }>(r.body);
    if (typeof d.id !== 'string' || typeof d.webUrl !== 'string') {
      throw new McpToolError(`SharePoint did not say where ${describeDest(dest)} is.`, { kind: 'http' });
    }
    return { id: d.id, webUrl: d.webUrl.replace(/\/+$/, '') };
  }

  async #simple(itemPath: string, file: { fileName: string; mimeType: string; bytes: Uint8Array }, dest: Destination): Promise<DriveItem> {
    const r = await this.#sp.spRequest(`${itemPath}/content?@microsoft.graph.conflictBehavior=rename`, {
      method: 'PUT',
      headers: { 'content-type': file.mimeType },
      body: file.bytes,
    });
    if (r.status < 200 || r.status >= 300) throw await this.#refused(r.status, `save "${file.fileName}" to ${describeDest(dest)}`, writeScopeFor(dest));
    return parse<DriveItem>(r.body);
  }

  async #session(itemPath: string, file: { fileName: string; bytes: Uint8Array }, dest: Destination): Promise<DriveItem> {
    const r = await this.#sp.spRequest(`${itemPath}/createUploadSession`, {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ item: { '@microsoft.graph.conflictBehavior': 'rename' } }),
    });
    if (r.status < 200 || r.status >= 300) throw await this.#refused(r.status, `start uploading "${file.fileName}" to ${describeDest(dest)}`, writeScopeFor(dest));
    const uploadUrl = parse<{ uploadUrl?: string }>(r.body).uploadUrl;
    let target: URL | undefined;
    try {
      target = typeof uploadUrl === 'string' ? new URL(uploadUrl) : undefined;
    } catch {
      target = undefined;
    }
    if (target === undefined || target.protocol !== 'https:' || !isSharePointHost(target.hostname)) {
      throw new McpToolError('SharePoint returned an upload session address that is not a SharePoint https url; nothing was uploaded.', { kind: 'http' });
    }

    const total = file.bytes.length;
    for (let start = 0; start < total; start += CHUNK_BYTES) {
      const end = Math.min(start + CHUNK_BYTES, total) - 1;
      const res = await fetchBounded(
        target.toString(),
        {
          method: 'PUT',
          headers: { 'content-range': `bytes ${start}-${end}/${total}`, 'content-length': String(end - start + 1) },
          body: file.bytes.subarray(start, end + 1) as BodyInit,
          redirect: 'error',
        },
        { read: 'text', service: 'SharePoint', timeoutMs: CHUNK_TIMEOUT_MS, fetchImpl: this.#fetchImpl },
      );
      if (res.status === 202) continue;
      if (res.status === 200 || res.status === 201) return parse<DriveItem>(res.body);
      // Abandon the session (best effort) so no half-file lingers.
      await fetchBounded(target.toString(), { method: 'DELETE', redirect: 'error' }, { read: 'none', fetchImpl: this.#fetchImpl }).catch(() => {});
      throw new McpToolError(`SharePoint refused part of "${file.fileName}" (HTTP ${res.status}); nothing was sent.`, {
        kind: 'http',
        status: res.status,
        hint: 'Retry; a 413 or 416 means the upload session was lost.',
      });
    }
    throw new McpToolError(`SharePoint never confirmed the upload of "${file.fileName}"; nothing was sent.`, { kind: 'http' });
  }

  #uploaded(item: DriveItem, drive: { id: string; webUrl: string }, dest: Destination, file: { fileName: string; bytes: Uint8Array }): UploadedFile {
    const uniqueId = item.sharepointIds?.listItemUniqueId ?? GUID.exec(item.eTag ?? '')?.[1] ?? GUID.exec(item.cTag ?? '')?.[1];
    if (typeof item.id !== 'string' || uniqueId === undefined) {
      throw new McpToolError(`SharePoint stored "${file.fileName}" but did not return its id, so it cannot be attached; nothing was sent.`, {
        kind: 'http',
        hint: `The file is in ${describeDest(dest)}; remove it there if it is not wanted.`,
      });
    }
    const name = typeof item.name === 'string' && item.name !== '' ? item.name : file.fileName;
    const objectUrl = `${drive.webUrl}/${encodePath(dest.folder)}/${encodeURIComponent(name)}`;
    return {
      name,
      size: typeof item.size === 'number' ? item.size : file.bytes.length,
      fileType: extOf(name),
      driveId: drive.id,
      itemId: item.id,
      uniqueId: uniqueId.toLowerCase(),
      siteUrl: siteOf(drive.webUrl),
      objectUrl,
      webUrl: typeof item.webUrl === 'string' ? item.webUrl : objectUrl,
    };
  }

  /** The error for a refused SharePoint call; a 401/403 names the permission it needed and the token's scopes. */
  async #refused(status: number, what: string, needed: string): Promise<McpToolError> {
    if (status === 401 || status === 403) {
      const held = await this.#sp.grantedScopes().catch(() => undefined);
      return new McpToolError(`SharePoint refused to ${what} (${status}): this needs ${needed}.`, {
        kind: status === 401 ? 'credential_rejected' : 'http',
        status,
        hint:
          (held !== undefined ? `The captured SharePoint token carries: ${held}. ` : '') +
          'Nothing was sent. Reload your Teams tab (so a fresh token is captured) and retry; if it is refused again, the account or tenant does not allow it.',
      });
    }
    if (status === 404) return new McpToolError(`SharePoint could not ${what}: not found (404).`, { kind: 'http', status });
    if (status === 507) return new McpToolError(`SharePoint could not ${what}: the storage is full (507).`, { kind: 'http', status });
    return new McpToolError(`SharePoint could not ${what} (HTTP ${status}). Nothing was sent.`, {
      kind: 'http',
      status,
      ...(status >= 500 || status === 429 ? { hint: 'Retry shortly.' } : {}),
    });
  }
}

/** The delegated permission a write to `dest` needs, for the 401/403 message. */
function writeScopeFor(dest: Destination): string {
  return dest.kind === 'onedrive'
    ? 'write access to your OneDrive (delegated permission MyFiles.Write)'
    : "write access to the team's SharePoint site (delegated permission AllSites.Write)";
}

function parse<T>(body: string): T {
  try {
    return JSON.parse(body) as T;
  } catch {
    throw new McpToolError('SharePoint returned a response that is not JSON.', { kind: 'http' });
  }
}

/**
 * `properties.files` for a message carrying these files: a JSON STRING, as
 * every `properties.*` value is, of Teams file cards. The keys are those
 * received messages carry (docs/plans/2026-10-10-chatsvc-api.md); the
 * constant values (`version`, `state`, `permissionScope`, `fileChicletState`)
 * are inferred; Teams kept them as written and rendered the cards (live
 * 2026-12-01).
 */
export function filesProperty(files: readonly UploadedFile[]): string {
  return JSON.stringify(
    files.map((f) => ({
      '@type': 'http://schema.skype.com/File',
      version: 2,
      id: f.uniqueId,
      baseUrl: `${f.siteUrl}/`,
      type: f.fileType,
      title: f.name,
      state: 'active',
      objectUrl: f.objectUrl,
      providerData: '',
      itemid: f.uniqueId,
      fileName: f.name,
      fileType: f.fileType,
      fileInfo: {
        itemId: null,
        fileUrl: f.objectUrl,
        siteUrl: `${f.siteUrl}/`,
        serverRelativeUrl: '',
        shareUrl: f.webUrl,
        shareId: null,
      },
      botFileProperties: {},
      permissionScope: 'users',
      filePreview: {},
      fileChicletState: { serviceName: 'p2p', state: 'active' },
    })),
  );
}
