/**
 * The SharePoint download client — fetches the CONTENTS of a shared file that
 * lives in a Teams chat.
 *
 * A shared file is not in the Teams AMS object store inline images come from; it
 * is in SharePoint, and reading it needs a SharePoint token, NOT the chat-service
 * token `chatsvc.ts` holds (chatsvc's token returns 401 on SharePoint, and Graph
 * `/shares` returns 403). Verified live 2026-10-11, the one route that works:
 *
 *   GET https://{host}/_api/v2.1/shares/u!{base64url(objectUrl)}/driveItem
 *       ?$select=id,size,@content.downloadUrl      [Authorization: Bearer <SP>]
 *   GET {@content.downloadUrl}                     [no auth — pre-signed]
 *   → the file's bytes
 *
 * The SP token is captured from the user's browser (see `sharepoint-auth.ts`).
 * One token serves every SharePoint host of the tenant — verified live
 * 2026-11-09, a token captured from one OneDrive host returned 200 on another
 * OneDrive region host and on the team-site root — so this client holds ONE
 * `TokenManager`, with the same capture-on-401 recovery `ChatServiceClient` has.
 * (It once held one per host, which made every new host wait for the user to
 * open a file from it; the 403 that suggested per-host tokens was a per-file
 * permission denial.) A 403 is expected — an account that cannot open the
 * file — and degrades gracefully; it never crashes the tool.
 *
 * As with `chatsvc.ts`, once a token is held every request is a plain Node
 * `fetch` — the bridge is only ever touched to capture the token.
 */
import { mkdtemp, open, readFile, rm, stat } from 'node:fs/promises';
import { createWriteStream } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Readable, Transform } from 'node:stream';
import { pipeline } from 'node:stream/promises';
import { fetchBounded, McpToolError, parseBoolEnv } from '@chrischall/mcp-utils';
import { isHostedEnv } from '@chrischall/mcp-utils/export';
import { describeTransportFailure } from './network-error.js';
import { createCapturedTokenManager, type TokenManager } from '@chrischall/mcp-utils/session';
import { createSharePointTokenCache, type SharePointTokenCache } from './sharepoint-token-cache.js';
import { knownSharePointHosts } from './bridge-scope.js';
import { PACKAGE_NAME } from './version.js';
import type { BrowserDownloadResult } from './sharepoint-auth.js';
import { browserOpener, type OpenInBrowser } from './browser-open.js';

/**
 * Capture a SharePoint token for `host` lazily.
 *
 * `sharepoint-auth.ts` pulls in `@chrischall/mcp-utils/fetchproxy`, whose
 * optional `@fetchproxy/server` peer the `.mcpb` bundle ships no `node_modules`
 * for — so a top-level import would throw `ERR_MODULE_NOT_FOUND` before the
 * server could answer `initialize`. Deferring it (exactly as `chatsvc.ts` does
 * for its own capture) keeps boot free of the bridge.
 */
async function captureSharePointTokenLazily(hosts: string[]): Promise<string> {
  const mod = await import('./sharepoint-auth.js');
  return mod.captureSharePointTokenViaFetchproxy(hosts);
}

/**
 * Download a shared file through the browser's own `chrome.downloads`, lazily
 * (see {@link captureSharePointTokenLazily} for why the bridge peer is only ever
 * imported on demand). Returns the saved local path + metadata.
 */
async function downloadViaBrowserLazily(objectUrl: string, env: NodeJS.ProcessEnv): Promise<BrowserDownloadResult> {
  const mod = await import('./sharepoint-auth.js');
  return mod.downloadSharePointFileViaBrowser(objectUrl, env);
}

/** Per-request deadline, covering the body read. */
const REQUEST_TIMEOUT_MS = 60_000;

/** Per-request deadline for an upload request (a whole small file rides in one). */
const UPLOAD_TIMEOUT_MS = 120_000;

/** Sentinel: the browser `download` capability is declared but not yet granted in the bridge. */
const GRANT_NEEDED = Symbol('download-grant-needed');

/** Sentinel: the browser download got SharePoint's sign-in page — no browser session on that host yet. */
const SIGN_IN = Symbol('sign-in-page');

type Downloaded = { mimeType: string; data: Buffer; size: number };

/**
 * A file handed back ON DISK rather than in memory: a temp file the caller now
 * owns (move it or delete it). Only with `diskMaxBytes`, and only for a file
 * over the in-memory `maxBytes`.
 */
export type DownloadedToDisk = { mimeType: string; path: string; size: number };

/** Options for {@link SharePointClient.downloadFile}. */
export interface DownloadOptions {
  /**
   * Keep a file larger than `maxBytes` (but no larger than this) on disk and
   * return its path instead of refusing it — so a big file is fetched ONCE and
   * never thrown away. Local installs only: the path is on this machine.
   */
  diskMaxBytes?: number;
}

/** How long streaming a large file to disk may take before it is abandoned. */
const STREAM_TIMEOUT_MS = 15 * 60_000;

/**
 * Whether a browser-download failure is specifically the `download` capability
 * not being granted yet (the one-time approval), as opposed to the capability
 * being unavailable (Safari) or the saved file being off-machine (hosted). The
 * bridge reports it as `capability "download" not granted` / `capability_denied`.
 */
function isDownloadGrantMissing(err: unknown): boolean {
  const m = err instanceof Error ? err.message : '';
  return /\bdownload\b/i.test(m) && /not granted|denied/i.test(m);
}

/**
 * What a browser-saved download is when SharePoint served a page IN PLACE of
 * the requested file: `?download=1` answers with HTML when it cannot hand over
 * the file, and chrome.downloads saves that page as if it were the file. Seen
 * live:
 *   - `'sign-in'`: the federated sign-in interstitial (a `Working...` page
 *     auto-POSTing to `/_forms/default.aspx`) on a host the browser held no
 *     session for, e.g. a region host (`{tenant}ind-my`) never visited;
 *   - `'access-denied'`: the access-denied / request-access page
 *     (script-first, carrying `g_requestAccessContext`) for a file the user's
 *     account has not been given;
 *   - `'other-page'`: any other HTML body for a file that is not itself a web
 *     page — never the file.
 * `null` means the bytes are the file. For a shared `.html`/`.aspx` file only
 * the sign-in and access-denied markers count, so a genuine web page comes back.
 */
type PageInPlaceOfFile = 'sign-in' | 'access-denied' | 'other-page';

/** The host of a url for a message, or the url itself when it will not parse. */
function hostOf(url: string): string {
  try {
    return new URL(url).host;
  } catch {
    return url;
  }
}

function pageInPlaceOfFile(data: Buffer, mime: string | undefined, objectUrl: string): PageInPlaceOfFile | null {
  const head = data.subarray(0, 64 * 1024).toString('latin1');
  const isHtml = /^text\/html\b/i.test(mime ?? '') || /^\s*<(!doctype\s+html|html|head|body|script)\b/i.test(head);
  if (!isHtml) return null;
  if (/\/_forms\/default\.aspx/i.test(head)) return 'sign-in';
  if (/g_requestAccessContext|\bAccessDenied\b/i.test(head)) return 'access-denied';
  let wantsPage = false;
  try {
    wantsPage = /\.(x?html?|aspx?)$/i.test(new URL(objectUrl).pathname);
  } catch {
    // An unparseable url was vetted by the browser path already; treat as a file.
  }
  return wantsPage ? null : 'other-page';
}

/** The first `n` bytes of a file, for sniffing a page saved in place of a large file. */
async function readHead(path: string, n: number): Promise<Buffer> {
  const fh = await open(path, 'r');
  try {
    const buf = Buffer.alloc(n);
    const { bytesRead } = await fh.read(buf, 0, n, 0);
    return buf.subarray(0, bytesRead);
  } finally {
    await fh.close();
  }
}

/** Env var raising the cap on a shared file saved to disk (bytes). */
export const MAX_DOWNLOAD_ENV = 'TEAMS_MAX_DOWNLOAD_BYTES';

/** Run one fetch, turning "never got a response" into an error naming the host and cause. */
async function reachable<T>(url: string, run: () => Promise<T>): Promise<T> {
  try {
    return await run();
  } catch (e) {
    throw describeTransportFailure(e, url, 'SharePoint') ?? e;
  }
}

/** The subset of the driveItem response the download needs. */
interface DriveItemMeta {
  id?: string;
  size?: number;
  /** A pre-signed link, fetched with no auth. */
  '@content.downloadUrl'?: string;
}

export interface SharePointClientOptions {
  env?: NodeJS.ProcessEnv;
  /** Injected for tests so no suite ever touches the real bridge. Captures off any of `hosts`. */
  captureToken?: (hosts: string[]) => Promise<string>;
  /** The SharePoint hosts the bridge has granted a capture of. Default: `knownSharePointHosts(env)`. */
  knownHosts?: () => string[];
  /**
   * Download a shared file through the browser (`chrome.downloads`), returning
   * the saved local path. Injected for tests so no suite touches the real
   * bridge; default downloads via the bridge lazily. A thrown error or a
   * `null` means "browser download unavailable" and the client falls back to
   * the bearer-token path.
   */
  browserDownload?: (objectUrl: string) => Promise<BrowserDownloadResult | null>;
  /**
   * Opens a file's link in a browser tab when the browser download hits the
   * sign-in page, so the browser signs in to that host. Default:
   * {@link browserOpener} (`null` — never open — with
   * `TEAMS_OPEN_SIGNIN_TAB=false`). Injected for tests.
   */
  openInBrowser?: OpenInBrowser | null;
  /** How often to retry the browser download after opening a sign-in tab. Default 2s. */
  signInPollMs?: number;
  /** How long to keep retrying after opening a sign-in tab. Default 30s. */
  signInTimeoutMs?: number;
  /** Injected for tests. */
  sleep?: (ms: number) => Promise<void>;
  fetchImpl?: typeof fetch;
}

export class SharePointClient {
  readonly #env: NodeJS.ProcessEnv;
  readonly #capture: (hosts: string[]) => Promise<string>;
  readonly #knownHosts: () => string[];
  readonly #browserDownload: (objectUrl: string) => Promise<BrowserDownloadResult | null>;
  readonly #openInBrowser: OpenInBrowser | null;
  readonly #signInPollMs: number;
  readonly #signInTimeoutMs: number;
  readonly #sleep: (ms: number) => Promise<void>;
  /**
   * Per SharePoint host, the one sign-in tab this process opened for it: it
   * settles `true` once the browser has a session there, `false` if it never
   * did. Kept for the life of the process, so a host gets at most one tab — a
   * second would not bring a session the first did not.
   */
  readonly #signIns = new Map<string, Promise<boolean>>();
  readonly #fetchImpl: typeof fetch;
  readonly #cache: SharePointTokenCache | null;
  /**
   * Deferred configuration error. The constructor never throws, so the server
   * still boots (and answers `tools/list`) with no credential present.
   */
  readonly #configError: McpToolError | null = null;
  /** The one `TokenManager`: one SharePoint token serves every host of the tenant. */
  #manager: TokenManager | null = null;
  /** The capture host of the file being fetched — where a first-ever capture looks. */
  #fileCaptureHost = '';

  constructor(opts: SharePointClientOptions = {}) {
    this.#env = opts.env ?? process.env;
    this.#capture = opts.captureToken ?? captureSharePointTokenLazily;
    this.#knownHosts = opts.knownHosts ?? (() => knownSharePointHosts(this.#env));
    this.#browserDownload = opts.browserDownload ?? ((objectUrl) => downloadViaBrowserLazily(objectUrl, this.#env));
    this.#openInBrowser = opts.openInBrowser !== undefined ? opts.openInBrowser : browserOpener({ env: this.#env });
    this.#signInPollMs = opts.signInPollMs ?? 2_000;
    this.#signInTimeoutMs = opts.signInTimeoutMs ?? 30_000;
    this.#sleep = opts.sleep ?? ((ms) => new Promise((r) => setTimeout(r, ms)));
    // A receiver-safe wrapper, never the bare global: older undici throws
    // `Illegal invocation` when `fetch` is called with a non-global receiver.
    this.#fetchImpl = opts.fetchImpl ?? ((input, init) => fetch(input, init));
    this.#cache = createSharePointTokenCache(this.#env);

    // Unlike chatsvc there is NO direct-token env var: a SharePoint token is
    // only ever captured from the browser, so with the bridge off there is no
    // way to get one. Defer that as a clean no_credential rather than letting a
    // download attempt the bridge.
    if (parseBoolEnv('TEAMS_DISABLE_FETCHPROXY', { env: this.#env })) {
      this.#configError = new McpToolError('SharePoint file download is disabled (no token source).', {
        kind: 'no_credential',
        hint:
          'Unset TEAMS_DISABLE_FETCHPROXY so a SharePoint token can be captured from a ' +
          'signed-in Teams browser tab when a shared file is opened.',
      });
    }
  }

  /** Whether a token could be obtained at all (the bridge is not disabled). */
  isConfigured(): boolean {
    return this.#configError === null;
  }

  /**
   * Download the contents of a shared file by its `objectUrl` (the `url` a file
   * attachment carries). Returns the bytes, the mime type and the byte count.
   *
   * Two paths, browser-first:
   *   1. {@link #downloadViaBrowser} — `chrome.downloads` with the browser's own
   *      cookies. No token capture, so it works even when an idle Teams tab's
   *      cached token would starve the bearer capture, and on any tenant host
   *      without a per-host grant. Local installs only (it reads the saved file
   *      off the same disk).
   *   2. {@link #downloadViaBearer} — the SharePoint v2.1 shares API with a
   *      captured bearer token. The fallback: hosted installs, Safari (no
   *      `chrome.downloads`), or a denied/failed browser download.
   *
   * The URL comes out of message content — i.e. it is attacker-influenced — so
   * each path vets it (https only, a concrete `*.sharepoint.com` tenant host)
   * BEFORE it is used. Anything else would hand the browser's cookies or the
   * SharePoint bearer to whoever wrote the message.
   */
  async downloadFile(objectUrl: string, maxBytes: number): Promise<Downloaded>;
  async downloadFile(objectUrl: string, maxBytes: number, opts: DownloadOptions): Promise<Downloaded | DownloadedToDisk>;
  async downloadFile(
    objectUrl: string,
    maxBytes: number,
    opts: DownloadOptions = {},
  ): Promise<Downloaded | DownloadedToDisk> {
    this.#requireConfigured();

    // An oversize file thrown here propagates (the attachment tool degrades to
    // metadata + link) rather than falling through to the bearer path, which
    // would otherwise capture a token only to re-derive the same limit.
    const viaBrowser = await this.#downloadViaBrowser(objectUrl, maxBytes, opts);
    if (viaBrowser !== null && viaBrowser !== GRANT_NEEDED) return viaBrowser;

    // The browser path was unavailable. If it was specifically a MISSING grant
    // (a local install where the user has not yet approved the `download`
    // capability), the bearer path will probably hit its flaky capture — so if
    // it fails too, tell the user the one thing that fixes everything: approve
    // the grant. Otherwise (hosted, Safari) the bearer path is simply the way.
    try {
      return await this.#downloadViaBearer(objectUrl, maxBytes, opts);
    } catch (err) {
      throw viaBrowser === GRANT_NEEDED ? this.#withGrantHint(err) : err;
    }
  }

  /**
   * The browser-download path. Returns the bytes, {@link GRANT_NEEDED} when the
   * `download` capability has not been approved in the bridge yet, or `null`
   * when it is unavailable for any other reason (hosted install, Safari, a bad
   * URL) — either sentinel sends the caller to the bearer path. Throws only for
   * an oversize file: a terminal, actionable outcome.
   */
  async #downloadViaBrowser(
    objectUrl: string,
    maxBytes: number,
    opts: DownloadOptions,
  ): Promise<Downloaded | DownloadedToDisk | typeof GRANT_NEEDED | null> {
    // Hosted: the browser would save the file on the USER's machine, which this
    // server can never read — a full download wasted on every call before the
    // bearer fallback. Go straight to the bearer path, which checks the size first.
    if (isHostedEnv(this.#env)) return null;
    const first = await this.#browserAttempt(objectUrl, maxBytes, opts);
    return first === SIGN_IN ? this.#afterSignInPage(objectUrl, maxBytes, opts) : first;
  }

  /**
   * The browser download got SharePoint's sign-in page: the browser has no
   * session on that host yet. Open the file's link in a browser tab — loading a
   * page there runs the (normally silent) sign-on and sets the host's cookies —
   * then retry the download until it gets past the sign-in page or the wait
   * runs out. The tab is left open. Returns the file, or `null` to send the
   * caller to the bearer path; an access-denied or oversize outcome on a retry
   * throws, as on the first try.
   *
   * At most ONE tab per host per process (see {@link #signIns}): concurrent
   * downloads on the host wait for that tab and then try once more, and later
   * ones never open another.
   */
  async #afterSignInPage(
    objectUrl: string,
    maxBytes: number,
    opts: DownloadOptions,
  ): Promise<Downloaded | DownloadedToDisk | null> {
    const host = hostOf(objectUrl);
    const pending = this.#signIns.get(host);
    if (pending !== undefined) {
      if (!(await pending)) return null;
      const again = await this.#browserAttempt(objectUrl, maxBytes, opts);
      return again === SIGN_IN || again === GRANT_NEEDED ? null : again;
    }
    if (this.#openInBrowser === null) return null;

    let settle: (signedIn: boolean) => void = () => {};
    this.#signIns.set(host, new Promise<boolean>((resolve) => (settle = resolve)));
    let signedIn = false;
    try {
      if (!(await this.#openInBrowser(objectUrl))) return null;
      const tries = Math.max(1, Math.ceil(this.#signInTimeoutMs / this.#signInPollMs));
      for (let i = 0; i < tries; i++) {
        await this.#sleep(this.#signInPollMs);
        let r: Downloaded | DownloadedToDisk | typeof SIGN_IN | typeof GRANT_NEEDED | null;
        try {
          r = await this.#browserAttempt(objectUrl, maxBytes, opts);
        } catch (err) {
          // Access denied or oversize: either way the browser got past sign-in.
          signedIn = true;
          throw err;
        }
        if (r === SIGN_IN) continue;
        signedIn = r !== null && r !== GRANT_NEEDED;
        return r === GRANT_NEEDED ? null : r;
      }
      return null;
    } finally {
      settle(signedIn);
    }
  }

  /**
   * One browser-download attempt. Returns the bytes, {@link SIGN_IN} when
   * SharePoint served its sign-in page instead, {@link GRANT_NEEDED} when the
   * `download` capability has not been approved in the bridge yet, or `null`
   * when it is unavailable for any other reason (hosted install, Safari, a bad
   * URL, some other page in place of the file). Throws for an oversize file or
   * an access-denied page: terminal, actionable outcomes.
   */
  async #browserAttempt(
    objectUrl: string,
    maxBytes: number,
    opts: DownloadOptions = {},
  ): Promise<Downloaded | DownloadedToDisk | typeof SIGN_IN | typeof GRANT_NEEDED | null> {
    let meta: BrowserDownloadResult | null;
    try {
      meta = await this.#browserDownload(objectUrl);
    } catch (err) {
      // Unavailable, denied, or a bad URL — the bearer path vets and reports.
      // A missing `download` grant is singled out so the caller can say so.
      return isDownloadGrantMissing(err) ? GRANT_NEEDED : null;
    }
    if (meta === null) return null;

    // The hard cap: `diskMaxBytes` when a large file may be kept on disk, else
    // the in-memory cap. The browser reports the size before we read: refuse
    // an oversize file without reading it, same as the bearer path's check.
    const limit = Math.max(maxBytes, opts.diskMaxBytes ?? 0);
    if (typeof meta.bytes === 'number' && meta.bytes > limit) {
      await this.#removeTemp(meta.path);
      throw this.#tooLargeError(meta.bytes, limit);
    }

    // Over the in-memory cap but allowed on disk: hand back the browser's own
    // saved file — never read whole, never deleted, never fetched again.
    if (opts.diskMaxBytes !== undefined) {
      const kept = await this.#keepOnDisk(meta, maxBytes, limit, objectUrl);
      if (kept !== undefined) return kept;
    }

    let data: Buffer;
    try {
      data = await readFile(meta.path);
    } catch {
      // The saved file is not on this machine (a hosted install) or vanished:
      // fall back to the bearer path.
      await this.#removeTemp(meta.path);
      return null;
    }
    await this.#removeTemp(meta.path);

    // A page saved in place of the file is not the file.
    const page = pageInPlaceOfFile(data, meta.mime, objectUrl);
    // Access denied: the browser asked as the user's own account and was
    // refused. The bearer token is that same account, so trying it would only
    // burn a capture timeout (~60s) to reach the same 403. Fail now, as a 403,
    // which the attachment tool turns into "ask whoever shared it for access".
    if (page === 'access-denied') {
      throw new McpToolError(`Your account cannot open this file on ${hostOf(objectUrl)}.`, {
        kind: 'http',
        status: 403,
        hint: 'Open its link to request access from whoever shared it, then retry.',
      });
    }
    // A sign-in page: no browser session on that host yet — the caller opens a
    // tab there and retries (see #afterSignInPage).
    if (page === 'sign-in') return SIGN_IN;
    // Any other page: let the bearer path (one token serves every host) try,
    // and degrade to metadata + link cleanly if it cannot.
    if (page !== null) return null;

    // `bytes: 0` means the browser could not report the size, so the cap was not
    // checked above — enforce it now on the real length.
    if (data.length > maxBytes) throw this.#tooLargeError(data.length, maxBytes);

    const mimeType = typeof meta.mime === 'string' && meta.mime !== '' ? meta.mime.split(';')[0].trim() : 'application/octet-stream';
    return { mimeType, data, size: data.length };
  }

  /**
   * The disk route of a browser download: when the saved file (its real size,
   * read off the disk — the browser may report 0) is over `maxBytes`, sniff its
   * head for a page saved in place of the file, and otherwise return it as is.
   * `undefined` when it fits in memory (the caller reads it as before).
   */
  async #keepOnDisk(
    meta: BrowserDownloadResult,
    maxBytes: number,
    limit: number,
    objectUrl: string,
  ): Promise<DownloadedToDisk | typeof SIGN_IN | null | undefined> {
    let size: number;
    try {
      size = (await stat(meta.path)).size;
    } catch {
      // Not on this machine (hosted) or gone: the caller's read falls back.
      return undefined;
    }
    if (size <= maxBytes) return undefined;
    if (size > limit) {
      await this.#removeTemp(meta.path);
      throw this.#tooLargeError(size, limit);
    }
    const head = await readHead(meta.path, 64 * 1024);
    const page = pageInPlaceOfFile(head, meta.mime, objectUrl);
    if (page !== null) {
      await this.#removeTemp(meta.path);
      if (page === 'access-denied') {
        throw new McpToolError(`Your account cannot open this file on ${hostOf(objectUrl)}.`, {
          kind: 'http',
          status: 403,
          hint: 'Open its link to request access from whoever shared it, then retry.',
        });
      }
      return page === 'sign-in' ? SIGN_IN : null;
    }
    const mimeType =
      typeof meta.mime === 'string' && meta.mime !== '' ? meta.mime.split(';')[0].trim() : 'application/octet-stream';
    return { mimeType, path: meta.path, size };
  }

  /** Delete a browser-downloaded temp file, best-effort (it was ours to clean up). */
  async #removeTemp(path: string): Promise<void> {
    await rm(path, { force: true }).catch(() => {});
  }

  /**
   * Append, to a failed bearer-path error, the one fix for a local install whose
   * only problem is the un-approved `download` grant: approve it and the file
   * downloads straight through the browser with no token capture at all.
   */
  #withGrantHint(err: unknown): unknown {
    const extra =
      `If this is a local install, the simplest fix is to approve the ContextMint Bridge grant that adds ` +
      `file download for ${PACKAGE_NAME} (open the extension popup) — then the file is fetched straight through ` +
      `the browser with no token capture needed.`;
    if (err instanceof McpToolError) {
      return new McpToolError(err.message, {
        ...(err.kind !== undefined ? { kind: err.kind } : {}),
        ...(err.status !== undefined ? { status: err.status } : {}),
        hint: err.hint !== undefined && err.hint !== '' ? `${err.hint} ${extra}` : extra,
        cause: err,
      });
    }
    return err;
  }

  /** The oversize-file error, shared by both download paths. */
  #tooLargeError(size: number, maxBytes: number): McpToolError {
    const mb = (n: number) => `${Math.round(n / (1024 * 1024))} MB`;
    return new McpToolError(`The file is ${mb(size)}, larger than the ${mb(maxBytes)} download limit.`, {
      kind: 'too_large',
      // Generic: teams_export_messages shows this too, and has no max_bytes —
      // teams_get_attachment adds its own advice (see `tooLargeFailure`).
      hint: `This file is ${mb(size)}; open it with its link.`,
    });
  }

  /**
   * The bearer-token path: the SharePoint v2.1 shares API with a token captured
   * from the browser. The fallback when {@link #downloadViaBrowser} is
   * unavailable.
   */
  async #downloadViaBearer(
    objectUrl: string,
    maxBytes: number,
    opts: DownloadOptions = {},
  ): Promise<Downloaded | DownloadedToDisk> {
    let target: URL;
    try {
      target = new URL(objectUrl);
    } catch {
      throw new McpToolError('Refusing to download a file whose link is not a URL.', {
        hint: 'Pass a file url exactly as a message listing returned it.',
      });
    }

    // `isSharePointHost` lives in the lazily-imported auth module (see
    // `captureSharePointTokenLazily`); loaded here too so the host is vetted with
    // the one authoritative check rather than a duplicate.
    const { isSharePointHost } = await import('./sharepoint-auth.js');
    const host = target.hostname;
    if (target.protocol !== 'https:' || !isSharePointHost(host)) {
      throw new McpToolError(`Refusing to download a file from ${target.protocol}//${host}.`, {
        hint: 'Only https files on a *.sharepoint.com tenant host are downloaded.',
      });
    }

    // The driveItem GET goes to the FILE's host. The token comes from whichever
    // host a capture reads it off: one already granted, else this file's
    // OneDrive host (see `#captureHosts` and `captureHostFor`).
    const { captureHostFor } = await import('./sharepoint-auth.js');
    this.#fileCaptureHost = captureHostFor(host);

    // `u!` + unpadded base64url of the full objectUrl (Node's `base64url` already
    // uses `-`/`_` and drops padding), matching the live spike.
    const share = `u!${Buffer.from(objectUrl, 'utf8').toString('base64url')}`;
    const driveItemUrl = `https://${host}/_api/v2.1/shares/${share}/driveItem?$select=id,size,@content.downloadUrl`;

    const meta = await this.#getDriveItem(driveItemUrl);

    // Refuse an oversize file BEFORE streaming it: the driveItem carries `size`,
    // so a file past the cap degrades to metadata + link (the attachment tool
    // surfaces this hint) instead of fetching to the byte limit and tripping a
    // less actionable read error.
    const limit = Math.max(maxBytes, opts.diskMaxBytes ?? 0);
    if (typeof meta.size === 'number' && meta.size > limit) {
      throw this.#tooLargeError(meta.size, limit);
    }

    const downloadUrl = meta['@content.downloadUrl'];
    if (typeof downloadUrl !== 'string' || downloadUrl === '') {
      throw new McpToolError('SharePoint returned no download link for the file.', {
        kind: 'http',
        hint: 'The file may be a folder or a format with no direct content; open it with its link.',
      });
    }

    // Over the in-memory cap but allowed on disk: stream it to a temp file.
    if (opts.diskMaxBytes !== undefined && typeof meta.size === 'number' && meta.size > maxBytes) {
      return this.#streamToDisk(downloadUrl, limit);
    }
    return this.#fetchContent(downloadUrl, maxBytes);

    // fallback: sharepointIds route — the proven shares route above has not 404'd
    // in testing; the documented driveId/siteId/listItemUniqueId addressing stays
    // out until a real 404 warrants it (plan Task 3, optional).
  }

  /**
   * One authed SharePoint request, for the attachment upload (`file-upload.ts`):
   * the URL must be https on a concrete `*.sharepoint.com` host (the bearer goes
   * nowhere else), a redirect is an error rather than a hop that carries the
   * bearer, and a 401 re-captures once and replays once (`withAuth`). Returns
   * the status and the body text; the caller maps the status.
   */
  async spRequest(
    url: string,
    init: { method: string; headers?: Record<string, string>; body?: Uint8Array | string },
  ): Promise<{ status: number; body: string }> {
    this.#requireConfigured();
    let target: URL;
    try {
      target = new URL(url);
    } catch {
      throw new McpToolError('Refusing a SharePoint request whose address is not a URL.', { kind: 'unknown' });
    }
    const { isSharePointHost, captureHostFor } = await import('./sharepoint-auth.js');
    if (target.protocol !== 'https:' || !isSharePointHost(target.hostname)) {
      throw new McpToolError(`Refusing to send the SharePoint token to ${target.protocol}//${target.hostname}.`, {
        kind: 'unknown',
        hint: 'Only https *.sharepoint.com tenant hosts are called.',
      });
    }
    this.#fileCaptureHost = captureHostFor(target.hostname);
    let body = '';
    const res = await this.#tokens().withAuth(async (token) => {
      const r = await reachable(url, () =>
        fetchBounded(
          url,
          {
            method: init.method,
            headers: { accept: 'application/json', ...init.headers, authorization: `Bearer ${token}` },
            ...(init.body !== undefined ? { body: init.body as BodyInit } : {}),
            redirect: 'error',
          },
          { read: 'text', service: 'SharePoint', timeoutMs: UPLOAD_TIMEOUT_MS, fetchImpl: this.#fetchImpl },
        ),
      );
      body = r.body;
      return r.res;
    });
    return { status: res.status, body };
  }

  /**
   * The delegated scopes (`scp`) of the SharePoint token, for an error that
   * names what a refused write needed; `undefined` when the token is not a
   * JWT carrying them. Captures a token if none is held.
   */
  async grantedScopes(): Promise<string | undefined> {
    this.#requireConfigured();
    if (this.#fileCaptureHost === '') {
      const { captureHostFor } = await import('./sharepoint-auth.js');
      const known = this.#knownHosts();
      if (known.length > 0) this.#fileCaptureHost = captureHostFor(known[0]);
    }
    const token = await this.#tokens().getAccessToken();
    try {
      const claims = JSON.parse(Buffer.from(token.split('.')[1] ?? '', 'base64url').toString('utf8')) as { scp?: unknown };
      return typeof claims.scp === 'string' && claims.scp !== '' ? claims.scp : undefined;
    } catch {
      return undefined;
    }
  }

  #requireConfigured(): void {
    if (this.#configError) throw this.#configError;
  }

  /**
   * Where to capture the token from: the hosts the bridge has already granted
   * (any of them yields a token every host accepts), or this file's OneDrive
   * host when none has been. Declaring a new host when a granted one would do
   * only widens the bridge scope, which the extension refuses until approved.
   */
  #captureHosts(): string[] {
    const known = this.#knownHosts();
    return known.length > 0 ? known : [this.#fileCaptureHost];
  }

  /** The one `TokenManager`, created on first use. */
  #tokens(): TokenManager {
    // Captured on first use, re-captured on a 401 (no refresh grant), expiring
    // at the JWT's `exp`. The cache view swallows-and-reports its own write
    // failures (see `sharepoint-token-cache.ts`).
    this.#manager ??= createCapturedTokenManager({
      capture: () => this.#capture(this.#captureHosts()),
      persistence: this.#cache?.shared() ?? null,
    });
    return this.#manager;
  }

  /**
   * The authed driveItem GET, with chatsvc's discipline: `behavioroverride:
   * redirectAs404` so a failure is a status rather than a sign-in redirect, and
   * `redirect: 'error'` so a redirect never carries the bearer somewhere unvetted.
   * `TokenManager.withAuth` supplies the token and, on a 401, re-captures once
   * and replays once — so a 401 that reaches here is the second one.
   */
  async #getDriveItem(url: string): Promise<DriveItemMeta> {
    let body = '';
    const res = await this.#tokens().withAuth(async (token) => {
      const r = await reachable(url, () =>
        fetchBounded(
          url,
          {
            method: 'GET',
            headers: {
              authorization: `Bearer ${token}`,
              accept: 'application/json',
              behavioroverride: 'redirectAs404',
            },
            redirect: 'error',
          },
          { read: 'text', service: 'SharePoint', timeoutMs: REQUEST_TIMEOUT_MS, fetchImpl: this.#fetchImpl },
        ),
      );
      body = r.body;
      return r.res;
    });

    const status = res.status;
    if (status === 403) {
      // mcp-utils' `kind` vocabulary has no 'forbidden'; the 403 is carried by
      // `status`, which the attachment tool reads to degrade to metadata + link.
      // The token is good on every host of the tenant, so a 403 is the file's
      // own permissions (verified live 2026-11-09).
      throw new McpToolError('SharePoint refused access to the file (403).', {
        status,
        kind: 'http',
        hint: 'Your account cannot open this file. Ask whoever shared it to give you access, then retry.',
      });
    }
    if (status === 404) {
      throw new McpToolError('SharePoint has no such file (404).', {
        status,
        kind: 'http',
        hint: 'The file may have moved or been deleted; open it with its link to check.',
      });
    }
    return this.#parseJson<DriveItemMeta>(status, body);
  }

  /**
   * Fetch the pre-signed download link with NO Authorization header. It 302s to
   * a CDN/blob host, which is safe to follow precisely because no bearer is
   * attached; the read is bounded to `maxBytes`. https only.
   */
  async #fetchContent(downloadUrl: string, maxBytes: number): Promise<{ mimeType: string; data: Buffer; size: number }> {
    let target: URL;
    try {
      target = new URL(downloadUrl);
    } catch {
      throw new McpToolError('SharePoint returned a download link that is not a URL.', { kind: 'http' });
    }
    if (target.protocol !== 'https:') {
      throw new McpToolError(`Refusing to fetch a download link over ${target.protocol}.`, {
        kind: 'http',
        hint: 'SharePoint download links are expected to be https.',
      });
    }

    const r = await reachable(target.toString(), () =>
      fetchBounded(
        target.toString(),
        { method: 'GET', headers: { accept: '*/*' }, redirect: 'follow' },
        { read: 'bytes', maxBytes, service: 'SharePoint', timeoutMs: REQUEST_TIMEOUT_MS, fetchImpl: this.#fetchImpl },
      ),
    );
    this.#checkStatus(r.status);
    const mimeType = (r.headers.get('content-type') ?? 'application/octet-stream').split(';')[0].trim();
    const data = Buffer.from(r.body);
    return { mimeType, data, size: data.length };
  }

  /**
   * How the Teams web client itself downloads a shared file (captured from its
   * Download menu item, 2026-12-04): a hidden-iframe form POST to
   * `<site>/_layouts/15/download.aspx?UniqueId=<item guid>&Translate=false&ApiVersion=2.0`
   * whose only field is `access_token` — the same SharePoint bearer this client
   * captures — and the browser streams the response into its download manager.
   * The bearer path here is the equivalent (driveItem → pre-signed
   * `@content.downloadUrl`), with the size known BEFORE any byte is fetched;
   * what this adds, as Teams does, is streaming a large file to disk rather
   * than holding it in memory.
   *
   * Stream the pre-signed download link (no Authorization header, as
   * {@link #fetchContent}) straight to a fresh temp file, never holding the
   * file in memory, aborting past `limit` bytes. The caller owns the file.
   */
  async #streamToDisk(downloadUrl: string, limit: number): Promise<DownloadedToDisk> {
    let target: URL;
    try {
      target = new URL(downloadUrl);
    } catch {
      throw new McpToolError('SharePoint returned a download link that is not a URL.', { kind: 'http' });
    }
    if (target.protocol !== 'https:') {
      throw new McpToolError(`Refusing to fetch a download link over ${target.protocol}.`, {
        kind: 'http',
        hint: 'SharePoint download links are expected to be https.',
      });
    }
    const r = await reachable(target.toString(), () =>
      this.#fetchImpl(target.toString(), {
        method: 'GET',
        headers: { accept: '*/*' },
        redirect: 'follow',
        signal: AbortSignal.timeout(STREAM_TIMEOUT_MS),
      }),
    );
    this.#checkStatus(r.status);
    if (r.body === null) {
      throw new McpToolError('SharePoint returned an empty download.', { kind: 'http' });
    }
    const mimeType = (r.headers.get('content-type') ?? 'application/octet-stream').split(';')[0].trim();
    const dir = await mkdtemp(join(tmpdir(), 'teams-mcp-dl-'));
    const path = join(dir, 'download.bin');
    let size = 0;
    const cap = new Transform({
      transform: (chunk: Buffer, _enc, done) => {
        size += chunk.length;
        if (size > limit) done(this.#tooLargeError(size, limit));
        else done(null, chunk);
      },
    });
    try {
      await pipeline(Readable.fromWeb(r.body as import('node:stream/web').ReadableStream), cap, createWriteStream(path, { flags: 'wx', mode: 0o600 }));
    } catch (err) {
      await rm(dir, { recursive: true, force: true }).catch(() => {});
      throw describeTransportFailure(err, target.toString(), 'SharePoint') ?? err;
    }
    return { mimeType, path, size };
  }

  #parseJson<T>(status: number, body: string): T {
    this.#checkStatus(status);
    try {
      return JSON.parse(body) as T;
    } catch {
      // Never echo the body: it may be the file's metadata or an error page.
      throw new McpToolError('SharePoint returned a response that is not JSON.', { status, kind: 'http' });
    }
  }

  /** Map a non-2xx to an `McpToolError` carrying its status. The body is never included. */
  #checkStatus(status: number): void {
    if (status >= 200 && status < 300) return;
    if (status === 401) {
      throw new McpToolError('SharePoint rejected the access token (401) even after a fresh capture.', {
        status,
        kind: 'credential_rejected',
        hint: 'Reload your signed-in Teams tab to mint a fresh SharePoint token, and retry while it loads.',
      });
    }
    if (status === 429) {
      throw new McpToolError('SharePoint is rate-limiting requests (429).', {
        status,
        kind: 'http',
        hint: 'Wait a minute before retrying.',
      });
    }
    throw new McpToolError(`SharePoint returned HTTP ${status}.`, {
      status,
      kind: 'http',
      ...(status >= 500 ? { hint: 'A SharePoint-side failure; retry shortly.' } : {}),
    });
  }
}
