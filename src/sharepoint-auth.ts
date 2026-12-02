/**
 * Bootstrap-only fetchproxy auth for SharePoint shared-file download.
 *
 * This module holds TWO ways to get a shared file's bytes. The PRIMARY one is
 * `downloadSharePointFileViaBrowser`: the bridge's `download` verb
 * (`chrome.downloads`, the browser's own cookies and TLS) fetches the file with
 * no token at all, so an idle Teams tab's cached token can never starve it. The
 * token-capture path below is the FALLBACK (and the only path on a hosted
 * install, where the bridge has no browser to download through): the rest of
 * this comment documents it.
 *
 * A shared file in a Teams chat lives in SharePoint, not the Teams AMS object
 * store that holds inline images, so downloading its contents needs a
 * SharePoint token — NOT the chat-service token `auth-fetchproxy.ts` captures.
 * The token is captured from the user's OneDrive host
 * (`{tenant}-my.sharepoint.com`): the browser authenticates that host during
 * normal Teams use and its token reads team-site files too, whereas it never
 * issues a capturable request to a tenant-root team-site host. The caller
 * resolves this capture host from the file's host via `captureHostFor` and
 * passes it as `host` here. We snapshot the `Authorization: Bearer …` header off
 * a request to it, then talk to the SharePoint v2.1 shares API with a plain Node
 * `fetch`.
 *
 * Verified live 2026-10-11 against a real Teams tenant:
 *   - the working token has `aud` = the SharePoint/Office 365 resource GUID
 *     (`00000003-0000-0ff1-ce00-000000000000`), not the chat service's — the
 *     chatsvc token returns 401 on SharePoint, and Graph `/shares` returns 403;
 *   - that token authenticates a plain server-side GET of
 *     `/_api/v2.1/shares/u!{base64url(objectUrl)}/driveItem`, whose
 *     `@content.downloadUrl` is a pre-signed link fetched with no auth;
 *   - it is short-lived.
 *
 * Verified live 2026-11-09: one token serves every SharePoint host of the
 * tenant. Tokens captured from `{tenant}-my` and from a separate OneDrive-region
 * host `{tenant}ind-my` each returned 200 on both of those hosts and on the
 * `{tenant}` team-site root. (The 2026-10-11 spike read a 403 on the region host
 * as the token not covering it; it was the file's own permissions.)
 *
 * The capture layer cannot wildcard the host: `validateCaptureHeaderDecls` runs
 * each capture host through `HOSTNAME_RE`, which rejects `*.sharepoint.com`. The
 * capture host is therefore a concrete OneDrive host, resolved from the file's
 * host by `captureHostFor` at download time.
 * The pairing TRUST SCOPE may still be the broad `sharepoint.com` —
 * `hostMatchesAnyDomain` accepts any `*.sharepoint.com` subdomain via
 * `endsWith('.' + domain)` — so one domain covers every tenant SP host without
 * re-pairing per host. That domain is one of the one bridge scope every capture
 * of this server declares (`bridge-scope.ts`); a capture host is added to it,
 * and remembered, once a capture of it succeeds. Since any granted host yields
 * a token every host accepts, later captures read off the granted hosts and
 * never widen the scope.
 *
 * Import this module LAZILY (`await import('./sharepoint-auth.js')`) from the
 * code that needs a token, as `auth-fetchproxy.ts` is, so a server run with
 * `TEAMS_DISABLE_FETCHPROXY` never has to load the bridge to boot.
 */
import { randomUUID } from 'node:crypto';
import { captureBearerHeader, type CaptureTransport } from '@chrischall/mcp-utils/fetchproxy';
import { McpToolError } from '@chrischall/mcp-utils';
import { captureWindowMs } from './capture-window.js';
import { whileWaitingGuidance } from './capture-feedback.js';
import { bridgeScopedTransport, bridgeDownloadTransport, DOWNLOAD_VERB_TIMEOUT_MS, getWsPort } from './auth-fetchproxy.js';
import { BRIDGE_TRUST_DOMAINS, isSharePointHost, rememberSharePointHost, sharePointCaptureDecl } from './bridge-scope.js';
import { PACKAGE_NAME, VERSION } from './version.js';

/** The SharePoint/Office 365 resource the captured token's `aud` must name. */
const SHAREPOINT_RESOURCE_GUID = '00000003-0000-0ff1-ce00-000000000000';

/** What the browser's `chrome.downloads` saved: an absolute local path + metadata. */
export interface BrowserDownloadResult {
  /** Absolute local path the browser saved the file to. On the SAME machine as this server only. */
  path: string;
  /** Saved size in bytes; `0` when the browser could not report it. */
  bytes: number;
  /** Server-reported MIME type, when known. */
  mime?: string;
}

/**
 * Download a shared SharePoint file through the browser's own `chrome.downloads`
 * — real cookies, real TLS fingerprint — and return the local path it saved to.
 *
 * This is the PRIMARY path for a shared file: it needs no token capture, so the
 * cached-token-starves-the-capture failure (an idle Teams tab makes no fresh
 * SharePoint request, so there is nothing to snapshot) cannot happen. The file
 * host is gated by the transport's `domains` (`sharepoint.com`), so any tenant
 * host works without a per-host capture grant. `?download=1` is added so
 * SharePoint returns the file bytes rather than the web viewer's HTML.
 *
 * Only usable where this server shares a disk with the browser (a LOCAL
 * install): the returned path is on the browser's machine. The caller reads it
 * and, on any failure — this being a hosted install, Safari (no
 * `chrome.downloads`), or a denied capability — falls back to the bearer path.
 *
 * Import this module LAZILY, as the capture path is, so a boot with
 * `TEAMS_DISABLE_FETCHPROXY` never loads the optional bridge peer.
 */
export async function downloadSharePointFileViaBrowser(
  objectUrl: string,
  env: NodeJS.ProcessEnv = process.env,
): Promise<BrowserDownloadResult> {
  let target: URL;
  try {
    target = new URL(objectUrl);
  } catch {
    throw new McpToolError('Refusing to download a file whose link is not a URL.', {
      hint: 'Pass a file url exactly as a message listing returned it.',
    });
  }
  const host = target.hostname;
  if (target.protocol !== 'https:' || !isSharePointHost(host)) {
    throw new McpToolError(`Refusing to download a file from ${target.protocol}//${host}.`, {
      hint: 'Only https files on a *.sharepoint.com tenant host are downloaded.',
    });
  }

  return oneAtATime(async () => {
    const transport = bridgeDownloadTransport(env);
    await transport.start();
    try {
      const res = await transport.server.download({
        url: withDownloadQuery(target),
        // A fresh unguessable name under one subdir, so the read-then-delete below
        // never collides and never touches a file this server did not create.
        filename: `microsoft-teams-mcp-tmp/${randomUUID()}`,
        timeoutMs: DOWNLOAD_VERB_TIMEOUT_MS,
      });
      return { path: res.path, bytes: res.bytes, ...(res.mime !== undefined ? { mime: res.mime } : {}) };
    } finally {
      await transport.close().catch(() => {});
    }
  });
}

/** The tail of the browser-download queue (see {@link oneAtATime}). */
let downloadQueue: Promise<unknown> = Promise.resolve();

/**
 * Run browser downloads one at a time in this process. Each opens its own
 * transport on the one bridge port and closes it when done; two at once
 * collided — the first `close()` tore down the port the second was still using
 * ("the MCP process holding the bridge port exited while this request was in
 * flight"), so a parallel fetch of two attachments lost one to the slow token
 * fallback (seen live 2026-11-30). A download takes about a second, so queueing
 * costs little. A failed download releases the queue like a finished one.
 */
function oneAtATime<T>(run: () => Promise<T>): Promise<T> {
  const result = downloadQueue.then(run, run);
  downloadQueue = result.catch(() => {});
  return result;
}

/** Add `download=1` so SharePoint serves the file bytes, not the web viewer HTML. */
function withDownloadQuery(target: URL): string {
  const u = new URL(target.toString());
  u.searchParams.set('download', '1');
  return u.toString();
}

/**
 * The domains the SharePoint capture trusts: the one bridge scope
 * (`bridge-scope.ts`), whose `sharepoint.com` covers every tenant SP host, while
 * each capture decl below stays a concrete hostname (the capture layer
 * rejects a wildcard).
 */
export const SHAREPOINT_TRUST_DOMAINS = [...BRIDGE_TRUST_DOMAINS];

export { isSharePointHost } from './bridge-scope.js';

/**
 * The host to capture a SharePoint token FROM, for a file that lives on
 * `fileHost`.
 *
 * Verified live 2026-10-11: the browser authenticates the user's OneDrive host
 * (`<tenant>-my.sharepoint.com`) during normal Teams use, but never issues a
 * capturable page request to a tenant-root team-site host
 * (`<tenant>.sharepoint.com`) — so capturing from the file's own host times out
 * for a team-site file. The `-my` token, however, downloads team-site files too
 * (it worked cross-host to `transunion.sharepoint.com` in the spike). So:
 *   - a file already on a `*-my` host → capture from that host;
 *   - a file on a `<tenant>.sharepoint.com` root → capture from `<tenant>-my`.
 * The result always satisfies {@link isSharePointHost}. Used only for the
 * first capture, before any host has been granted: after that the client
 * captures off the granted hosts, whose token serves every host.
 */
export function captureHostFor(fileHost: string): string {
  const h = fileHost.toLowerCase();
  if (/-my\.sharepoint\.com$/.test(h)) return h;
  const m = /^([a-z0-9][a-z0-9-]*)\.sharepoint\.com$/.exec(h);
  return m ? `${m[1]}-my.sharepoint.com` : h;
}

/**
 * Capture a SharePoint access token from the user's signed-in Teams tab, off
 * the first request the page makes to any of `hosts`. Returns the bare token
 * (no `Bearer ` prefix).
 *
 * One token serves every SharePoint host of the tenant, so the caller passes
 * the hosts the bridge has already granted (any of them yields a usable
 * token), or the file's own capture host when none has been granted yet. Each
 * must be a concrete SharePoint host — it becomes a capture decl.
 *
 * A host the bridge has not granted is refused by the extension, which queues
 * a scope-update offer in its popup meanwhile. The bridge's own advice for that
 * ("revoke and re-pair") is heavier than the fix, so a capture that failed
 * with a refusal throws an `McpToolError` saying to approve the offer.
 */
export async function captureSharePointTokenViaFetchproxy(
  hosts: string | readonly string[],
  env: NodeJS.ProcessEnv = process.env,
): Promise<string> {
  const list = [...new Set((typeof hosts === 'string' ? [hosts] : [...hosts]).map((h) => h.toLowerCase()))];
  const bad = list.find((h) => !isSharePointHost(h));
  if (list.length === 0 || bad !== undefined) {
    throw new Error(
      `refusing to capture a SharePoint token for ${JSON.stringify(bad ?? '')}: not a ` +
        '*.sharepoint.com host',
    );
  }
  const label = list.join(' or ');

  // One capture attempt. A bridge scope refusal (the host is not yet granted)
  // is turned into a typed, actionable McpToolError here — it will NOT get
  // better on a retry, so the retry wrapper leaves McpToolErrors alone and only
  // re-runs a plain capture failure (an idle-tab timeout).
  const windowMs = captureWindowMs(env);
  const attempt = async (): Promise<string> => {
    let refused = false;
    const scoped = bridgeScopedTransport(env, list);
    try {
      return await captureBearerHeader({
        // Any call the browser makes to one of these hosts. Concrete hosts, never
        // a wildcard — see the module note.
        captures: list.map(sharePointCaptureDecl),
        // The one bridge scope (`bridge-scope.ts`), with these hosts' captures
        // added to the remembered ones so the hello asks for exactly what it is
        // about to read.
        domains: SHAREPOINT_TRUST_DOMAINS,
        // Read per capture, not at import: see `capture-window.ts`.
        windowMs,
        port: getWsPort(),
        serverName: PACKAGE_NAME,
        version: VERSION,
        what: `a SharePoint token for ${label}`,
        // The page load has to happen WHILE the capture waits: see `capture-feedback.ts`.
        guidance:
          whileWaitingGuidance('sharepoint', windowMs) +
          ` That is what makes the page call ${label} with the SharePoint token we capture. On a local ` +
          `install the file is normally downloaded straight through the browser with no token at all.`,
        createTransport: (opts) => noteScopeRefusal(scoped(opts), () => (refused = true)),
      });
    } catch (err) {
      if (!refused) throw err;
      throw new McpToolError(`The ContextMint Bridge has not yet allowed a SharePoint token capture from ${label}.`, {
        hint:
          `Open the ContextMint Bridge extension popup and approve the pending scope update for ${PACKAGE_NAME}, ` +
          `which adds ${label} (no need to remove or re-pair it). Then retry, and reload your Teams tab while it waits.`,
        cause: err,
      });
    }
  };

  // Retry once on a timed-out capture window: the page may simply not have made
  // a SharePoint request inside the first window, and a second often catches
  // one. A scope refusal (a typed McpToolError) is already actionable, and a
  // token-validation failure (too short, or no header at all) would only return
  // the same on a retry — neither is retried.
  let token: string;
  try {
    token = await attempt();
  } catch (err) {
    if (!isRetryableCaptureError(err)) throw err;
    token = await attempt();
  }

  verifySharePointAudience(token, label);
  // Granted and captured: every later hello declares these hosts too.
  for (const h of list) rememberSharePointHost(h, env);
  return token;
}

/**
 * Whether one `aud` value names SharePoint: the resource GUID (bare, or in its
 * v1 form `GUID/host@tenant`), or a url whose host is a concrete
 * `*.sharepoint.com` tenant host. Any other Office service — notably
 * `substrate.office.com`, whose token this server also captures — is not.
 */
function isSharePointAudience(aud: string): boolean {
  if (aud === SHAREPOINT_RESOURCE_GUID || aud.startsWith(`${SHAREPOINT_RESOURCE_GUID}/`)) return true;
  try {
    return isSharePointHost(new URL(aud).hostname);
  } catch {
    return false;
  }
}

/**
 * Reject a captured token whose audience is not SharePoint's, before it is
 * cached and replayed into repeated 401s. The capture snapshots whatever
 * `Authorization` header the browser sent to the host; this guards against
 * snapshotting a wrong-audience token (a different Office service's) by
 * mistake. Lenient only about what it cannot read: a token whose payload will
 * not decode, or whose `aud` is absent, is accepted — a decodable `aud` that
 * {@link isSharePointAudience} does not accept is refused.
 */
function verifySharePointAudience(token: string, label: string): void {
  const parts = token.split('.');
  if (parts.length < 2) return;
  let aud: unknown;
  try {
    aud = (JSON.parse(Buffer.from(parts[1], 'base64url').toString('utf8')) as { aud?: unknown }).aud;
  } catch {
    return;
  }
  const auds = (Array.isArray(aud) ? aud : [aud]).filter((a): a is string => typeof a === 'string' && a !== '');
  if (auds.length === 0) return;
  const ok = auds.some(isSharePointAudience);
  if (!ok) {
    throw new McpToolError(`Captured a token for ${label} whose audience is not SharePoint's.`, {
      kind: 'credential_rejected',
      hint:
        `The browser's last request to ${label} carried a token for a different service. ` +
        whileWaitingGuidance('sharepoint', captureWindowMs()),
    });
  }
}

/**
 * Whether a failed capture attempt is worth one retry: only a bridge/window
 * timeout is. A scope refusal is a typed {@link McpToolError} (actionable as
 * is), and a token-validation failure — the header was too short, or none was
 * captured — would return the same on a retry, so neither qualifies.
 */
function isRetryableCaptureError(err: unknown): boolean {
  if (err instanceof McpToolError) return false;
  return err instanceof Error && !/too short|returned no header/i.test(err.message);
}

/** Call `onRefused` when the bridge refuses a capture for being outside the granted scope. */
function noteScopeRefusal(transport: CaptureTransport, onRefused: () => void): CaptureTransport {
  const server = transport.server;
  const capture = server.captureRequestHeader.bind(server);
  return {
    start: () => transport.start(),
    close: () => transport.close(),
    server: {
      captureRequestHeader: async (...args: Parameters<typeof capture>) => {
        try {
          return await capture(...args);
        } catch (err) {
          // @fetchproxy/server's FetchproxyScopeError, matched by name: this
          // module must not import the optional bridge package for a class.
          if (err instanceof Error && err.name === 'FetchproxyScopeError') onRefused();
          throw err;
        }
      },
    },
  };
}
