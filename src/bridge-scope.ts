/**
 * The ONE scope every browser-bridge capture of this server declares.
 *
 * The server captures three tokens through the ContextMint Bridge — the chat
 * service's (`auth-fetchproxy.ts`), Substrate search's (`substrate-auth.ts`) and
 * a SharePoint host's (`sharepoint-auth.ts`) — all under one identity. The
 * bridge keys its trust record on that identity and:
 *
 *   - forces a fresh pair whenever a hello's DOMAIN SET differs from the
 *     approved one (`sameDomainSet` in contextmint-bridge's `background/hello.ts`);
 *   - offers a "grant" whenever the declared CAPTURE HEADERS exceed the approved
 *     ones, and approving it REPLACES the stored list with the declared one.
 *
 * So captures that each declared only their own host thrashed the record: a
 * chat-service capture after a search re-paired, and so on — a pair prompt or a
 * grant prompt on nearly every use. Every capture therefore declares the same
 * domains and the same capture-header list, and captures only the one header it
 * needs.
 *
 * The SharePoint capture host is concrete and per-tenant (the capture layer
 * rejects a wildcard host), so it cannot be known up front. Each one is
 * remembered in `bridge-scope.json` beside the SharePoint token cache once a
 * capture of it SUCCEEDS — i.e. once the user has granted it — and every later
 * hello declares it. A host is never remembered before that: a capture the
 * user has not approved would otherwise grow every later hello and keep
 * offering the same grant.
 */
import { dirname, join } from 'node:path';
import { parseBoolEnv } from '@chrischall/mcp-utils';
import type { Capability } from '@chrischall/mcp-utils/fetchproxy';
import { createFileStatePersistence } from '@chrischall/mcp-utils/session';
import { sharePointTokenCachePath } from './sharepoint-token-cache.js';
import { reportCacheWriteFailure } from './token-cache.js';

/** One header capture, as the bridge hello declares it. */
export interface CaptureDecl {
  host: string;
  path: string;
  headerName: string;
}

/**
 * The inner-verb capabilities EVERY hello of this server declares, as one set.
 *
 * The same thrash the capture-header list causes (see the module note) a
 * differing CAPABILITY set causes too: the bridge offers a grant whenever a
 * hello's declared capabilities exceed the approved ones, and approving it
 * replaces the stored set. The three captures need only `capture_request_header`
 * (beside the `fetch` base verb every fetchproxy transport carries); the
 * SharePoint shared-file download needs `download` (`chrome.downloads`, the
 * browser's own cookies — no token capture, so an idle tab's cached token no
 * longer starves the fetch). If the captures declared the smaller set and the
 * download the larger, every switch between them would re-offer the grant. So
 * all four declare this one set, and `withBridgeScope` pins it on every hello —
 * the download grant is approved once and never re-offered.
 */
export const BRIDGE_CAPABILITIES: readonly Capability[] = ['fetch', 'capture_request_header', 'download'];

/**
 * The chat-service capture: any chat-service call on the New Teams host. An
 * idle tab may make none — opening a chat is what makes the worker issue one.
 */
export const CAPTURE_DECL = {
  host: 'teams.cloud.microsoft',
  path: '/api/chatsvc/*',
  headerName: 'authorization',
} as const;

/** The search capture: a search-service call the Teams tab makes. */
export const SUBSTRATE_CAPTURE_DECL = {
  host: 'substrate.office.com',
  path: '/searchservice/*',
  headerName: 'authorization',
} as const;

/**
 * The meeting-recap capture: a Meeting Collab Platform Service call
 * (`/api/mcps/*`) the Teams tab makes when a meeting's Recap tab opens. Same
 * host as the chat service, so no new trust domain — only a new header capture.
 */
export const RECAP_CAPTURE_DECL = {
  host: 'teams.cloud.microsoft',
  path: '/api/mcps/*',
  headerName: 'authorization',
} as const;

/**
 * The SharePoint family domain. The bridge accepts any `*.sharepoint.com` host
 * under it — for both `domains` (the trust record) and `tabDomains` (which tabs
 * a capture may read), where a concrete per-tenant host is not allowed because
 * every tabDomain must be one of the declared `domains`.
 */
export const SHAREPOINT_DOMAIN = 'sharepoint.com';

/**
 * Every domain the server captures from. {@link SHAREPOINT_DOMAIN} is the family
 * domain: the bridge accepts any `*.sharepoint.com` host under it.
 */
export const BRIDGE_TRUST_DOMAINS = [CAPTURE_DECL.host, SHAREPOINT_DOMAIN, SUBSTRATE_CAPTURE_DECL.host] as const;

/**
 * True for a concrete SharePoint tenant host (`{label}.sharepoint.com`), such
 * as `contoso-my.sharepoint.com` or `contoso.sharepoint.com`. Rejects a bare
 * `sharepoint.com`, a suffix spoof (`sharepoint.com.evil.com`), and any
 * non-SharePoint host. Host is lowercased before matching.
 */
export function isSharePointHost(host: string): boolean {
  return /^[a-z0-9][a-z0-9-]*\.sharepoint\.com$/.test(host.toLowerCase());
}

/** The capture of a SharePoint token off any browser request to `host`. */
export function sharePointCaptureDecl(host: string): CaptureDecl {
  return { host: host.toLowerCase(), path: '/*', headerName: 'authorization' };
}

/**
 * The capture headers every hello declares: the chat-service, search and
 * recap captures, then one per granted SharePoint host (deduplicated, sorted, and only
 * concrete SharePoint hosts), so the list is the same whichever capture runs.
 */
export function bridgeCaptureDecls(sharePointHosts: Iterable<string>): CaptureDecl[] {
  const hosts = [...new Set([...sharePointHosts].map((h) => h.toLowerCase()).filter(isSharePointHost))].sort();
  return [{ ...CAPTURE_DECL }, { ...SUBSTRATE_CAPTURE_DECL }, { ...RECAP_CAPTURE_DECL }, ...hosts.map(sharePointCaptureDecl)];
}

/** Where the remembered SharePoint hosts are kept: beside the SharePoint token cache. */
export function bridgeScopePath(env: NodeJS.ProcessEnv = process.env): string {
  return join(dirname(sharePointTokenCachePath(env)), 'bridge-scope.json');
}

interface StoredScope {
  sharePointHosts: string[];
}

function validateScope(raw: unknown): StoredScope | null {
  if (raw === null || typeof raw !== 'object' || Array.isArray(raw)) return null;
  const hosts = (raw as { sharePointHosts?: unknown }).sharePointHosts;
  if (!Array.isArray(hosts)) return null;
  return { sharePointHosts: hosts.filter((h): h is string => typeof h === 'string' && isSharePointHost(h)) };
}

function scopeFile(env: NodeJS.ProcessEnv) {
  return createFileStatePersistence<StoredScope>({ filePath: bridgeScopePath(env), validate: validateScope });
}

/** The SharePoint hosts a capture has succeeded for; empty when none, or the file is unusable. */
export function knownSharePointHosts(env: NodeJS.ProcessEnv = process.env): string[] {
  try {
    return scopeFile(env).load()?.sharePointHosts.map((h) => h.toLowerCase()) ?? [];
  } catch {
    return [];
  }
}

/**
 * Remember `host` once a capture of it has succeeded. Off with
 * `TEAMS_TOKEN_CACHE=false` (nothing of this server's is written to disk then);
 * a failed write is reported, never thrown — it costs at most one more grant
 * prompt.
 */
export function rememberSharePointHost(host: string, env: NodeJS.ProcessEnv = process.env): void {
  if (!isSharePointHost(host)) return;
  if (!parseBoolEnv('TEAMS_TOKEN_CACHE', { env, default: true })) return;
  const known = knownSharePointHosts(env);
  const h = host.toLowerCase();
  if (known.includes(h)) return;
  try {
    scopeFile(env).save({ sharePointHosts: [...known, h].sort() });
  } catch (err) {
    reportCacheWriteFailure(err);
  }
}

/**
 * The hello options of a capture transport, widened to the one scope: the
 * domains and capture headers mcp-utils derived from the single capture are
 * replaced with {@link BRIDGE_TRUST_DOMAINS} and {@link bridgeCaptureDecls}
 * (plus `extraSharePointHosts`, the hosts a SharePoint capture is about to try),
 * and the capability set with {@link BRIDGE_CAPABILITIES}. The verb set is the
 * same on every hello — the captures use `capture_request_header`, the
 * shared-file download uses `download`, and all declare both so neither
 * re-offers the other's grant.
 */
export function withBridgeScope<T extends object>(
  opts: T,
  env: NodeJS.ProcessEnv,
  extraSharePointHosts: readonly string[] = [],
): T & { domains: string[]; tabDomains: string[]; captureHeaders: CaptureDecl[]; capabilities: Capability[] } {
  const hosts = [...knownSharePointHosts(env), ...extraSharePointHosts];
  return {
    ...opts,
    domains: [...BRIDGE_TRUST_DOMAINS],
    // The Teams tab is where the chat-service, search and recap captures read
    // their requests. A SharePoint capture also reads requests the Teams tab
    // makes — but an idle tab's cached token means it makes none, so the capture
    // starves. Allowing a SharePoint tab here too lets the capture ALSO snapshot
    // an authenticated request a SharePoint tab makes — i.e. the user opening
    // the file once — turning that documented fallback into a reliable one. It
    // is the FAMILY domain `sharepoint.com` (every tabDomain must be one of the
    // declared `domains`, which rules out a concrete per-tenant host), and it
    // matches any `*.sharepoint.com` tab. tabDomains is a tab-matching hint, not
    // the trust record (that is `domains`), so this never re-pairs. The
    // `download` verb is browser-wide (`chrome.downloads`), gated by `domains`,
    // and needs no tab.
    tabDomains: [CAPTURE_DECL.host, SHAREPOINT_DOMAIN],
    captureHeaders: bridgeCaptureDecls(hosts),
    capabilities: [...BRIDGE_CAPABILITIES],
  };
}
