/**
 * Bootstrap-only fetchproxy auth for Microsoft Substrate search — the backend
 * the Teams web client's own search box uses (`teams_search_messages`).
 *
 * Substrate does not accept the chat-service token (its audience is
 * `https://ic3.teams.office.com`), so search needs a THIRD token, captured the
 * same way the other two are: we snapshot the `Authorization: Bearer …` header
 * off a request the signed-in Teams tab makes to
 * `substrate.office.com/searchservice/*` — which it does when the user runs a
 * search in Teams' search box — and then talk to Substrate with a plain Node
 * `fetch` (`substrate.ts`). Requests only: nothing here, or anywhere in this
 * MCP, reads a token out of page storage.
 *
 * The capture path is restricted to `/searchservice/*` rather than `/*`: other
 * Substrate APIs the page calls are minted for other scopes, and a token lifted
 * off one of those could fail on the search API in ways that look like a
 * Substrate outage.
 *
 * Verified live 2026-10-12: after a one-time pair approval in the ContextMint
 * Bridge popup (the `substrate.office.com` scope), running any search in the
 * Teams search box during the capture window yielded a token off
 * `/searchservice/*` (an app-GUID audience, ~1.4h lifetime) that
 * `substrate.ts` replayed successfully from Node. Until the pair is approved,
 * the capture fails fast with "pairing required" and search falls back to the
 * scan.
 *
 * Import this module LAZILY (`await import('./substrate-auth.js')`), as
 * `sharepoint-auth.ts` is, so a server run with `TEAMS_DISABLE_FETCHPROXY`
 * never has to load the bridge to boot.
 */
import { captureBearerHeader } from '@chrischall/mcp-utils/fetchproxy';
import { captureWindowMs } from './capture-window.js';
import { whileWaitingGuidance } from './capture-feedback.js';
import { bridgeScopedTransport, getWsPort } from './auth-fetchproxy.js';
import { BRIDGE_TRUST_DOMAINS, SUBSTRATE_CAPTURE_DECL } from './bridge-scope.js';
import { PACKAGE_NAME, VERSION } from './version.js';

/** The one request we capture from: a search-service call the Teams tab makes (see `bridge-scope.ts`). */
export { SUBSTRATE_CAPTURE_DECL } from './bridge-scope.js';

/**
 * The domains this capture trusts: the one bridge scope every capture of this
 * server declares (`bridge-scope.ts`), not `substrate.office.com` alone — a
 * search-only domain set made the bridge re-pair on the next chat capture.
 */
export const SUBSTRATE_TRUST_DOMAINS = [...BRIDGE_TRUST_DOMAINS];

/**
 * Capture a Substrate search token from the user's signed-in Teams tab.
 * Returns the bare token (no `Bearer ` prefix).
 */
export async function captureSubstrateTokenViaFetchproxy(
  env: NodeJS.ProcessEnv = process.env,
  windowMs: number = captureWindowMs(env),
): Promise<string> {
  return captureBearerHeader({
    // Same verb set and, through `bridgeScopedTransport`, the same declared
    // scope as the other two captures; only the header read differs.
    captures: [{ ...SUBSTRATE_CAPTURE_DECL }],
    domains: SUBSTRATE_TRUST_DOMAINS,
    // Read per capture, not at import: see `capture-window.ts`; a deliberate prime passes a longer one.
    windowMs,
    port: getWsPort(),
    serverName: PACKAGE_NAME,
    version: VERSION,
    what: 'a Substrate search token',
    // The search has to happen WHILE the capture waits: see `capture-feedback.ts`.
    guidance:
      whileWaitingGuidance('substrate', windowMs) +
      ' A "not in declared set" error means the ContextMint Bridge pairing does not trust ' +
      'substrate.office.com yet: approve microsoft-teams-mcp in the bridge popup once.',
    createTransport: bridgeScopedTransport(env),
  });
}
