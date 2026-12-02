/**
 * What a token capture tells the person waiting on it — while it waits, and
 * when it fails. Bridge-free, so tools and clients can import it without
 * loading the optional `@fetchproxy/server` peer.
 *
 * THE TIMING RULE every message here is built around (diagnosed live
 * 2026-12-02): a capture resolves on the NEXT matching request the Teams page
 * makes WHILE the capture is waiting (`capture_request_header` is a one-shot
 * `webRequest` listener; it has no "recently seen" mode). Clicking into a chat
 * before the tool call starts never counts. The old guidance — "click into any
 * chat, then retry" — had the order backwards, so an agent that followed it
 * (it cannot act during its own tool call) timed out on every retry. Every
 * hint now says the action has to happen within the window AFTER the call
 * starts, and names the window's length.
 *
 * While a capture waits, {@link captureWithFeedback} sends MCP progress
 * notifications ("click into any chat now (25s left)") to a caller that asked
 * for progress, so a client that shows them gives the human the chance to act
 * in time, and fires an optional nudge (a local install opens a Teams tab,
 * whose page load makes the request — `teamsTabNudger` in `browser-open.ts`).
 *
 * A failure is classified into a stable code (the step that failed) and
 * remembered per token, for `teams_token_status`.
 */
import { McpToolError, reportProgress } from '@chrischall/mcp-utils';

/** The tokens this server captures. */
export type TokenKind = 'chat_service' | 'substrate' | 'sharepoint' | 'recap';

/**
 * Which step of a capture failed:
 * - `bridge_not_approved` — the ContextMint Bridge has not approved this server (or its scope) yet;
 * - `bridge_unreachable` — no browser with the bridge extension is connected;
 * - `no_tab` — the bridge said no Teams tab is open;
 * - `no_request_seen` — the window closed with no matching request. The capture
 *   verb listens browser-wide, so the bridge cannot tell an idle tab from no tab;
 * - `token_rejected` — a freshly captured token was still refused (401);
 * - `capture_failed` — anything else (a header too short to be a token, …).
 */
export type CaptureCode =
  | 'bridge_not_approved'
  | 'bridge_unreachable'
  | 'no_tab'
  | 'no_request_seen'
  | 'token_rejected'
  | 'capture_failed';

/** The stable error code a caller can match on: `token_<step>`. */
export function captureErrorCode(code: CaptureCode): string {
  return `token_${code}`;
}

/** What each token is called, and what makes the page send the request it is read from. */
const TOKENS: Readonly<Record<TokenKind, { name: string; request: string; action: string; now: string }>> = {
  chat_service: {
    name: 'Teams access token',
    request: 'chat-service',
    now: 'click into any chat now',
    action: 'click into any chat in your signed-in Teams tab (teams.cloud.microsoft)',
  },
  substrate: {
    name: 'Substrate search token',
    request: 'search',
    now: 'run any search in its search box now',
    action: 'type anything into the search box at the top of your signed-in Teams tab and press Enter',
  },
  sharepoint: {
    name: 'SharePoint token',
    request: 'SharePoint',
    now: 'open the file or reload the tab now',
    action: 'open the file in your signed-in browser (or reload your Teams tab)',
  },
  recap: {
    name: 'meeting-recap token',
    request: 'meeting-recap',
    now: "open a meeting chat's Recap tab now",
    action: 'open any meeting chat in your signed-in Teams tab and click its Recap tab',
  },
};

/** The action that makes the page send `token`'s request (for progress text and status output). */
export function tokenAction(token: TokenKind): string {
  return TOKENS[token].action;
}

const seconds = (ms: number): number => Math.max(1, Math.round(ms / 1000));

/**
 * The one correctly-ordered instruction: retry, and act within the window
 * after the call starts. Every capture's guidance and every hint uses it.
 */
export function whileWaitingGuidance(token: TokenKind, windowMs: number): string {
  return (
    `Retry, and within ${seconds(windowMs)} seconds of starting it ${TOKENS[token].action} — the token is read ` +
    'off the NEXT request the page makes while the call is waiting, so anything done before the call starts ' +
    'does not count.'
  );
}

/** A failed capture, with the step that failed and how long it waited. The message is the capture's own. */
export class TokenCaptureError extends Error {
  readonly token: TokenKind;
  readonly code: CaptureCode;
  readonly waitedMs: number;
  readonly windowMs: number;
  /** When the token this capture was replacing expired (epoch ms), if one was held. */
  readonly previousExpiresAt?: number;

  constructor(
    message: string,
    opts: { token: TokenKind; code: CaptureCode; waitedMs: number; windowMs: number; previousExpiresAt?: number; cause?: unknown },
  ) {
    super(message, opts.cause !== undefined ? { cause: opts.cause } : undefined);
    this.name = 'TokenCaptureError';
    this.token = opts.token;
    this.code = opts.code;
    this.waitedMs = opts.waitedMs;
    this.windowMs = opts.windowMs;
    if (opts.previousExpiresAt !== undefined) this.previousExpiresAt = opts.previousExpiresAt;
  }
}

/** The step a capture failure came from, read off its type and text (see {@link CaptureCode}). */
export function classifyCaptureFailure(err: unknown): CaptureCode {
  if (err instanceof TokenCaptureError) return err.code;
  if (err instanceof McpToolError && err.kind === 'credential_rejected') return 'token_rejected';
  const message = err instanceof Error ? err.message : String(err);
  if (/pair code|pairing required|pair-required|not granted|not in declared|awaiting[ -]approval|not yet allowed/i.test(message)) {
    return 'bridge_not_approved';
  }
  if (/no extension|extension offline|bridge[_ ]down|session[_ ]not[_ ]ready|ECONNREFUSED|not connected/i.test(message)) {
    return 'bridge_unreachable';
  }
  if (/\bno tab\b/i.test(message)) return 'no_tab';
  if (/timed? ?out|timeout|nothing matched|window closed/i.test(message)) return 'no_request_seen';
  return 'capture_failed';
}

/** The last capture of each token, for `teams_token_status`. Process memory only. */
export interface CaptureOutcome {
  /** Epoch ms the capture ended. */
  at: number;
  ok: boolean;
  waitedMs: number;
  windowMs: number;
  code?: CaptureCode;
}

const outcomes = new Map<TokenKind, CaptureOutcome>();

export function lastCaptureOutcome(token: TokenKind): CaptureOutcome | undefined {
  return outcomes.get(token);
}

/** Forget every recorded outcome (tests). */
export function resetCaptureOutcomes(): void {
  outcomes.clear();
}

export interface CaptureWithFeedbackOptions {
  token: TokenKind;
  windowMs: number;
  /** The capture itself (`captureBearerHeader` through the bridge, or a test fake). */
  capture: () => Promise<string>;
  /** Called once as the wait starts, not awaited for the result; a failure is ignored (`teamsTabNudger` in `browser-open.ts`). */
  nudge?: () => unknown;
  /** When the token being replaced expired, for the error. */
  previousExpiresAt?: number;
  /** Progress sink; default mcp-utils' ambient `reportProgress` (a no-op unless the caller sent a progressToken). */
  progress?: (progress: number, total?: number, message?: string) => Promise<void>;
  /** How often progress is reported while waiting (default 5 s). */
  intervalMs?: number;
}

/**
 * Run a capture with feedback: progress at once and every `intervalMs` until it
 * settles ("click into any chat now (25s left)"), the nudge fired once, the
 * outcome recorded. A plain failure is rethrown as a {@link TokenCaptureError}
 * with the SAME message (callers still match "could not capture …") plus the
 * step, the time waited and the previous expiry; an `McpToolError` (already
 * actionable: a disabled bridge, a refused scope) passes through as is.
 */
export async function captureWithFeedback(opts: CaptureWithFeedbackOptions): Promise<string> {
  const { token, windowMs } = opts;
  const progress = opts.progress ?? reportProgress;
  const intervalMs = opts.intervalMs ?? 5_000;
  const started = Date.now();
  const total = seconds(windowMs);

  const tell = (): void => {
    const elapsed = Math.min(total, Math.floor((Date.now() - started) / 1000));
    const left = Math.max(0, total - elapsed);
    const text = `Waiting for the Teams tab: ${TOKENS[token].now} (${left}s left).`;
    void progress(elapsed, total, text).catch(() => {});
  };
  tell();
  const timer = setInterval(tell, intervalMs);
  timer.unref?.();

  if (opts.nudge !== undefined) {
    try {
      void Promise.resolve(opts.nudge()).catch(() => {});
    } catch {
      // A nudge is a courtesy; the capture is what matters.
    }
  }

  try {
    const value = await opts.capture();
    outcomes.set(token, { at: Date.now(), ok: true, waitedMs: Date.now() - started, windowMs });
    return value;
  } catch (err) {
    const waitedMs = Date.now() - started;
    const code = classifyCaptureFailure(err);
    outcomes.set(token, { at: Date.now(), ok: false, waitedMs, windowMs, code });
    if (err instanceof McpToolError || err instanceof TokenCaptureError) throw err;
    throw new TokenCaptureError(err instanceof Error ? err.message : String(err), {
      token,
      code,
      waitedMs,
      windowMs,
      ...(opts.previousExpiresAt !== undefined && opts.previousExpiresAt > 0 ? { previousExpiresAt: opts.previousExpiresAt } : {}),
      cause: err,
    });
  } finally {
    clearInterval(timer);
  }
}

/** The bridge's own words from a `captureBearerHeader` message, without the guidance that follows them. */
function bridgeDetail(message: string): string {
  const m = /from the browser \((.*)\)\.(?:\s|$)/s.exec(message);
  return (m?.[1] ?? message).trim();
}

/** The default window, for a plain error that carries none (`capture-window.ts`'s default). */
const DEFAULT_WINDOW_MS = 30_000;

/** Which token a plain capture error is about, from its text; `chat_service` when it does not say. */
function tokenOf(err: unknown): TokenKind {
  if (err instanceof TokenCaptureError) return err.token;
  const message = err instanceof Error ? err.message : String(err);
  if (/substrate/i.test(message)) return 'substrate';
  if (/sharepoint/i.test(message)) return 'sharepoint';
  if (/recap/i.test(message)) return 'recap';
  return 'chat_service';
}

/**
 * A capture failure as the actionable error a tool returns: which step failed,
 * how long it waited, the stable error code (`token_<step>`), and as the hint
 * the single next thing to do. `action` completes "Could not get a Teams
 * access token to …".
 */
export function captureFailure(err: unknown, action: string, tokenHint?: TokenKind): McpToolError {
  const token = err instanceof TokenCaptureError ? err.token : (tokenHint ?? tokenOf(err));
  const t = TOKENS[token];
  const code = classifyCaptureFailure(err);
  const windowMs = err instanceof TokenCaptureError ? err.windowMs : DEFAULT_WINDOW_MS;
  const waited = err instanceof TokenCaptureError ? `waited ${seconds(err.waitedMs)} s` : `waited up to ${seconds(windowMs)} s`;
  const message = err instanceof Error ? err.message : String(err);
  const detail = bridgeDetail(message);
  const expired =
    err instanceof TokenCaptureError && err.previousExpiresAt !== undefined
      ? ` The previous token expired at ${new Date(err.previousExpiresAt).toISOString()}.`
      : '';
  const wait = whileWaitingGuidance(token, windowMs);
  const prime =
    token === 'chat_service' || token === 'substrate'
      ? ` Or run teams_token_status with wait: true${token === 'substrate' ? ' and token: "substrate"' : ''} (it waits up to 120 s), and act once it starts.`
      : '';

  const steps: Record<CaptureCode, { what: string; hint: string }> = {
    bridge_not_approved: {
      what: 'the ContextMint Bridge has not approved this server (or this capture) yet',
      hint: 'Approve microsoft-teams-mcp in the ContextMint Bridge extension popup, then retry.',
    },
    bridge_unreachable: {
      what: 'no browser with the ContextMint Bridge extension is connected',
      hint: 'Open the browser that has the ContextMint Bridge extension (signed in to Teams) and check the extension is connected, then retry.',
    },
    no_tab: {
      what: 'the bridge found no signed-in Teams tab',
      hint: `Open teams.cloud.microsoft in the browser with the ContextMint Bridge and sign in. Then: ${wait}`,
    },
    no_request_seen: {
      what: `${waited} and the Teams tab made no ${t.request} request in that time (the bridge cannot tell an idle tab from a missing one)`,
      hint: wait + prime,
    },
    token_rejected: {
      what: `a freshly captured ${t.name} was still refused`,
      hint: `Reload the Teams tab and sign in again if it asks. Then: ${wait}`,
    },
    capture_failed: {
      what: `the capture failed (${detail})`,
      hint: wait,
    },
  };
  const step = steps[code];
  const detailNote = code === 'capture_failed' ? '' : ` Bridge said: ${detail}.`;
  return new McpToolError(
    `Could not get a ${t.name} to ${action}: ${step.what}.${expired}${detailNote} (error code: ${captureErrorCode(code)})`,
    {
      hint: step.hint,
      ...(code === 'token_rejected' ? { kind: 'credential_rejected' as const } : {}),
      cause: err,
    },
  );
}

/**
 * A token counts as held only with more than this left: inside it, the next
 * call re-captures anyway (mcp-utils' `TOKEN_REFRESH_SKEW_MS`, 5 minutes).
 */
const HELD_MARGIN_MS = 5 * 60 * 1000;

/** What `teams_token_status` reports for one token — never the token itself. */
export interface TokenStatus {
  /** Where tokens come from: "browser capture" or "TEAMS_ACCESS_TOKEN". */
  source: string;
  /** A usable token is held now (more than 5 minutes left), so the next call needs no capture. */
  held: boolean;
  /** Where the held token is: this process's memory, the disk cache of an earlier run, or the env var. */
  from: 'memory' | 'disk cache' | 'TEAMS_ACCESS_TOKEN' | null;
  expires_at: string | null;
  minutes_remaining: number | null;
  /** When the last known token expired, if none is held. */
  expired_at: string | null;
  /** The last capture this process ran, if any. */
  last_capture: {
    at: string;
    ok: boolean;
    waited_seconds: number;
    window_seconds: number;
    code?: string;
  } | null;
}

/**
 * Build a {@link TokenStatus} from what the client knows without capturing: the
 * in-memory expiry, the disk cache's, or a directly supplied token's.
 */
export function tokenStatusOf(
  token: TokenKind,
  opts: { source: string; memoryExpiresAt: number | null; storedExpiresAt: number | null; direct?: boolean; now?: number },
): TokenStatus {
  const now = opts.now ?? Date.now();
  const candidates: { at: number; from: TokenStatus['from'] }[] = [];
  if (opts.memoryExpiresAt !== null) candidates.push({ at: opts.memoryExpiresAt, from: opts.direct ? 'TEAMS_ACCESS_TOKEN' : 'memory' });
  if (opts.storedExpiresAt !== null) candidates.push({ at: opts.storedExpiresAt, from: 'disk cache' });
  const best = candidates.sort((a, b) => b.at - a.at)[0];
  const held = best !== undefined && best.at - now > HELD_MARGIN_MS;
  const last = outcomes.get(token);
  return {
    source: opts.source,
    held,
    from: held ? best.from : null,
    expires_at: held ? new Date(best.at).toISOString() : null,
    minutes_remaining: held ? Math.round((best.at - now) / 60_000) : null,
    expired_at: !held && best !== undefined ? new Date(best.at).toISOString() : null,
    last_capture:
      last === undefined
        ? null
        : {
            at: new Date(last.at).toISOString(),
            ok: last.ok,
            waited_seconds: Math.round(last.waitedMs / 1000),
            window_seconds: Math.round(last.windowMs / 1000),
            ...(last.code !== undefined ? { code: captureErrorCode(last.code) } : {}),
          },
  };
}
