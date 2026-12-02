/**
 * Two local-only browser openers: a shared SharePoint file's link
 * (`browserOpener`, below) and the Teams web app for a token capture
 * (`teamsTabNudger`, at the end of this file).
 *
 * Open a shared SharePoint file's link in the user's browser, so the browser
 * signs in to that SharePoint host.
 *
 * The browser download (`chrome.downloads`, see `sharepoint.ts`) uses the
 * browser's own cookies, so on a SharePoint host the browser has never visited —
 * e.g. a region host such as `{tenant}ind-my` — it gets the sign-in
 * interstitial instead of the file. Loading any page on that host in a tab runs
 * the (normally silent) single sign-on and sets the host's cookies; the next
 * download then works. Verified live 2026-11-30 by opening one such link by
 * hand. The ContextMint Bridge has no verb to open a tab, so this hands the url
 * to the OS instead. The tab is left open.
 *
 * Only for a local install: the caller uses it only after the browser download
 * has proven the browser runs on this machine (it read the file the browser
 * saved). Off with `TEAMS_OPEN_SIGNIN_TAB=false`. It opens in the system default
 * browser, or the one `TEAMS_BROWSER` names (the browser the bridge runs in).
 */
import { execFile } from 'node:child_process';
import { parseBoolEnv } from '@chrischall/mcp-utils';
import { isHostedEnv } from '@chrischall/mcp-utils/export';
import { isSharePointHost } from './bridge-scope.js';

/** Run a program with arguments, no shell; rejects on failure. */
export type RunCommand = (file: string, args: string[]) => Promise<void>;

/** Opens `url` in a browser tab; `true` when the OS accepted it. Never throws. */
export type OpenInBrowser = (url: string) => Promise<boolean>;

const OPEN_TIMEOUT_MS = 10_000;

const runCommand: RunCommand = (file, args) =>
  new Promise((resolve, reject) => {
    execFile(file, args, { timeout: OPEN_TIMEOUT_MS, windowsHide: true }, (err) => (err ? reject(err) : resolve()));
  });

/**
 * The browser to open tabs in: `TEAMS_BROWSER`, trimmed — the one the
 * ContextMint Bridge runs in, when that is not the system default (Edge at
 * work, say). `undefined` when unset or blank: the default browser. `null`
 * when it is unusable — a value starting with `-` would read as an option to
 * `open` or the browser, so it switches the opener off rather than guess.
 */
function browserFrom(env: NodeJS.ProcessEnv): string | undefined | null {
  const raw = env.TEAMS_BROWSER?.trim();
  if (raw === undefined || raw === '') return undefined;
  return raw.startsWith('-') ? null : raw;
}

/**
 * The command that opens a url in a new browser tab on `platform`, or `null`
 * when there is none. With no `browser` it is the system default browser —
 * never a named one, since the bridge may run in any Chromium browser (Chrome,
 * Edge, …). With `browser` (from `TEAMS_BROWSER`) it is that one: an app name
 * on macOS (`open -a`), else the browser's executable, run directly. Every form
 * passes the url as ONE argument with no shell, so nothing in it is interpreted.
 */
function commandFor(platform: NodeJS.Platform | string, url: string, browser?: string): [string, string[]] | null {
  switch (platform) {
    case 'darwin':
      return browser !== undefined ? ['open', ['-a', browser, url]] : ['open', [url]];
    case 'linux':
      return browser !== undefined ? [browser, [url]] : ['xdg-open', [url]];
    case 'win32':
      return browser !== undefined ? [browser, [url]] : ['rundll32', ['url.dll,FileProtocolHandler', url]];
    default:
      return null;
  }
}

/** True for an https url on a concrete `*.sharepoint.com` tenant host. */
function isOpenableSharePointUrl(url: string): boolean {
  try {
    const u = new URL(url);
    return u.protocol === 'https:' && isSharePointHost(u.hostname);
  } catch {
    return false;
  }
}

/**
 * The opener for this machine, or `null` when it is switched off
 * (`TEAMS_OPEN_SIGNIN_TAB=false`) or the platform has no opener. The url comes
 * out of message content, so it is re-checked here: only an https url on a
 * concrete SharePoint tenant host is ever handed to the OS.
 */
export function browserOpener(
  opts: { platform?: NodeJS.Platform | string; run?: RunCommand; env?: NodeJS.ProcessEnv } = {},
): OpenInBrowser | null {
  const env = opts.env ?? process.env;
  if (!parseBoolEnv('TEAMS_OPEN_SIGNIN_TAB', { env, default: true })) return null;
  const browser = browserFrom(env);
  if (browser === null) return null;
  const platform = opts.platform ?? process.platform;
  if (commandFor(platform, 'https://x.sharepoint.com/', browser) === null) return null;
  const run = opts.run ?? runCommand;
  return async (url) => {
    if (!isOpenableSharePointUrl(url)) return false;
    const [file, args] = commandFor(platform, url, browser)!;
    try {
      await run(file, args);
      return true;
    } catch {
      return false;
    }
  };
}

/** The Teams web app: a fresh load of it makes the page call the chat service. */
export const TEAMS_WEB_URL = 'https://teams.cloud.microsoft/';

/** At most one Teams tab is opened per this long, however many captures ask (10 minutes). */
export const NUDGE_COOLDOWN_MS = 10 * 60 * 1000;

/**
 * The nudge for a chat-service token capture on a LOCAL install: open the Teams
 * web app in a new tab as the capture starts waiting. A capture resolves only on
 * a chat-service request the page makes WHILE it waits (`capture-feedback.ts`),
 * and an idle tab makes none — but a page that is loading lists its chats
 * through the chat service at once, inside the window, with no one at the
 * keyboard. Resolves `true` when the OS accepted the url; never throws.
 *
 * `null` (no nudge) when:
 *   - the install is hosted (`isHostedEnv`: `MCP_DATA_DIR` / `MCP_BLOB_BASE_URL`
 *     set) — the browser is not on this machine, and a server must never open
 *     programs on its host;
 *   - `TEAMS_OPEN_TEAMS_TAB=false` (opt-out; default on locally);
 *   - `TEAMS_DISABLE_FETCHPROXY` is set (nothing is ever captured);
 *   - the platform has no opener.
 *
 * Rate-limited to one tab per {@link NUDGE_COOLDOWN_MS}, so a burst of failing
 * captures cannot open a tab each. The url is a constant: nothing from a
 * message or a caller ever reaches the OS here.
 */
export function teamsTabNudger(
  opts: { platform?: NodeJS.Platform | string; run?: RunCommand; env?: NodeJS.ProcessEnv; now?: () => number } = {},
): (() => Promise<boolean>) | null {
  const env = opts.env ?? process.env;
  if (isHostedEnv(env)) return null;
  if (!parseBoolEnv('TEAMS_OPEN_TEAMS_TAB', { env, default: true })) return null;
  if (parseBoolEnv('TEAMS_DISABLE_FETCHPROXY', { env })) return null;
  const browser = browserFrom(env);
  if (browser === null) return null;
  const platform = opts.platform ?? process.platform;
  const command = commandFor(platform, TEAMS_WEB_URL, browser);
  if (command === null) return null;
  const run = opts.run ?? runCommand;
  const now = opts.now ?? Date.now;
  let last: number | undefined;
  return async () => {
    const t = now();
    if (last !== undefined && t - last < NUDGE_COOLDOWN_MS) return false;
    last = t;
    try {
      await run(command[0], command[1]);
      return true;
    } catch {
      return false;
    }
  };
}
