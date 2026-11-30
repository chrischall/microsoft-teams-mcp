/**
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
 * saved). Off with `TEAMS_OPEN_SIGNIN_TAB=false`.
 */
import { execFile } from 'node:child_process';
import { parseBoolEnv } from '@chrischall/mcp-utils';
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
 * The command that opens a url in a new browser tab on `platform`, or `null`
 * when there is none. macOS names Google Chrome (where the ContextMint Bridge
 * runs); elsewhere the default browser is the only one there is a portable way
 * to reach. Every form passes the url as ONE argument with no shell, so nothing
 * in it is interpreted.
 */
function commandFor(platform: NodeJS.Platform | string, url: string): [string, string[]] | null {
  switch (platform) {
    case 'darwin':
      return ['open', ['-a', 'Google Chrome', url]];
    case 'linux':
      return ['xdg-open', [url]];
    case 'win32':
      return ['rundll32', ['url.dll,FileProtocolHandler', url]];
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
  const platform = opts.platform ?? process.platform;
  if (commandFor(platform, 'https://x.sharepoint.com/') === null) return null;
  const run = opts.run ?? runCommand;
  return async (url) => {
    if (!isOpenableSharePointUrl(url)) return false;
    const [file, args] = commandFor(platform, url)!;
    try {
      await run(file, args);
      return true;
    } catch {
      return false;
    }
  };
}
