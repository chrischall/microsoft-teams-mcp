import { describe, it, expect, vi } from 'vitest';
import { browserOpener, NUDGE_COOLDOWN_MS, teamsTabNudger, TEAMS_WEB_URL } from '../src/browser-open.js';

const URL_OK = 'https://contoso-my.sharepoint.com/personal/u/Documents/a.png';

describe('browserOpener', () => {
  it('opens the url in the default browser on macOS, as one argument with no shell — never a named browser', async () => {
    const run = vi.fn(async () => {});
    const open = browserOpener({ platform: 'darwin', run, env: {} });
    expect(open).not.toBeNull();
    await expect(open!(URL_OK)).resolves.toBe(true);
    expect(run).toHaveBeenCalledWith('open', [URL_OK]);
  });

  it('opens the url in the browser TEAMS_BROWSER names (the one the bridge runs in), on every platform', async () => {
    const run = vi.fn(async () => {});
    await browserOpener({ platform: 'darwin', run, env: { TEAMS_BROWSER: 'Microsoft Edge' } })!(URL_OK);
    expect(run).toHaveBeenLastCalledWith('open', ['-a', 'Microsoft Edge', URL_OK]);
    await browserOpener({ platform: 'linux', run, env: { TEAMS_BROWSER: 'microsoft-edge' } })!(URL_OK);
    expect(run).toHaveBeenLastCalledWith('microsoft-edge', [URL_OK]);
    await browserOpener({ platform: 'win32', run, env: { TEAMS_BROWSER: 'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe' } })!(URL_OK);
    expect(run).toHaveBeenLastCalledWith('C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe', [URL_OK]);
  });

  it('ignores a blank TEAMS_BROWSER, and refuses one that looks like an option', async () => {
    const run = vi.fn(async () => {});
    await browserOpener({ platform: 'darwin', run, env: { TEAMS_BROWSER: '   ' } })!(URL_OK);
    expect(run).toHaveBeenLastCalledWith('open', [URL_OK]);
    expect(browserOpener({ platform: 'darwin', run, env: { TEAMS_BROWSER: '--args' } })).toBeNull();
  });

  it('uses xdg-open on Linux and the url handler on Windows', async () => {
    const run = vi.fn(async () => {});
    await browserOpener({ platform: 'linux', run, env: {} })!(URL_OK);
    expect(run).toHaveBeenLastCalledWith('xdg-open', [URL_OK]);
    await browserOpener({ platform: 'win32', run, env: {} })!(URL_OK);
    expect(run).toHaveBeenLastCalledWith('rundll32', ['url.dll,FileProtocolHandler', URL_OK]);
  });

  it('is off (null) with TEAMS_OPEN_SIGNIN_TAB=false', () => {
    expect(browserOpener({ platform: 'darwin', run: vi.fn(), env: { TEAMS_OPEN_SIGNIN_TAB: 'false' } })).toBeNull();
  });

  it('is off (null) on a platform it has no opener for', () => {
    expect(browserOpener({ platform: 'aix', run: vi.fn(), env: {} })).toBeNull();
  });

  // The url comes out of message content: only a concrete SharePoint https url
  // is ever handed to the OS.
  it.each([
    'http://contoso-my.sharepoint.com/a.png',
    'https://evil.example/a.png',
    'https://sharepoint.com.evil.example/a.png',
    'file:///etc/passwd',
    '-a Calculator',
    'not a url',
  ])('refuses to open %s', async (bad) => {
    const run = vi.fn(async () => {});
    await expect(browserOpener({ platform: 'darwin', run, env: {} })!(bad)).resolves.toBe(false);
    expect(run).not.toHaveBeenCalled();
  });

  it('reports false, never throws, when the OS command fails', async () => {
    const run = vi.fn(async () => {
      throw new Error('Unable to find application named Microsoft Edge');
    });
    await expect(browserOpener({ platform: 'darwin', run, env: {} })!(URL_OK)).resolves.toBe(false);
  });
});

describe('teamsTabNudger', () => {
  const T = 1_770_000_000_000;

  it('opens the Teams web app in the default browser on a local macOS install, or the one TEAMS_BROWSER names', async () => {
    const run = vi.fn(async () => {});
    const nudge = teamsTabNudger({ platform: 'darwin', run, env: {}, now: () => T });
    expect(nudge).not.toBeNull();
    await expect(nudge!()).resolves.toBe(true);
    expect(run).toHaveBeenCalledWith('open', [TEAMS_WEB_URL]);
    await teamsTabNudger({ platform: 'darwin', run, env: { TEAMS_BROWSER: 'Microsoft Edge' }, now: () => T })!();
    expect(run).toHaveBeenLastCalledWith('open', ['-a', 'Microsoft Edge', TEAMS_WEB_URL]);
    expect(TEAMS_WEB_URL).toBe('https://teams.cloud.microsoft/');
  });

  it('opens at most one tab per cooldown, however many captures ask', async () => {
    const run = vi.fn(async () => {});
    let now = T;
    const nudge = teamsTabNudger({ platform: 'darwin', run, env: {}, now: () => now })!;
    await nudge();
    now += NUDGE_COOLDOWN_MS - 1;
    await expect(nudge()).resolves.toBe(false);
    now += 1;
    await expect(nudge()).resolves.toBe(true);
    expect(run).toHaveBeenCalledTimes(2);
  });

  it('is never built on a hosted install (the browser is not on this machine)', () => {
    expect(teamsTabNudger({ platform: 'darwin', run: vi.fn(), env: { MCP_DATA_DIR: '/data' } })).toBeNull();
    expect(teamsTabNudger({ platform: 'darwin', run: vi.fn(), env: { MCP_BLOB_BASE_URL: 'https://blob.example' } })).toBeNull();
  });

  it('is off with TEAMS_OPEN_TEAMS_TAB=false, with the bridge disabled, or with no opener for the platform', () => {
    expect(teamsTabNudger({ platform: 'darwin', run: vi.fn(), env: { TEAMS_OPEN_TEAMS_TAB: 'false' } })).toBeNull();
    expect(teamsTabNudger({ platform: 'darwin', run: vi.fn(), env: { TEAMS_DISABLE_FETCHPROXY: 'true' } })).toBeNull();
    expect(teamsTabNudger({ platform: 'aix', run: vi.fn(), env: {} })).toBeNull();
  });

  it('reports false, never throws, when the OS refuses', async () => {
    const run = vi.fn(async () => {
      throw new Error('no Chrome');
    });
    await expect(teamsTabNudger({ platform: 'darwin', run, env: {}, now: () => T })!()).resolves.toBe(false);
  });
});
