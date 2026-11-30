import { describe, it, expect, vi } from 'vitest';
import { browserOpener } from '../src/browser-open.js';

const URL_OK = 'https://contoso-my.sharepoint.com/personal/u/Documents/a.png';

describe('browserOpener', () => {
  it('opens the url in Google Chrome on macOS, as one argument with no shell', async () => {
    const run = vi.fn(async () => {});
    const open = browserOpener({ platform: 'darwin', run, env: {} });
    expect(open).not.toBeNull();
    await expect(open!(URL_OK)).resolves.toBe(true);
    expect(run).toHaveBeenCalledWith('open', ['-a', 'Google Chrome', URL_OK]);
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
      throw new Error('Unable to find application named Google Chrome');
    });
    await expect(browserOpener({ platform: 'darwin', run, env: {} })!(URL_OK)).resolves.toBe(false);
  });
});
