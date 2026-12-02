import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { McpToolError } from '@chrischall/mcp-utils';
import {
  captureFailure,
  captureWithFeedback,
  classifyCaptureFailure,
  lastCaptureOutcome,
  resetCaptureOutcomes,
  TokenCaptureError,
  whileWaitingGuidance,
} from '../src/capture-feedback.js';

beforeEach(() => {
  resetCaptureOutcomes();
  vi.useFakeTimers();
});
afterEach(() => {
  vi.useRealTimers();
});

describe('whileWaitingGuidance', () => {
  it('says the action must happen WHILE the call waits, with the real window length', () => {
    const text = whileWaitingGuidance('chat_service', 30_000);
    expect(text).toMatch(/within 30 seconds of starting it/);
    expect(text).toMatch(/click into any chat/i);
    expect(text).toMatch(/before the call starts does not count/i);
    expect(text).not.toMatch(/, then retry/);
  });

  it('names the search box for the Substrate token and the Recap tab for the recap token', () => {
    expect(whileWaitingGuidance('substrate', 45_000)).toMatch(/within 45 seconds.*search box/s);
    expect(whileWaitingGuidance('recap', 30_000)).toMatch(/Recap tab/);
    expect(whileWaitingGuidance('sharepoint', 30_000)).toMatch(/within 30 seconds/);
  });
});

describe('classifyCaptureFailure', () => {
  it.each([
    ['could not capture a Teams token from the browser (pair code 123456 awaiting approval). x', 'bridge_not_approved'],
    ['could not capture a Teams token from the browser ((host, path, headerName) not in declared set). x', 'bridge_not_approved'],
    ['could not capture a Teams token from the browser (host: no extension connected). x', 'bridge_unreachable'],
    ['could not capture a Teams token from the browser (no tab matching https://teams.cloud.microsoft/). x', 'no_tab'],
    ['could not capture a Teams token from the browser (timeout — nothing matched before the window closed). x', 'no_request_seen'],
    ['could not capture a Teams token from the browser (timed out). x', 'no_request_seen'],
    ['could not capture a Teams token from the browser (teams.cloud.microsoft: capture returned no header). x', 'capture_failed'],
  ])('%s → %s', (message, code) => {
    expect(classifyCaptureFailure(new Error(message))).toBe(code);
  });

  it('reads a rejected token as token_rejected', () => {
    expect(classifyCaptureFailure(new McpToolError('rejected', { kind: 'credential_rejected', status: 401 }))).toBe(
      'token_rejected',
    );
  });

  it('keeps the code a TokenCaptureError already carries', () => {
    const e = new TokenCaptureError('x', { token: 'substrate', code: 'bridge_unreachable', waitedMs: 1, windowMs: 2 });
    expect(classifyCaptureFailure(e)).toBe('bridge_unreachable');
  });
});

describe('captureWithFeedback', () => {
  it('returns the token and records a successful capture', async () => {
    const capture = vi.fn(async () => 'tok');
    await expect(captureWithFeedback({ token: 'chat_service', windowMs: 30_000, capture })).resolves.toBe('tok');
    expect(lastCaptureOutcome('chat_service')).toMatchObject({ ok: true });
  });

  it('reports progress at once and every interval while it waits, counting down the window', async () => {
    const progress = vi.fn(async () => {});
    let resolve!: (t: string) => void;
    const capture = () => new Promise<string>((r) => (resolve = r));
    const done = captureWithFeedback({ token: 'chat_service', windowMs: 30_000, capture, progress, intervalMs: 5_000 });

    await vi.advanceTimersByTimeAsync(0);
    expect(progress).toHaveBeenCalledTimes(1);
    expect(progress.mock.calls[0]).toEqual([0, 30, expect.stringMatching(/click into any chat now \(30s left\)/i)]);

    await vi.advanceTimersByTimeAsync(10_000);
    expect(progress).toHaveBeenCalledTimes(3);
    expect(progress.mock.calls[2]).toEqual([10, 30, expect.stringMatching(/\(20s left\)/)]);

    resolve('tok');
    await expect(done).resolves.toBe('tok');
    await vi.advanceTimersByTimeAsync(20_000);
    expect(progress).toHaveBeenCalledTimes(3);
  });

  it('never lets a failing progress report break the capture', async () => {
    const progress = vi.fn(async () => {
      throw new Error('client gone');
    });
    await expect(
      captureWithFeedback({ token: 'chat_service', windowMs: 30_000, capture: async () => 'tok', progress }),
    ).resolves.toBe('tok');
  });

  it('fires the nudge once at the start, and ignores its failure', async () => {
    const nudge = vi.fn(async () => {
      throw new Error('no browser');
    });
    await expect(
      captureWithFeedback({ token: 'chat_service', windowMs: 30_000, capture: async () => 'tok', nudge }),
    ).resolves.toBe('tok');
    expect(nudge).toHaveBeenCalledTimes(1);
  });

  it('wraps a failure in a TokenCaptureError: same message, its code, how long it waited, the previous expiry', async () => {
    const capture = async () => {
      await new Promise((r) => setTimeout(r, 30_000));
      throw new Error('could not capture a Teams token from the browser (timeout — nothing matched). Guidance.');
    };
    const done = captureWithFeedback({ token: 'chat_service', windowMs: 30_000, capture, previousExpiresAt: 1_000 }).catch(
      (e: unknown) => e,
    );
    await vi.advanceTimersByTimeAsync(30_000);
    const err = (await done) as TokenCaptureError;
    expect(err).toBeInstanceOf(TokenCaptureError);
    expect(err.message).toMatch(/^could not capture a Teams token/);
    expect(err).toMatchObject({ token: 'chat_service', code: 'no_request_seen', waitedMs: 30_000, windowMs: 30_000, previousExpiresAt: 1_000 });
    expect(lastCaptureOutcome('chat_service')).toMatchObject({ ok: false, code: 'no_request_seen', waitedMs: 30_000 });
  });

  it('passes an McpToolError through unwrapped (it is already actionable), still recording it', async () => {
    const off = new McpToolError('disabled', { kind: 'no_credential', hint: 'unset it' });
    await expect(captureWithFeedback({ token: 'substrate', windowMs: 30_000, capture: async () => Promise.reject(off) })).rejects.toBe(off);
    expect(lastCaptureOutcome('substrate')).toMatchObject({ ok: false });
  });
});

describe('captureFailure', () => {
  const failed = (code: TokenCaptureError['code'], extra: Partial<ConstructorParameters<typeof TokenCaptureError>[1]> = {}) =>
    new TokenCaptureError(
      'could not capture a Teams token from the browser (timeout — nothing matched before the window closed. Is a tab open?). Old guidance.',
      { token: 'chat_service', code, waitedMs: 30_400, windowMs: 30_000, ...extra },
    );

  it('names the step, how long it waited and the stable code; the hint is the one next thing to do', () => {
    const e = captureFailure(failed('no_request_seen'), 'read the conversation');
    expect(e).toBeInstanceOf(McpToolError);
    expect(e.message).toMatch(/^Could not get a Teams access token to read the conversation/);
    expect(e.message).toMatch(/waited 30 s/);
    expect(e.message).toMatch(/no chat-service request/i);
    expect(e.message).toMatch(/error code: token_no_request_seen/);
    expect(e.message).not.toMatch(/Old guidance/);
    expect(e.hint).toMatch(/within 30 seconds of starting it click into any chat/i);
    expect(e.hint).toMatch(/teams_token_status/);
  });

  it('says the previous token expired, when it did', () => {
    const e = captureFailure(failed('no_request_seen', { previousExpiresAt: Date.parse('2026-12-01T10:00:00Z') }), 'send');
    expect(e.message).toMatch(/previous token expired at 2026-12-01T10:00:00/);
  });

  it.each([
    ['bridge_not_approved', /approve/i, /token_bridge_not_approved/],
    ['bridge_unreachable', /ContextMint Bridge/i, /token_bridge_unreachable/],
    ['no_tab', /open teams\.cloud\.microsoft/i, /token_no_tab/],
  ] as const)('%s', (code, hint, message) => {
    const e = captureFailure(failed(code), 'send the message');
    expect(e.hint).toMatch(hint);
    expect(e.message).toMatch(message);
  });

  it('classifies a plain capture error by its text', () => {
    const e = captureFailure(new Error('could not capture a Teams token from the browser (timed out). Old.'), 'list chats');
    expect(e.message).toMatch(/error code: token_no_request_seen/);
    expect(e.hint).toMatch(/click into any chat/i);
  });

  it('uses the Substrate wording and action for the search token', () => {
    const e = captureFailure(
      new TokenCaptureError('could not capture a Substrate search token from the browser (timed out). x', {
        token: 'substrate',
        code: 'no_request_seen',
        waitedMs: 30_000,
        windowMs: 30_000,
      }),
      'search the directory',
    );
    expect(e.message).toMatch(/Substrate search token/);
    expect(e.message).toMatch(/no search request/i);
    expect(e.hint).toMatch(/search box/i);
  });
});
