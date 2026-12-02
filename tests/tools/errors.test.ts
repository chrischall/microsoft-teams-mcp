import { describe, it, expect } from 'vitest';
import { McpToolError } from '@chrischall/mcp-utils';
import { wrapApiError } from '../../src/tools/errors.js';
import { TokenCaptureError } from '../../src/capture-feedback.js';

describe('wrapApiError', () => {
  it('turns a token-capture failure into the open-a-tab-and-click-a-chat hint', () => {
    const err = wrapApiError(
      new Error('could not capture a Teams token from the browser (timed out after 30000ms). Open …'),
      'list chats',
    );
    expect(err.message).toMatch(/could not get a Teams access token to list chats/i);
    expect(String((err as { hint?: string }).hint)).toMatch(/teams\.cloud\.microsoft/);
    expect(String((err as { hint?: string }).hint)).toMatch(/click into any chat/i);
  });

  it('points a pairing failure during capture at ContextMint Bridge', () => {
    const err = wrapApiError(
      new Error('could not capture a Teams token from the browser (pair code 123456 awaiting approval). Open …'),
      'list chats',
    );
    expect(String((err as { hint?: string }).hint)).toMatch(/ContextMint Bridge/);
  });

  it('orders the hint correctly: act WHILE the retry waits, naming the window — never "click, then retry"', () => {
    const err = wrapApiError(
      new Error('could not capture a Teams token from the browser (timeout — nothing matched before the window closed). Old.'),
      'read the conversation',
    );
    expect(err.message).toMatch(/error code: token_no_request_seen/);
    expect(err.hint).toMatch(/within 30 seconds of starting it click into any chat/i);
    expect(err.hint).not.toMatch(/, then retry/);
  });

  it('reports a TokenCaptureError with how long it waited and the previous expiry', () => {
    const err = wrapApiError(
      new TokenCaptureError('could not capture a Teams token from the browser (timed out). Old.', {
        token: 'chat_service',
        code: 'no_request_seen',
        waitedMs: 45_000,
        windowMs: 45_000,
        previousExpiresAt: Date.parse('2026-12-01T09:00:00Z'),
      }),
      'send the message',
    );
    expect(err.message).toMatch(/^Could not get a Teams access token to send the message/);
    expect(err.message).toMatch(/waited 45 s/);
    expect(err.message).toMatch(/expired at 2026-12-01T09:00:00/);
    expect(err.hint).toMatch(/within 45 seconds/);
  });

  it('gives a pairing failure its own stable code', () => {
    const err = wrapApiError(new Error('could not capture a Teams token from the browser (pair code 1 awaiting approval). x'), 'x');
    expect(err.message).toMatch(/error code: token_bridge_not_approved/);
  });

  it('passes an McpToolError from the API client through untouched', () => {
    const original = new McpToolError('Teams chat service returned HTTP 503.', { status: 503 });
    expect(wrapApiError(original, 'list chats')).toBe(original);
  });

  it('wraps anything else with the action that failed', () => {
    const err = wrapApiError(new Error('socket hang up'), 'list channels');
    expect(err).toBeInstanceOf(McpToolError);
    expect(err.message).toBe('Failed to list channels: socket hang up');
  });
});
