import { McpToolError } from '@chrischall/mcp-utils';
import { captureFailure, TokenCaptureError } from '../capture-feedback.js';

/**
 * Classify a chat-service failure. The client already raises actionable
 * `McpToolError`s (401 after re-capture, 429, 5xx), which pass through as-is;
 * what is left is the token capture, which fails as a `TokenCaptureError` (or,
 * from an older path or a test, a plain `Error` reading "could not capture …").
 * That becomes `captureFailure`'s error: the step that failed, how long it
 * waited, a stable `token_<step>` code, and the one next thing to do — acting
 * WHILE the retry waits, since a capture only sees requests made during it.
 */
export function wrapApiError(err: unknown, action: string): McpToolError {
  if (err instanceof McpToolError) return err;
  const message = err instanceof Error ? err.message : String(err);
  if (err instanceof TokenCaptureError || /could not capture a .*token/i.test(message)) {
    return captureFailure(err, action);
  }
  // A pairing prompt from anywhere else on the bridge path: approving it is the fix.
  if (/pair code|not granted|not in declared/i.test(message)) {
    return new McpToolError(`The Teams browser bridge is not yet approved: ${message}`, {
      hint: 'Approve the pairing request in the ContextMint Bridge extension popup, then retry.',
    });
  }
  return new McpToolError(`Failed to ${action}: ${message}`);
}
