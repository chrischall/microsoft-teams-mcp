/**
 * Retry a write Teams refused with a 429. Only a 429: the request was turned
 * away, so nothing was written and sending it again cannot do it twice. A lost
 * answer (`WriteOutcomeUnknownError`) or any other failure is thrown at once.
 */
import { cancellableSleep, McpToolError, WriteOutcomeUnknownError } from '@chrischall/mcp-utils';

/** Waits before the second, third and fourth attempts. */
export const RATE_LIMIT_DELAYS_MS: readonly number[] = [2_000, 5_000, 10_000];

export function isRateLimited(e: unknown): boolean {
  return e instanceof McpToolError && !(e instanceof WriteOutcomeUnknownError) && e.status === 429;
}

/** Run `write`, waiting and trying again while it is rate-limited; the last 429 is thrown. */
export async function retryRateLimited<T>(write: () => Promise<T>, sleep?: (ms: number) => Promise<void>): Promise<T> {
  for (const ms of RATE_LIMIT_DELAYS_MS) {
    try {
      return await write();
    } catch (e) {
      if (!isRateLimited(e)) throw e;
    }
    await cancellableSleep(ms, sleep);
  }
  return write();
}
