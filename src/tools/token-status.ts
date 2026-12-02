/**
 * `teams_token_status` — which captured tokens this server holds, and until
 * when, WITHOUT touching the browser; and, with `wait: true`, the deliberate
 * "prime the token" path.
 *
 * Why it exists (diagnosed live 2026-12-02): a token capture resolves only on a
 * request the Teams page makes WHILE the capture waits (`capture-feedback.ts`),
 * and an agent cannot act during its own tool call. Before a write, an agent
 * can ask this tool whether the chat-service (and, for a directory lookup, the
 * Substrate) token is held; if not, it can tell the person "run this, then
 * click into a chat" and call it with `wait: true`, which holds up to 120 s
 * (not the 30 s an ordinary call waits) and reports progress meanwhile.
 *
 * A failed prime is returned as status data (its stable `token_<step>` code
 * and the next step), not as a tool error: this is a status tool, and the
 * status — "still no token, and here is why" — is the answer.
 */
import type { McpServer } from '@modelcontextprotocol/server';
import { z } from 'zod';
import { McpToolError, toolAnnotations } from '@chrischall/mcp-utils';
import type { TeamsDeps } from '../deps.js';
import { captureFailure, tokenAction, TokenCaptureError, type TokenKind } from '../capture-feedback.js';
import { workMeta } from './hints.js';

const TOOL = 'teams_token_status';
const TITLE = 'Check (or prime) the Teams tokens this server holds';

/** How long a prime waits by default, and at most. */
export const PRIME_WAIT_SECONDS = 120;

const NOT_MANAGED = { held: false, note: 'This server cannot report this token.' };

export function registerTokenStatusTool(server: McpServer, { chatsvc, substrate }: Pick<TeamsDeps, 'chatsvc' | 'substrate'>): void {
  server.registerTool(
    TOOL,
    {
      title: TITLE,
      description:
        'Report whether this server holds the tokens it reads Teams with, and until when — without touching the ' +
        'browser: chat_service (every chat read and write) and substrate (search, and the directory lookup ' +
        'teams_create_group_chat / teams_add_chat_members use for a name not in your chats). Use it before a ' +
        'write to see whether the write will need a token capture. Each token reports held, from (memory, disk ' +
        'cache or TEAMS_ACCESS_TOKEN), expires_at, minutes_remaining, and the last capture (its stable error code ' +
        'when it failed, e.g. token_no_request_seen). A capture only sees requests the Teams page makes WHILE it ' +
        'waits, so a click made before a call never counts. wait: true primes one token (token, default ' +
        `chat_service) when it is not held: it waits up to wait_seconds (default ${PRIME_WAIT_SECONDS}) for the page ` +
        'to make the request, reporting progress meanwhile — tell the user to start it, then click into any chat in ' +
        'their Teams tab (for substrate: run any search in its search box). If the client gives up sooner, the ' +
        'capture still finishes and the token is kept. A failed prime is reported in the result (error, next_step), ' +
        'not as a tool error. Never returns a token.',
      annotations: toolAnnotations({ title: TITLE, readOnly: true, idempotent: true, openWorld: true }),
      _meta: workMeta('other', { aliases: ['token status', 'teams token', 'sign in', 'prime token', 'auth status'] }),
      inputSchema: {
        wait: z
          .boolean()
          .optional()
          .describe('Prime the token when it is not held: wait for the Teams page to make the request (default false).'),
        token: z
          .enum(['chat_service', 'substrate'])
          .optional()
          .describe('Which token wait primes (default chat_service; substrate is the search/directory token).'),
        wait_seconds: z
          .number()
          .int()
          .min(5)
          .max(PRIME_WAIT_SECONDS)
          .optional()
          .describe(`How long wait holds, in seconds (5–${PRIME_WAIT_SECONDS}, default ${PRIME_WAIT_SECONDS}).`),
      },
    },
    async ({ wait = false, token = 'chat_service', wait_seconds = PRIME_WAIT_SECONDS }) => {
      const status = () => ({
        chat_service: chatsvc.tokenStatus(),
        substrate: substrate.tokenStatus?.() ?? NOT_MANAGED,
      });

      let primed: TokenKind | undefined;
      let error: string | undefined;
      let nextStep: string | undefined;
      const before = status()[token];
      if (wait && !before.held) {
        try {
          if (token === 'chat_service') await chatsvc.ensureToken({ windowMs: wait_seconds * 1000 });
          else if (substrate.ensureToken !== undefined) await substrate.ensureToken({ windowMs: wait_seconds * 1000 });
          else throw new McpToolError('This server cannot prime the Substrate token.');
          primed = token;
        } catch (err) {
          const described =
            err instanceof TokenCaptureError || /could not capture/i.test(err instanceof Error ? err.message : '')
              ? captureFailure(err, token === 'chat_service' ? 'read Teams' : 'search Teams', token)
              : err instanceof McpToolError
                ? err
                : new McpToolError(err instanceof Error ? err.message : String(err));
          error = described.message;
          nextStep = described.hint;
        }
      }

      const now = status();
      if (nextStep === undefined) {
        const missing = (['chat_service', 'substrate'] as const).filter((k) => !now[k].held);
        nextStep =
          missing.length === 0
            ? 'Both tokens are held; no capture is needed for now.'
            : `Not held: ${missing.join(', ')}. To prime one, call ${TOOL} with wait: true` +
              `${missing[0] === 'substrate' ? ' and token: "substrate"' : ''}, and once it starts ` +
              `${tokenAction(missing[0])} — a click made before the call starts does not count.`;
      }
      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify(
              {
                ...now,
                ...(primed !== undefined ? { primed } : {}),
                ...(error !== undefined ? { error } : {}),
                next_step: nextStep,
              },
              null,
              2,
            ),
          },
        ],
      };
    },
  );
}
