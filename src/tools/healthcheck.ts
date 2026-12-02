/**
 * Healthcheck — the CREDENTIAL healthcheck, not the bridge one.
 *
 * Every tool, the Activity feed included, reads through the chat-service API
 * with plain server-side requests. The browser bridge is touched only by the
 * token capture, which builds a transport, lifts one header and closes it
 * again (`auth-fetchproxy.ts`) — so there is no long-lived bridge whose role
 * or port would mean anything here. What a broken install needs to know is
 * whether a token resolved (and from where) and whether the chat service
 * accepted it; that is mcp-utils' `runCredentialHealthcheck`, probed with one
 * conversations listing.
 *
 * A `chat_service` block sits beside it — the API base, the token's source and
 * expiry, and how many conversations the probe listed. A SOURCE LABEL and
 * non-secret detail only, never the token: this result is what people paste
 * into a chat when something is broken.
 *
 * A `sharepoint` note sits beside those two. Shared-file download
 * (`teams_get_attachment`) uses a SEPARATE SharePoint token, captured on demand,
 * short-lived, and good on every SharePoint host of the tenant — so there is usually none held
 * until a file is opened, and this healthcheck never mints or probes one. It is
 * a static note, not a check: a healthy result does not depend on an SP token
 * existing.
 *
 * A `substrate` note sits beside it, likewise static: `teams_search_messages`
 * searches through Microsoft Substrate with a THIRD token, captured on demand
 * off the Teams tab's own search request, and falls back to a scan without it.
 * Never minted or probed here.
 *
 * Imported from `/healthcheck`, deliberately NOT from `/fetchproxy`: that
 * module pulls in the optional `@fetchproxy/server` peer, which is absent in
 * the `.mcpb` bundle.
 */
import type { McpServer } from '@modelcontextprotocol/server';
import { toolAnnotations } from '@chrischall/mcp-utils';
import { credentialHealthcheckDescription, runCredentialHealthcheck } from '@chrischall/mcp-utils/healthcheck';
import type { TeamsDeps } from '../deps.js';
import { captureErrorCode, captureFailure, classifyCaptureFailure, TokenCaptureError } from '../capture-feedback.js';

const HOST_LABEL = 'teams.cloud.microsoft';
const TITLE = 'Verify the Teams chat-service token and API end-to-end';

/**
 * Static note on the SharePoint path: a separate token, captured on demand and
 * short-lived, that `teams_get_attachment` uses for shared-file
 * download. Not probed here — a healthy result never depends on it existing.
 */
const SHAREPOINT_NOTE =
  'Shared-file download (teams_get_attachment) uses a separate SharePoint token, captured on ' +
  'demand and short-lived; one token serves every SharePoint host. None is held until you download ' +
  'a file, and this healthcheck neither mints nor requires one.';

/** Static note on the search path. Not probed — a healthy result never depends on it. */
const SUBSTRATE_NOTE =
  'Search (teams_search_messages) uses a separate Microsoft Substrate token for substrate.office.com, ' +
  'captured on demand when you run a search in a Teams tab while a call waits (the bridge pairing must trust ' +
  'substrate.office.com). Without one, search falls back to a scan of recent conversations; this ' +
  'healthcheck neither mints nor requires one — teams_token_status reports whether it is held.';

export function registerHealthcheckTool(server: McpServer, { chatsvc }: Pick<TeamsDeps, 'chatsvc'>): void {
  server.registerTool(
    'teams_healthcheck',
    {
      title: TITLE,
      description:
        `${credentialHealthcheckDescription(HOST_LABEL)} The credential is the Teams chat-service ` +
        'token behind every tool; the probe is one conversations listing. Also reports the ' +
        'token\'s source (browser capture through the ContextMint Bridge, or TEAMS_ACCESS_TOKEN), ' +
        'its expiry, and how many conversations the listing returned — never the token itself. ' +
        'Call this when a real tool fails and you want to know which hop broke. A failed token capture is ' +
        'reported with a stable code (error.detail.code, e.g. token_no_request_seen) and the one next step; to ' +
        'see which tokens are held without capturing, or to prime one with a longer wait, use teams_token_status.',
      annotations: toolAnnotations({ title: TITLE, readOnly: true, idempotent: true, openWorld: true }),
      inputSchema: {},
    },
    async () => {
      // Set only by a probe that got as far as a listing.
      let conversations: number | null = null;
      // TEAMS_CHATSVC_BASE can point the client elsewhere; report what it really talks to.
      const base = new URL(chatsvc.apiBase);
      const result = await runCredentialHealthcheck({
        server,
        prefix: 'teams',
        hostLabel: base.host,
        probePath: `${base.pathname}/users/ME/conversations`,
        // Resolves the token the way every tool does — same cache, same capture.
        resolveCredential: async () => {
          await chatsvc.ensureToken();
          return { source: chatsvc.tokenSource };
        },
        probeFn: async () => {
          conversations = (await chatsvc.listConversations()).length;
          return `${conversations} conversation(s) listed`;
        },
        // A capture failure names its step, how long it waited and a stable code
        // (`capture-feedback.ts`); the hint says to act WHILE the retry waits.
        classifyThrown: (err) => {
          if (!(err instanceof TokenCaptureError) && !/could not capture a Teams token/i.test(err instanceof Error ? err.message : String(err))) {
            return undefined;
          }
          const described = captureFailure(err, 'verify the chat service', 'chat_service');
          return {
            kind: 'token_capture',
            hint: described.hint,
            detail: {
              code: captureErrorCode(classifyCaptureFailure(err)),
              message: described.message,
              ...(err instanceof TokenCaptureError ? { waited_seconds: Math.round(err.waitedMs / 1000) } : {}),
            },
          };
        },
      });

      // Read after the resolve, which is what loads (or captures) the token.
      const expiresAt = chatsvc.tokenExpiresAt();
      const chatService = {
        api_base: chatsvc.apiBase,
        token_source: chatsvc.tokenSource,
        token_expires_at: expiresAt === null ? null : new Date(expiresAt).toISOString(),
        token_minutes_remaining: expiresAt === null ? null : Math.round((expiresAt - Date.now()) / 60_000),
        conversations,
      };

      const first = result.content[0];
      let body: unknown;
      try {
        body = first === undefined ? undefined : JSON.parse(first.text);
      } catch {
        body = undefined;
      }
      if (body === null || typeof body !== 'object' || Array.isArray(body)) {
        // Not the JSON envelope this expects: keep its text as-is and report the
        // chat service beside it rather than failing the healthcheck.
        return {
          content: [
            ...result.content,
            {
              type: 'text' as const,
              text: JSON.stringify({ chat_service: chatService, sharepoint: SHAREPOINT_NOTE, substrate: SUBSTRATE_NOTE }, null, 2),
            },
          ],
        };
      }
      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify({ ...body, chat_service: chatService, sharepoint: SHAREPOINT_NOTE, substrate: SUBSTRATE_NOTE }, null, 2),
          },
        ],
      };
    },
  );
}

