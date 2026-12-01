/**
 * `teams_upload_slots` — the hosted connector's way in for a file to attach.
 *
 * A server on mcp-host shares no disk with its caller, so an attachment's
 * `path` cannot work there. This tool mints signed PUT URLs on the
 * registration's blob store (mcp-utils `mintUploadSlot`); the caller PUTs each
 * file, then passes the slot's `blobKey` as an attachment to
 * `teams_send_message` / `teams_edit_message`, which read it back and delete
 * it once the message is sent. The fleet pattern (skylight's
 * `skylight_upload_slots`); any file type, since Teams takes any.
 */
import type { McpServer } from '@modelcontextprotocol/server';
import { z } from 'zod';
import { McpToolError, toolAnnotations } from '@chrischall/mcp-utils';
import { blobStoreFromEnv, MAX_UPLOAD_FILES, mintUploadSlot, uploadSlotRequestSchema } from '@chrischall/mcp-utils/export';
import { MAX_ATTACHMENT_BYTES, SLOT_TOOL } from '../attachments.js';
import { workMeta } from './hints.js';
import type { TeamsDeps } from '../deps.js';

export function registerUploadSlotTools(
  server: McpServer,
  { env = process.env }: Partial<TeamsDeps> & { env?: NodeJS.ProcessEnv } = {},
): void {
  server.registerTool(
    SLOT_TOOL,
    {
      title: 'Get upload URLs for Teams attachments',
      description:
        'Hosted connector (claude.ai): get signed upload URLs so teams_send_message / teams_edit_message can attach a file ' +
        'this server cannot read from your disk. For each file returns {blobKey, uploadUrl, curl, expiresAt}: PUT the file ' +
        'to uploadUrl with exactly the Content-Type shown (the curl does it), then pass {blobKey} as an item of the ' +
        `message tool's attachments. Any file type, each at most ${MAX_ATTACHMENT_BYTES / (1024 * 1024)} MiB; up to ` +
        `${MAX_UPLOAD_FILES} files per call. Writes nothing to Teams; each URL is a credential to write that one upload ` +
        'and expires in 30 minutes. Refused when this server has no blob store (a local install: pass path instead).',
      annotations: toolAnnotations({ readOnly: true, openWorld: true }),
      _meta: workMeta('other', { aliases: ['upload url', 'attach file', 'file upload'] }),
      inputSchema: {
        files: z
          .array(uploadSlotRequestSchema)
          .min(1)
          .max(MAX_UPLOAD_FILES)
          .describe('One entry per file: {filename, mimeType?}. The filename (a bare name, no path) is what Teams will show.'),
      },
    },
    async ({ files }) => {
      const store = blobStoreFromEnv(env);
      if (!store) {
        throw new McpToolError(
          `${SLOT_TOOL} needs the blob store a hosted deployment provides, and this server has no blob store. ` +
            'Pass the attachment as path (a local file) or inline (base64) to teams_send_message / teams_edit_message instead.',
          { kind: 'unknown' },
        );
      }
      let slots;
      try {
        slots = files.map((req) => mintUploadSlot(store, req));
      } catch (err) {
        throw new McpToolError(`Cannot make an upload slot: ${(err as Error).message}`, { kind: 'unknown' });
      }
      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify({
              slots,
              next:
                'PUT each file to its uploadUrl with exactly its Content-Type (run the curl, replacing the <path to …> ' +
                'placeholder), then call teams_send_message (or teams_edit_message) with attachments: [{ blobKey }] — one ' +
                "item per slot's blobKey.",
            }),
          },
        ],
      };
    },
  );
}
