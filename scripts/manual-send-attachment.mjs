#!/usr/bin/env node
/**
 * MANUAL live check for attachments — never run by CI or the test suite.
 *
 * Sends ONE file to your own Teams notes self-chat (48:notes — no one else
 * sees it) through the real teams_send_message flow: it prints the dry-run
 * preview, asks you to type "yes", and only then uploads the file to your
 * OneDrive ("Microsoft Teams Chat Files") and posts it. It then reads the
 * message back and prints the file card Teams stored, for comparison with
 * what this server wrote.
 *
 * Usage (from the repo root, with a signed-in Teams tab and the ContextMint
 * Bridge paired, as for any tool):
 *
 *   npm run build
 *   node scripts/manual-send-attachment.mjs ~/Desktop/test.txt
 *   # optional: TEAMS_ONEDRIVE_HOST=contoso-my.sharepoint.com node scripts/…
 *
 * What to check afterwards, in the Teams client:
 *   1. the message in "Notes" (your self-chat) shows the file as a file card;
 *   2. the card opens the file; the file is in OneDrive › Microsoft Teams Chat Files;
 *   3. the printed stored card matches the written one (keys and values).
 * Repeat with a file over 4 MiB to exercise the upload session.
 */
import { createInterface } from 'node:readline/promises';
import { createTestHarness } from '@chrischall/mcp-utils/test';
import { ChatServiceClient } from '../dist/chatsvc.js';
import { SharePointClient } from '../dist/sharepoint.js';
import { SharePointUploader } from '../dist/file-upload.js';
import { registerSendTools } from '../dist/tools/send.js';

const path = process.argv[2];
if (!path) {
  console.error('usage: node scripts/manual-send-attachment.mjs <absolute path or ~/path of a file to send to 48:notes>');
  process.exit(2);
}
// Always the two-call preview/token flow, whatever the environment says.
process.env.MCP_CONFIRM_MODE = 'ask-user';

const chatsvc = new ChatServiceClient();
const files = new SharePointUploader(new SharePointClient());
const h = await createTestHarness((server) => registerSendTools(server, { chatsvc, files }));
const text = (r) => (r.content ?? []).map((c) => c.text ?? '').join('\n');

try {
  const args = {
    conversation: '48:notes',
    text: `microsoft-teams-mcp attachment check ${new Date().toISOString()}`,
    attachments: [{ path }],
  };
  const first = await h.callTool('teams_send_message', args);
  console.log('--- preview ---\n' + text(first));
  if (first.isError) process.exit(1);
  const { confirmToken } = JSON.parse(text(first));
  if (!confirmToken) throw new Error('no confirmToken in the preview');

  const rl = createInterface({ input: process.stdin, output: process.stdout });
  const answer = (await rl.question('Upload and send this to your notes self-chat? Type "yes": ')).trim();
  rl.close();
  if (answer !== 'yes') {
    console.log('Not sent.');
    process.exit(0);
  }

  const second = await h.callTool('teams_send_message', { ...args, confirmToken });
  console.log('--- result ---\n' + text(second));
  if (second.isError) process.exit(1);

  const result = JSON.parse(text(second));
  const id = result.message_id;
  if (id) {
    const stored = await chatsvc.getMessage('48:notes', id);
    console.log('--- stored properties.files (as Teams kept it) ---');
    console.log(stored?.properties?.files ?? '(none — the file card did not survive: the wire format needs fixing)');
  }
} finally {
  await h.close();
}
