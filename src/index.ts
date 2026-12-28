#!/usr/bin/env node
import { runMcp, loadDotenvSafely, type ToolRegistrar } from '@chrischall/mcp-utils';
import { VERSION } from './version.js';
import { ChatServiceClient } from './chatsvc.js';
import { SharePointClient } from './sharepoint.js';
import { SubstrateClient } from './substrate.js';
import { RecapClient } from './recap.js';
import type { TeamsDeps } from './deps.js';
import { strictArgs } from './strict-args.js';
import { registerChatTools } from './tools/chat.js';
import { registerChannelTools } from './tools/channels.js';
import { registerConversationTools } from './tools/conversation.js';
import { registerUnreadTools } from './tools/unread.js';
import { registerChangesTools } from './tools/changes.js';
import { registerAttachmentTools } from './tools/attachment.js';
import { registerSendTools } from './tools/send.js';
import { registerReactTools } from './tools/react.js';
import { registerEditTools } from './tools/edit.js';
import { registerDeleteTools } from './tools/delete.js';
import { registerMarkReadTools } from './tools/markread.js';
import { registerGroupChatTools } from './tools/group-chat.js';
import { registerOneOnOneTools } from './tools/one-on-one.js';
import { registerActivityTools } from './tools/activity.js';
import { registerSearchTools } from './tools/search.js';
import { registerHealthcheckTool } from './tools/healthcheck.js';
import { registerTokenStatusTool } from './tools/token-status.js';
import { registerExportTools } from './tools/export.js';
import { registerTranscriptTools } from './tools/transcript.js';
import { registerRecordingsTools } from './tools/recordings.js';
import { registerRecapTools } from './tools/recap.js';
import { registerMeetingChatTools } from './tools/meeting-chat.js';
import { registerUploadSlotTools } from './tools/upload-slots.js';
import { registerProfileTools } from './tools/profile.js';
import { registerChatMembersTools } from './tools/chat-members.js';
import { SharePointUploader } from './file-upload.js';

loadDotenvSafely();

/**
 * Built HERE, in the caller, not inside a registrar — see office-outlook-mcp
 * for the full rationale (`runMcp` builds a server instance per served
 * connection, so anything built inside a registrar would be rebuilt). For
 * this MCP a second `ChatServiceClient` would mean a second token capture.
 * `SharePointClient` holds its own SharePoint token manager, so the same reason
 * applies — build it once, here, beside the chat-service client — and so does
 * `SubstrateClient`, which holds the search token, and `RecapClient`, which
 * holds the meeting-recap token.
 */
const sharepoint = new SharePointClient();
const deps: TeamsDeps = {
  chatsvc: new ChatServiceClient(),
  sharepoint,
  substrate: new SubstrateClient(),
  recap: new RecapClient(),
  // Uploads attachments through the same SharePoint token manager.
  files: new SharePointUploader(sharepoint),
};

await runMcp({
  name: 'microsoft-teams-mcp',
  version: VERSION,
  banner:
    '[microsoft-teams-mcp] This project was developed and is maintained by AI. Use at your own discretion.',
  deps,
  tools: [
    registerChatTools,
    registerChannelTools,
    registerConversationTools,
    registerUnreadTools,
    registerChangesTools,
    registerAttachmentTools,
    registerSendTools,
    registerEditTools,
    registerDeleteTools,
    registerReactTools,
    registerMarkReadTools,
    registerOneOnOneTools,
    registerGroupChatTools,
    registerChatMembersTools,
    registerActivityTools,
    registerSearchTools,
    registerExportTools,
    registerTranscriptTools,
    registerRecordingsTools,
    registerRecapTools,
    registerMeetingChatTools,
    registerProfileTools,
    registerUploadSlotTools,
    registerHealthcheckTool,
    registerTokenStatusTool,
    // Every tool rejects an argument it does not declare (naming it and the valid ones).
  ].map((register) => strictArgs(register as ToolRegistrar<TeamsDeps>)),
});
