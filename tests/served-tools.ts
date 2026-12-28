// The full served tool surface, registered against a stub client, for tests
// that assert on what `tools/list` actually publishes (annotations, inputSchema
// and _meta included — mcp-utils' listRegisteredTools).
import { listRegisteredTools } from '@chrischall/mcp-utils/test';
import type { McpServer } from '@modelcontextprotocol/server';
import type { ChatServiceClient } from '../src/chatsvc.js';
import type { SharePointClient } from '../src/sharepoint.js';
import { registerChatTools } from '../src/tools/chat.js';
import { registerChannelTools } from '../src/tools/channels.js';
import { registerConversationTools } from '../src/tools/conversation.js';
import { registerUnreadTools } from '../src/tools/unread.js';
import { registerChangesTools } from '../src/tools/changes.js';
import { registerAttachmentTools } from '../src/tools/attachment.js';
import { registerSendTools } from '../src/tools/send.js';
import { registerReactTools } from '../src/tools/react.js';
import { registerEditTools } from '../src/tools/edit.js';
import { registerDeleteTools } from '../src/tools/delete.js';
import { registerMarkReadTools } from '../src/tools/markread.js';
import { registerGroupChatTools } from '../src/tools/group-chat.js';
import { registerOneOnOneTools } from '../src/tools/one-on-one.js';
import { registerActivityTools } from '../src/tools/activity.js';
import { registerSearchTools } from '../src/tools/search.js';
import { registerHealthcheckTool } from '../src/tools/healthcheck.js';
import { registerTokenStatusTool } from '../src/tools/token-status.js';
import { registerExportTools } from '../src/tools/export.js';
import { registerTranscriptTools } from '../src/tools/transcript.js';
import { registerRecordingsTools } from '../src/tools/recordings.js';
import { registerRecapTools } from '../src/tools/recap.js';
import { registerMeetingChatTools } from '../src/tools/meeting-chat.js';
import { registerUploadSlotTools } from '../src/tools/upload-slots.js';
import { registerProfileTools } from '../src/tools/profile.js';
import { registerChatMembersTools } from '../src/tools/chat-members.js';
import { strictServer } from '../src/strict-args.js';
import type { AttachmentUploader } from '../src/file-upload.js';

export async function servedTools() {
  const deps = {
    chatsvc: { listConversations: async () => [], meMri: async () => '8:orgid:x' } as unknown as ChatServiceClient,
    substrate: {
      isConfigured: () => false,
      searchMessages: async () => ({ results: [], moreAvailable: false, unmapped: 0 }),
      suggestPeople: async () => [],
    },
    recap: { isConfigured: () => false, readCollabObject: async () => [] },
    files: { upload: async () => { throw new Error('unused'); }, share: async () => {} } as AttachmentUploader,
    sharepoint: { downloadFile: async () => ({ mimeType: '', data: Buffer.alloc(0), size: 0 }) } as unknown as SharePointClient,
  };

  return listRegisteredTools((rawServer: McpServer) => {
    const server = strictServer(rawServer);
    registerChatTools(server, deps);
    registerChannelTools(server, deps);
    registerConversationTools(server, deps);
    registerUnreadTools(server, deps);
    registerChangesTools(server, deps);
    registerAttachmentTools(server, deps);
    registerSendTools(server, deps);
    registerReactTools(server, deps);
    registerEditTools(server, deps);
    registerDeleteTools(server, deps);
    registerMarkReadTools(server, deps);
    registerOneOnOneTools(server, deps);
    registerGroupChatTools(server, deps);
    registerChatMembersTools(server, deps);
    registerActivityTools(server, deps);
    registerSearchTools(server, deps);
    registerHealthcheckTool(server, deps);
    registerTokenStatusTool(server, deps);
    registerExportTools(server, deps);
    registerTranscriptTools(server, deps);
    registerRecordingsTools(server, deps);
    registerRecapTools(server, deps);
    registerMeetingChatTools(server, deps);
    registerProfileTools(server, deps);
    registerUploadSlotTools(server);
  });
}
