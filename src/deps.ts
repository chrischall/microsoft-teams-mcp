/**
 * What every tool registrar receives: the one long-lived client, built ONCE in
 * `index.ts` (see the note there on why never inside a registrar).
 *
 * - `chatsvc` — the chat-service REST client every tool reads and writes
 *   through, the Activity feed included (the bridge is touched only to capture
 *   its token).
 * - `sharepoint` — the SharePoint download client `teams_get_attachment` uses
 *   to fetch a shared file's contents (a separate, short-lived SharePoint
 *   token, good on every SharePoint host, distinct from chatsvc's; the bridge is touched only to capture it).
 * - `substrate` — the Microsoft Substrate search client `teams_search_messages`
 *   uses first (a third token, captured on demand off the Teams tab's own search
 *   request; the tool falls back to scanning the chat service without it), and
 *   the directory `teams_add_chat_members` / `teams_remove_chat_members` /
 *   `teams_create_chat` / `teams_create_group_chat` look a person up in when no one in the user's chats matches (same token),
 *   and the source of `teams_get_profile`'s cards and `sender_email`'s addresses.
 * - `recap` — the meeting-recap client `teams_get_meeting_recap` reads Teams'
 *   Recap tab through (a fourth token, captured on demand when a Recap tab opens).
 *
 * - `files` — the attachment uploader `teams_send_message` / `teams_edit_message`
 *   use: the SharePoint token again, for writes.
 *
 * Registrars take a `Pick` of what they actually use, so tests stub only that.
 */
import type { ChatServiceClient } from './chatsvc.js';
import type { SharePointClient } from './sharepoint.js';
import type { SubstrateSearch } from './substrate.js';
import type { RecapReader } from './recap.js';
import type { AttachmentUploader } from './file-upload.js';

export interface TeamsDeps {
  chatsvc: ChatServiceClient;
  sharepoint: SharePointClient;
  substrate: SubstrateSearch;
  recap: RecapReader;
  /**
   * Uploads a message's attached files to OneDrive / the channel's SharePoint
   * folder and shares them (`file-upload.ts`), through `sharepoint`'s token.
   */
  files: AttachmentUploader;
}
