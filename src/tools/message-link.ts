/**
 * Teams message links: `https://teams.microsoft.com/l/message/<conversationId>/<messageId>`
 * (the conversation id URL-encoded) and a query saying what kind of place it is:
 * `?context={"contextType":"chat"}` for a chat, `?parentMessageId=<rootId>` for a
 * channel. The query is not optional. Live (2026-12-23), a chat link without its
 * context opened whichever chat was last shown, and a channel reply without its
 * root opened the channel with "Unable to find the message".
 * Every message a read returns carries one as `webUrl`, and a pasted one is
 * accepted wherever a `conversation` is.
 */

import { CHANNEL_ID } from './mention-check.js';

const BASE = 'https://teams.microsoft.com/l/message';

const CHAT_CONTEXT = `context=${encodeURIComponent(JSON.stringify({ contextType: 'chat' }))}`;

/**
 * The link that opens a message in Teams. `rootId` is the post a channel reply
 * answers; a root post names itself, as Teams' own "Copy link" does.
 */
export function messageWebUrl(conversationId: string, messageId: string, rootId: string = messageId): string {
  const query = CHANNEL_ID.test(conversationId) ? `parentMessageId=${rootId}` : CHAT_CONTEXT;
  return `${BASE}/${encodeURIComponent(conversationId)}/${messageId}?${query}`;
}

export interface MessageLink {
  conversation: string;
  messageId: string;
}

/** The conversation and message a Teams message link names, or `undefined` when `input` is not one. */
export function parseMessageLink(input: string): MessageLink | undefined {
  const m = /^https:\/\/teams\.(?:microsoft\.com|cloud\.microsoft)\/l\/message\/([^/?#]+)\/(\d+)(?:[/?#].*)?$/i.exec(input.trim());
  if (m === null) return undefined;
  try {
    return { conversation: decodeURIComponent(m[1]), messageId: m[2] };
  } catch {
    return undefined;
  }
}

/** `input` as a conversation argument: the conversation id of a message link, else `input` unchanged. */
export function conversationOfLink(input: string): string {
  return parseMessageLink(input)?.conversation ?? input;
}
