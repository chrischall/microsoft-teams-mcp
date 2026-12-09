/**
 * Teams message links: `https://teams.microsoft.com/l/message/<conversationId>/<messageId>`
 * (the conversation id URL-encoded, optional `?tenantId=…&context=…` after).
 * Every message a read returns carries one as `webUrl`, and a pasted one is
 * accepted wherever a `conversation` is.
 */

const BASE = 'https://teams.microsoft.com/l/message';

/** The link to a message: its conversation id (encoded) and its id. */
export function messageWebUrl(conversationId: string, messageId: string): string {
  return `${BASE}/${encodeURIComponent(conversationId)}/${messageId}`;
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
