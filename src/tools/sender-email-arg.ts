/**
 * The opt-in `sender_email` argument `teams_list_messages` and
 * `teams_export_messages` share: each message's sender email, looked up in
 * the directory once per sender and cached (`sender-email.ts`).
 */
import { McpToolError } from '@chrischall/mcp-utils';
import { z } from 'zod';
import type { SenderEmails } from '../sender-email.js';

export const senderEmailArg = z
  .boolean()
  .optional()
  .describe(
    "Also give each message the sender's email (senderEmail), looked up in your organisation's directory once per " +
      'sender (cached), by the sender\'s exact MRI — never a namesake. Default false. Uses the directory token ' +
      "teams_get_profile uses; a sender the directory does not list has none.",
  );

export const SENDER_EMAIL_DESCRIPTION =
  ' sender_email: true adds senderEmail to each message whose sender the directory lists (one lookup per sender, ' +
  'cached); if the directory cannot be asked, sender_email_error says why and the messages still come back.';

/** `sender_email` needs the full format (the only one carrying senderMri) and a directory. */
export function assertSenderEmail(senderEmail: boolean | undefined, format: string | undefined, directory: unknown): void {
  if (!senderEmail) return;
  if (format !== undefined && format !== 'full') {
    throw new McpToolError(`sender_email needs format "full" (format "${format}" carries no sender MRI).`, {
      hint: 'Drop format, or drop sender_email.',
    });
  }
  if (directory === undefined) {
    throw new McpToolError('sender_email is unavailable: this server has no directory client.', {
      hint: 'Drop sender_email.',
    });
  }
}

/** What a sender-email pass could not do, as result fields. */
export function senderEmailReport(r: Omit<SenderEmails, 'emails'>): Record<string, unknown> {
  return {
    ...(r.error !== undefined ? { sender_email_error: r.error } : {}),
    ...(r.unresolved !== undefined ? { sender_email_unresolved: r.unresolved } : {}),
  };
}
