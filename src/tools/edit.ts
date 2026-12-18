/**
 * `teams_edit_message` — replace the text of one of the signed-in user's own
 * messages, in plain text or Markdown, through the chat-service API
 * (`PUT …/messages/{id}`).
 *
 * Only the user's own, undeleted, person-written messages can be edited: the
 * tool reads the message first and refuses anything else before any preview.
 * A quote-reply keeps its quote (the quote block and `qtdMsgs`), so an edit
 * changes only what the user wrote. Gated by `confirmWrite` like every write:
 * the preview shows the current text, the new text and the exact HTML that
 * will replace it. Everyone in the conversation sees the edit, and the old
 * text cannot be brought back by this MCP, so it is declared destructive; the
 * same edit twice leaves the same message, so it is idempotent.
 *
 * After the write the message is read back: `verified` says whether it now
 * reads as the edit.
 */
import type { McpServer } from '@modelcontextprotocol/server';
import { z } from 'zod';
import {
  CONFIRM_FLOW_SENTENCE,
  CONFIRM_INJECTION_RULE,
  confirmTokenParam,
  confirmWrite,
  McpToolError,
  toolAnnotations,
} from '@chrischall/mcp-utils';
import type { RawMessage } from '../chatsvc.js';
import type { TeamsDeps } from '../deps.js';
import { mentionsProperty, renderMessageHtml } from '../compose.js';
import { htmlToText, isDeleted, SELF_CHAT } from '../model.js';
import { mentionsOf, sanitiseHtml } from '../rich.js';
import { ownMessage, writeAndReadBack } from './own-message.js';
import { wrapApiError } from './errors.js';
import { formatParam, headerSpacingParam, memberNames, mentionArg, once, resolveMentions, resolveTarget, tableParam, unmatchedNote } from './send.js';
import { draftIdOf, draftIdParam, draftNote, forgetDraft, rememberDraft, resolveDraft, withRenewal } from './draft.js';
import { linkPatternsFromEnv, LINK_PATTERNS_ENV } from '../outgoing.js';
import { actionTime, resolveTimeZone, tzArg } from './timezone.js';
import { checkMentions, mentionScope } from './mention-check.js';
import { recentSenders } from './people.js';
import { untrustedField, untrustedResult, UNTRUSTED_DESCRIPTION_SUFFIX } from './untrusted.js';
import { workMeta } from './hints.js';
import { attachmentsParam } from '../attachments.js';
import { attachmentResult, deliverAttachments, mergedFilesProperty, planAttachments, type AttachOptions } from './attach.js';

const TOOL = 'teams_edit_message';

/** The arguments that make up the new message (a confirm call with none of them is token-only). */
const EDIT_CONTENT_KEYS = ['text', 'table', 'attachments', 'mentions', 'format', 'header_spacing'] as const;

/** A quote-reply's quote block, as Teams (and `compose.quoteHtml`) put it at the start of the body. */
const QUOTE_BLOCK = /^\s*(<blockquote\b[^>]*schema\.skype\.com\/Reply[^>]*>[\s\S]*?<\/blockquote\s*>)/i;

/** The quote block a quote-reply starts with, kept through an edit; `''` for none. */
export function quotePrefix(content: string): string {
  return QUOTE_BLOCK.exec(content)?.[1] ?? '';
}

/** Whether `m` reads as the edit: its text is the text of `content`. */
const readsAs = (m: RawMessage | undefined, content: string): boolean =>
  m !== undefined && htmlToText(m.content ?? '') === htmlToText(content);

/** A block-level tag, open or close: whitespace beside one never shows. */
const BLOCK_TAG = /\s*(<\/?(?:p|div|ol|ul|li|pre|blockquote|table|thead|tbody|tr|td|th|h[1-6])>)\s*/g;

/**
 * Whether two bodies are the same message: Teams stores what it is sent with
 * `\r\n` around block elements (between them, and between an item's text and
 * a list nested in it), so compare them sanitised, without the whitespace
 * beside block tags.
 */
export function sameBody(a: string, b: string): boolean {
  const norm = (h: string) => sanitiseHtml(h).replace(BLOCK_TAG, '$1').trim();
  return norm(a) === norm(b);
}

export function registerEditTools(
  server: McpServer,
  { chatsvc, ...attach }: Pick<TeamsDeps, 'chatsvc'> & AttachOptions,
): void {
  server.registerTool(
    TOOL,
    {
      title: 'Edit a Teams message',
      description:
        'Replace the text of one of your own messages in any chat or channel. conversation is an id or name as ' +
        'for teams_list_messages; message_id comes from teams_list_messages and must be a message you sent ' +
        "(someone else's, a deleted one or a system event is refused). text replaces the whole message: plain " +
        'text by default, or Markdown with format "markdown" (as teams_send_message reads it). mentions ' +
        '@-mention people (or the channel or its team) as in teams_send_message, and the preview checks them the same ' +
        'way: an "@name" no mention covers is listed as unmatched_mentions above the text (not refused), with ' +
        'mentions_summary and, per mention, its type, name and whether the person is in the conversation. A quote-reply keeps its quote. Text that renders exactly as ' +
        'the message already does, mentioning the same people, changes nothing (status "unchanged"). Everyone in the conversation sees the ' +
        'message marked edited. The result says whether reading the message back shows the edit (verified); ' +
        'status "unknown" means Teams did not confirm it and the read-back did not show it — check the message ' +
        `before retrying. conversation "${SELF_CHAT}" (or "notes" / "self") is the user's own notes self-chat — ` +
        'use it to try this tool. attachments adds files to the message as file cards (kept beside any it already has), ' +
        'uploaded and shared exactly as teams_send_message does; the edit is never made without them. ' +
        'format "html", table and header_spacing work as in teams_send_message (header spacers are never added twice: the text ' +
        `is re-rendered whole), ticket keys are auto-linked in markdown when ${LINK_PATTERNS_ENV} is set, and mentions accept ` +
        'person "everyone" / "channel"; "all" is refused. The result gives time (UTC, when the edit was made), time_local (tz, ' +
        'else TEAMS_TIME_ZONE), conversation_id and mentions_resolved. ' +
        'An edit NEVER happens on the first call, whatever flags are passed (there is no confirm argument; confirm: true does ' +
        'nothing): the first call returns status "confirmation-required" with the preview, a draftId and a confirmToken and ' +
        'changes nothing. After the user approves, call again with ONLY { confirmToken } — the previewed draft is stored and applied exactly. ' +
        'A confirmToken that expired is renewed with ONLY { draft_id }: a fresh preview of the same draft. ' +
        CONFIRM_FLOW_SENTENCE +
        ' The preview shows the conversation, the current text, the new text and the final html that will replace it. ' +
        CONFIRM_INJECTION_RULE +
        UNTRUSTED_DESCRIPTION_SUFFIX,
      annotations: toolAnnotations({ readOnly: false, destructive: true, idempotent: true, openWorld: true }),
      _meta: workMeta('change', { aliases: ['edit', 'edit message', 'fix my message', 'correct', 'reword', 'update message'] }),
      inputSchema: {
        conversation: z
          .string()
          .min(1)
          .optional()
          .describe(
            `The conversation id (or "${SELF_CHAT}" — also by the name "notes" or "self" — for the self-chat), ` +
              "or a case-insensitive substring of the chat title, channel name, team name or an untitled chat's participant names. " +
              'Required, except when confirming with only confirmToken.',
          ),
        message_id: z.string().min(1).optional().describe('The message to edit — one you sent — as teams_list_messages lists it. Required, except when confirming with only confirmToken.'),
        text: z
          .string()
          .min(1)
          .optional()
          .describe('The whole new message: plain text (newlines kept, :key: shortcodes become emoji), or Markdown with format "markdown". Required (or table), except when confirming with only confirmToken.'),
        format: formatParam,
        header_spacing: headerSpacingParam,
        table: tableParam,
        tz: tzArg,
        mentions: z.array(mentionArg).max(20).optional().describe('People to @-mention in text.'),
        attachments: attachmentsParam,
        draft_id: draftIdParam,
        confirmToken: confirmTokenParam,
      },
    },
    async (input, ctx) => {
      try {
        const args = resolveDraft(TOOL, input, EDIT_CONTENT_KEYS);
        const { conversation, message_id, text: givenText, format = 'text', header_spacing, table, tz, mentions, attachments, confirmToken } = args;
        if (conversation === undefined || message_id === undefined) {
          throw new McpToolError('Pass conversation and message_id (or confirm a previewed draft with only confirmToken).', { kind: 'unknown' });
        }
        if (givenText === undefined && table === undefined) {
          throw new McpToolError('Pass text (the whole new message) or a table.', { kind: 'unknown' });
        }
        resolveTimeZone(tz); // a bad TEAMS_TIME_ZONE fails here, before anything is changed
        const draftId = draftIdOf(TOOL, args);
        const text = givenText ?? '';
        const me = await chatsvc.meMri();
        const target = await resolveTarget(chatsvc, conversation, me, 'edit a message in');
        const original = await ownMessage(chatsvc, target.id, message_id, me, 'edit');
        if (isDeleted(original)) {
          throw new McpToolError(`Message ${message_id} has been deleted, so it cannot be edited.`, {
            hint: 'Send a new message instead (teams_send_message).',
          });
        }
        const before = original.content ?? '';
        // Every file is read, vetted and hashed on BOTH calls; nothing is uploaded here.
        const plan = attachments !== undefined ? await planAttachments(chatsvc, attach, target, attachments, me) : undefined;

        const senders = once(() => recentSenders(chatsvc, target.id));
        const scope = await mentionScope(chatsvc, me, target, mentions ?? []);
        const people = await resolveMentions(chatsvc, target.id, mentions ?? [], {
          scope,
          senders,
          members: memberNames(chatsvc, me, target),
          target,
        });
        const rendered = renderMessageHtml(
          text,
          people.map((p) => p.target),
          format,
          { headerSpacing: header_spacing, linkPatterns: linkPatternsFromEnv(), table },
        );
        const content = quotePrefix(before) + rendered.html;
        // A mention span names only who it shows, so the people are compared too.
        const mentionedNow = rendered.mentions.map((m) => m.mri.toLowerCase());
        const mentionedBefore = mentionsOf(original.properties?.mentions).map((m) => m.mri.toLowerCase());
        if (plan === undefined && sameBody(content, before) && mentionedNow.join('\n') === mentionedBefore.join('\n')) {
          return untrustedResult({ status: 'unchanged', conversation: target, message_id });
        }

        const checked = await checkMentions(chatsvc, {
          target,
          me,
          text,
          mentions: people.map((p, i) => ({ ...p, name_in_text: mentions![i].name_in_text })),
          scope,
          senders,
        });

        const qtdMsgs = original.properties?.qtdMsgs;
        const body = {
          content,
          messagetype: 'RichText/Html',
          contenttype: 'text',
          amsreferences: [] as string[],
          properties: {
            mentions: rendered.mentions.length > 0 ? mentionsProperty(rendered.mentions) : '[]',
            ...(typeof qtdMsgs === 'string' && quotePrefix(before) !== '' ? { qtdMsgs } : {}),
            ...(plan !== undefined ? { files: mergedFilesProperty(original.properties?.files, []) } : {}),
          } as Record<string, string>,
        };
        const path = `/users/ME/conversations/${encodeURIComponent(target.id)}/messages/${encodeURIComponent(message_id)}`;

        const gate = await confirmWrite(ctx, {
          tool: TOOL,
          action: 'chat.edit_message',
          message: 'Review and confirm this edit before it replaces your Teams message:',
          // The title is someone else's text: JSON-quoted so it cannot break out of its quotes.
          summary:
            `Edit your message ${message_id} in ${target.kind} ${JSON.stringify(target.title)}` +
            (plan ? `, adding ${plan.files.length} attached file${plan.files.length === 1 ? '' : 's'}` : '') +
            unmatchedNote(checked.unmatched),
          account: me,
          target: `${target.id}/${message_id}`,
          request: { method: 'PUT', path, body },
          preview: {
            conversation: untrustedField(target),
            message_id,
            // The user's own text, but a quote-reply's quote is someone else's.
            current_text: untrustedField(htmlToText(before)),
            // Mention warnings sit ABOVE the new text, where they are read first.
            ...checked.above,
            ...(rendered.warnings.length > 0 ? { warnings: rendered.warnings } : {}),
            text,
            format,
            // The final HTML as it will be stored: spacers, links and tables show here.
            html: content,
            ...(format === 'markdown' ? { gaps_applied: rendered.gaps } : {}),
            draft_id: draftId,
            confirm_note: draftNote(draftId),
            ...(people.length > 0 ? { mentions: untrustedField(checked.mentions) } : {}),
            ...(plan ? { ...plan.preview, note: 'properties.files gets the new file cards once the files are uploaded.' } : {}),
          },
          confirmToken,
        });
        if (gate) {
          rememberDraft(TOOL, args, gate);
          return withRenewal(TOOL, gate, draftId);
        }
        forgetDraft(confirmToken);

        // Confirmed: upload and share every file first; any failure throws, so
        // the edit is never made without its files.
        const uploaded = plan ? await deliverAttachments(attach, plan) : [];
        if (uploaded.length > 0) body.properties.files = mergedFilesProperty(original.properties?.files, uploaded);

        const { status, ...settled } = await writeAndReadBack(
          () => chatsvc.editMessage(target.id, message_id, body),
          () => chatsvc.getMessage(target.id, message_id),
          (m) => readsAs(m, content),
          'edit',
          'the new text',
        );
        const files = plan ? await attachmentResult(plan, uploaded, status === 'done') : {};
        return untrustedResult({
          status: status === 'done' ? 'edited' : 'unknown',
          conversation: target,
          conversation_id: target.id,
          message_id,
          ...actionTime(new Date().toISOString(), tz),
          ...(checked.mentions.length > 0 ? { mentions_resolved: checked.mentions } : {}),
          ...files,
          ...settled,
        });
      } catch (err) {
        throw wrapApiError(err, 'edit the message');
      }
    },
  );
}
