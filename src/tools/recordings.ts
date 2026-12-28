/**
 * `teams_list_recordings` — every transcribed meeting recording posted since a
 * time, across every chat and channel, in one call: what a sync asks to learn
 * which transcripts are new, instead of trying `teams_get_transcript` on each
 * chat.
 *
 * One listing nominates the conversations that changed since then
 * (`lastChangeMs` — a channel reply shows only in `lastUpdatedMessageId`), and
 * each is read back to it (`readFrom`), a few at a time, for its recording
 * messages (`transcript.ts`). Only the chat-service token is used.
 *
 * A recording's message can change after it is posted. Live (2026-12-28, 14
 * days, 38 recordings): each had ONE message naming its object, already with
 * its transcript, and 16 of them changed minutes to days later (a reaction
 * moves `version` too, so why cannot be told). Should a transcript be added by
 * such a change, going by arrival alone would miss it, so a recording posted
 * before `since` but changed after it is listed too, marked
 * `posted_before_since`: a sync that dedupes on `recording_id` loses nothing.
 *
 * Nothing is cut silently: a `limit` names the conversations it cut, a
 * conversation too busy to read back to `since` is in `incomplete`, and hidden
 * channels left unread are counted.
 */
import type { McpServer } from '@modelcontextprotocol/server';
import { z } from 'zod';
import { mapWithConcurrency, McpToolError, throwIfCancelled, toolAnnotations } from '@chrischall/mcp-utils';
import type { TeamsDeps } from '../deps.js';
import { changedMs, conversationSummary, lastChangeMs, type ConversationSummary } from '../model.js';
import { listRecordings, type Recording } from '../transcript.js';
import { isUnreachable } from './confirm.js';
import { wrapApiError } from './errors.js';
import { FROM_MAX_RAW, readFrom } from './from.js';
import { workMeta } from './hints.js';
import { includeHiddenArg } from './listing.js';
import { enrichTitles } from './titles.js';
import { untrustedResult, UNTRUSTED_DESCRIPTION_SUFFIX } from './untrusted.js';

const DEFAULT_RECORDINGS = 200;
const MAX_RECORDINGS = 1000;

/** Conversations read at once. */
const READ_CONCURRENCY = 4;

/** An ISO 8601 time as epoch ms; one with no zone is UTC, not this machine's local time. */
function timeArg(name: string, value: string): number {
  const zoned = /T\d{2}:\d{2}(:\d{2}(\.\d+)?)?$/.test(value) ? `${value}Z` : value;
  const t = /^\d{4}-\d{2}-\d{2}/.test(value) ? Date.parse(zoned) : NaN;
  if (Number.isNaN(t)) {
    throw new McpToolError(`${name} "${value}" is not an ISO 8601 time.`, {
      hint: 'Pass a UTC time such as 2026-10-01T00:00:00Z.',
    });
  }
  return t;
}

/** How a row names its conversation: the id first, as `teams_get_transcript` takes it. */
function named(s: ConversationSummary) {
  return { conversation: s.id, title: s.title, kind: s.kind, ...(s.team !== undefined ? { team: s.team } : {}) };
}

interface Found {
  recording: Recording;
  /** The recording message's last change (epoch ms). */
  changed: number;
}

interface ReadResult {
  found: Found[];
  /** Set when the read ran out of depth before `since`: how far back it got (epoch ms). */
  reachedMs?: number;
}

async function readRecordings(chatsvc: TeamsDeps['chatsvc'], id: string, since: number, until: number): Promise<ReadResult> {
  const { messages, reachedMs } = await readFrom(chatsvc, id, since);
  const changed = new Map(messages.map((m) => [m.id, changedMs(m)] as const));
  const found = listRecordings(messages.filter((m) => Number(m.id) <= until)).map((recording) => ({
    recording,
    changed: changed.get(recording.message_id)!,
  }));
  return { found, ...(reachedMs !== undefined ? { reachedMs } : {}) };
}

export function registerRecordingsTools(server: McpServer, { chatsvc }: Pick<TeamsDeps, 'chatsvc'>): void {
  server.registerTool(
    'teams_list_recordings',
    {
      title: 'List Teams meeting recordings',
      description:
        'List every transcribed meeting recording posted since a time, across all chats and channels (scheduled ' +
        'meetings, channel meetings and unscheduled calls), oldest first — to find new transcripts without ' +
        'trying each chat. Each row has conversation (id), title, kind, recording_id, time, recording_title, duration ' +
        'and play_url; pass its conversation and recording_id unchanged to teams_get_transcript for the text. ' +
        'time is when Teams posted the recording, which is after the meeting ended, so a meeting that ended before ' +
        'since is listed when its recording was posted after it. A recording posted before since but changed after ' +
        'it is listed too, with posted_before_since: true and changed_time (its transcript may be new, or someone only ' +
        'reacted to it). A recording with no transcript yet is left out. To sync, pass a since an hour or so ' +
        "before the previous call's fetched_at and dedupe on recording_id. A conversation with no recording is " +
        'simply not listed; one whose read failed is in errors (retry with the same since), and one gone or no longer readable ' +
        '(404/403) is counted in skipped_unreachable. Nothing is cut silently: truncated names the conversations limit ' +
        `cut, incomplete those with over ${FROM_MAX_RAW} messages since then (read_back_to says how far the read got), and ` +
        'hidden_channels_not_read counts the hidden channels include_hidden would read. Reads every conversation ' +
        'active since then, so a since weeks back can take a minute. Does not mark anything read. ' +
        UNTRUSTED_DESCRIPTION_SUFFIX,
      annotations: toolAnnotations({ readOnly: true, openWorld: true }),
      _meta: workMeta('lookup', { aliases: ['recordings', 'meeting recordings', 'new transcripts', 'recorded meetings'] }),
      inputSchema: {
        since: z
          .string()
          .min(1)
          .describe('Recordings posted at or after this ISO 8601 time (e.g. 2026-10-01T00:00:00Z; no zone means UTC).'),
        until: z
          .string()
          .min(1)
          .optional()
          .describe('Only recordings posted at or before this ISO 8601 time. Default: now.'),
        include_hidden: includeHiddenArg.describe(
          'Also read every channel hidden in Teams (default false: Teams stops updating their listing, so one is ' +
            'read only when the listing shows it changed).',
        ),
        limit: z
          .number()
          .int()
          .min(1)
          .max(MAX_RECORDINGS)
          .optional()
          .describe(`Maximum recordings to return, oldest kept (default ${DEFAULT_RECORDINGS}, max ${MAX_RECORDINGS}).`),
      },
    },
    async ({ since, until, include_hidden, limit }) => {
      try {
        const now = Date.now();
        const from = timeArg('since', since);
        const to = until !== undefined ? timeArg('until', until) : now;
        if (to < from) throw new McpToolError('until is before since.', { hint: 'Pass an until later than since.' });

        const [raw, me] = await Promise.all([chatsvc.listConversations(), chatsvc.meMri()]);
        const candidates: ConversationSummary[] = [];
        let hiddenNotRead = 0;
        for (const c of raw) {
          const summary = conversationSummary(c, me, raw);
          if ((lastChangeMs(c) ?? 0) >= from || (summary.hidden === true && include_hidden === true)) candidates.push(summary);
          else if (summary.hidden === true) hiddenNotRead++;
        }

        const results = await mapWithConcurrency(candidates, READ_CONCURRENCY, async (s): Promise<ReadResult | { error: unknown }> => {
          throwIfCancelled();
          try {
            return await readRecordings(chatsvc, s.id, from, to);
          } catch (error) {
            return { error };
          }
        });
        throwIfCancelled();

        const rows: { index: number; found: Found }[] = [];
        const failed: { index: number; error: unknown }[] = [];
        const short: { index: number; reachedMs: number }[] = [];
        let skipped_unreachable = 0;
        let conversations_read = 0;
        results.forEach((r, index) => {
          if ('error' in r) {
            if (isUnreachable(r.error)) skipped_unreachable++;
            else failed.push({ index, error: r.error });
            return;
          }
          conversations_read++;
          rows.push(...r.found.map((found) => ({ index, found })));
          if (r.reachedMs !== undefined) short.push({ index, reachedMs: r.reachedMs });
        });
        // Every read failed: a failure of the call (a revoked token, a rate limit), not of one conversation.
        if (failed.length > 0 && conversations_read === 0) throw failed[0].error;
        rows.sort((a, b) => Number(a.found.recording.message_id) - Number(b.found.recording.message_id));

        // Only the conversations the result names are titled: an untitled chat's title costs a read.
        const indexes = [...new Set([...rows, ...failed, ...short].map((x) => x.index))];
        const titled = await enrichTitles(chatsvc, raw, me, indexes.map((i) => candidates[i]));
        const names = new Map(indexes.map((i, n) => [i, named(titled[n])] as const));

        const shown = rows.slice(0, limit ?? DEFAULT_RECORDINGS);
        const omitted = new Map<number, number>();
        for (const { index } of rows.slice(shown.length)) omitted.set(index, (omitted.get(index) ?? 0) + 1);

        return untrustedResult({
          since: new Date(from).toISOString(),
          until: new Date(to).toISOString(),
          recordings: shown.map(({ index, found: { recording: r, changed } }) => ({
            ...names.get(index)!,
            recording_id: r.message_id,
            time: r.time,
            ...(r.title !== undefined ? { recording_title: r.title } : {}),
            ...(r.duration !== undefined ? { duration: r.duration } : {}),
            ...(r.play_url !== undefined ? { play_url: r.play_url } : {}),
            ...(Number(r.message_id) < from
              ? { posted_before_since: true as const, changed_time: new Date(changed).toISOString() }
              : {}),
          })),
          ...(omitted.size > 0
            ? {
                truncated: {
                  total: rows.length,
                  returned: shown.length,
                  conversations: [...omitted].map(([index, n]) => ({ ...names.get(index)!, omitted: n })),
                  hint: `Only the oldest ${shown.length} of ${rows.length} were returned; pass a larger limit (max ${MAX_RECORDINGS}) or an earlier until.`,
                },
              }
            : {}),
          ...(short.length > 0
            ? { incomplete: short.map((s) => ({ ...names.get(s.index)!, read_back_to: new Date(s.reachedMs).toISOString() })) }
            : {}),
          ...(failed.length > 0
            ? {
                errors: failed.map((f) => ({
                  ...names.get(f.index)!,
                  error: wrapApiError(f.error, 'read this conversation').message,
                })),
              }
            : {}),
          conversations_read,
          skipped_unreachable,
          ...(hiddenNotRead > 0 ? { hidden_channels_not_read: hiddenNotRead } : {}),
          fetched_at: new Date(now).toISOString(),
        });
      } catch (err) {
        throw wrapApiError(err, 'list the recordings');
      }
    },
  );
}
