/**
 * Token-only confirmation for `teams_send_message` and `teams_edit_message`.
 *
 * The preview returns a `confirmToken` and a `draftId`. The exact arguments of
 * that preview are kept here, in memory, under the token, so the confirm call
 * can be `{ confirmToken }` alone — nothing to repeat, nothing to mistype, and
 * the message sent is the one previewed (the token still binds the rendered
 * request, so a draft that no longer renders the same is refused as changed).
 * Drafts are single use and lost when the server restarts (the token is then
 * invalid too). They outlive the token, which lasts 10 minutes by default: once
 * it expires, `{ draft_id }` alone previews the same draft again for a fresh
 * token ({@link withRenewal} says so). Renewing only previews; the user approves
 * the new preview like any other.
 */
import { createHash } from 'node:crypto';
import { z } from 'zod';
import { McpToolError } from '@chrischall/mcp-utils';

/** How long a draft can still be renewed. */
const TTL_MS = 24 * 60 * 60_000;
const MAX_DRAFTS = 50;

interface Draft {
  tool: string;
  args: Record<string, unknown>;
  expires: number;
}

const drafts = new Map<string, Draft>();

function sweep(now: number): void {
  for (const [token, d] of drafts) if (d.expires <= now) drafts.delete(token);
  while (drafts.size > MAX_DRAFTS) drafts.delete(drafts.keys().next().value as string);
}

/** Arguments that say how to run a draft, not what is in it. */
const NOT_CONTENT = new Set(['confirmToken', 'draft_id', 'tz']);

const stable = (v: unknown): string =>
  JSON.stringify(v, (_k, x: unknown) =>
    x !== null && typeof x === 'object' && !Array.isArray(x)
      ? Object.fromEntries(Object.entries(x as Record<string, unknown>).sort(([a], [b]) => a.localeCompare(b)))
      : x,
  );

/** `args` without `confirmToken`, `draft_id`, `tz` (how the result is shown, not what is sent) and unset keys. */
export function draftArgs(args: Record<string, unknown>): Record<string, unknown> {
  return Object.fromEntries(Object.entries(args).filter(([k, v]) => !NOT_CONTENT.has(k) && v !== undefined));
}

/** A short stable id for a draft: the same arguments are always the same draft. */
export function draftIdOf(tool: string, args: Record<string, unknown>): string {
  return 'draft_' + createHash('sha256').update(tool + stable(draftArgs(args))).digest('hex').slice(0, 12);
}

/**
 * The arguments to run with. A call carrying `confirmToken` and none of
 * `contentKeys` (the message itself) is a token-only confirmation: the stored
 * draft's arguments are used. One carrying `draft_id` and no token previews
 * that stored draft again. Otherwise `input` is used as given.
 */
export function resolveDraft<T extends Record<string, unknown>>(tool: string, input: T, contentKeys: readonly string[]): T {
  const token = input.confirmToken;
  const confirming = typeof token === 'string' && token !== '';
  const id = typeof input.draft_id === 'string' ? input.draft_id : undefined;
  if (confirming ? contentKeys.some((k) => input[k] !== undefined) : id === undefined) return input;
  sweep(Date.now());
  const d = confirming ? drafts.get(token) : draftById(tool, id);
  if (d === undefined || d.tool !== tool || (id !== undefined && draftIdOf(tool, d.args) !== id)) {
    throw new McpToolError(
      `No stored draft for this ${confirming ? 'confirmToken' : 'draft_id'}: it was already used, is over a day old, or the server restarted since the preview.`,
      { hint: `Call ${tool} again with the whole message, WITHOUT confirmToken or draft_id, for a fresh preview and token.` },
    );
  }
  for (const [k, v] of Object.entries(input)) {
    if (!NOT_CONTENT.has(k) && v !== undefined && stable(v) !== stable(d.args[k])) {
      throw new McpToolError(`${k} differs from the previewed draft (${draftIdOf(tool, d.args)}).`, {
        hint: 'Pass only confirmToken (or only draft_id), or call again without either to preview the changed message.',
      });
    }
  }
  return { ...d.args, ...(input.tz !== undefined ? { tz: input.tz } : {}), ...(confirming ? { confirmToken: token } : {}) } as unknown as T;
}

/** The `confirmToken` a phase-1 gate result carries, if it is one. */
function tokenOf(gate: unknown): string | undefined {
  const text = (gate as { content?: { text?: unknown }[] } | undefined)?.content?.[0]?.text;
  if (typeof text !== 'string') return undefined;
  try {
    const t = (JSON.parse(text) as { confirmToken?: unknown }).confirmToken;
    return typeof t === 'string' ? t : undefined;
  } catch {
    return undefined;
  }
}

/** Keep the previewed `args` under the token `gate` issued (nothing if it issued none). */
export function rememberDraft(tool: string, args: Record<string, unknown>, gate: unknown): void {
  const token = tokenOf(gate);
  if (token === undefined) return;
  const now = Date.now();
  sweep(now);
  drafts.set(token, { tool, args: draftArgs(args), expires: now + TTL_MS });
}

/** The stored draft `id` names, if this tool previewed it. */
function draftById(tool: string, id: string | undefined): Draft | undefined {
  return [...drafts.values()].find((d) => d.tool === tool && draftIdOf(tool, d.args) === id);
}

/** The draft is used up: drop it under every token it was previewed with, so it cannot be renewed and sent twice. */
export function forgetDraft(token: string | undefined): void {
  const used = token !== undefined ? drafts.get(token) : undefined;
  if (used === undefined) return;
  const id = draftIdOf(used.tool, used.args);
  for (const [t, d] of drafts) if (d.tool === used.tool && draftIdOf(d.tool, d.args) === id) drafts.delete(t);
}

/**
 * `gate` unchanged, unless it is an expired token's rejection and the draft is
 * still stored: then it also names the draft and the short call that renews it.
 */
export function withRenewal<T>(tool: string, gate: T, id: string): T {
  const content = (gate as { content?: { type: string; text?: string }[] }).content;
  const text = content?.[0]?.text;
  if (text === undefined || draftById(tool, id) === undefined) return gate;
  let body: Record<string, unknown>;
  try {
    body = JSON.parse(text) as Record<string, unknown>;
  } catch {
    return gate;
  }
  if (body.error !== 'TOKEN_EXPIRED') return gate;
  const renewed = {
    ...body,
    draft_id: id,
    note:
      `Nothing was sent or changed: the confirmToken expired, but the draft is still stored. Call ${tool} with ONLY ` +
      `{ draft_id: "${id}" } for a fresh preview and confirmToken, and ask the user to approve it again.`,
  };
  return { ...gate, content: [{ type: 'text', text: JSON.stringify(renewed, null, 2) }] };
}

/** The preview's plain statement of what has and has not happened, and how to confirm. */
export const draftNote = (id: string): string =>
  `Nothing has been done yet: this is a preview (draftId ${id}). To go ahead with exactly this, call again with ONLY ` +
  'confirmToken (no other arguments needed) once the user approves — the stored draft is used. There is no confirm ' +
  'argument: confirm: true does nothing.';

/** The `draft_id` argument, shared by `teams_send_message` and `teams_edit_message`. */
export const draftIdParam = z
  .string()
  .min(1)
  .optional()
  .describe(
    'Only to renew a preview whose confirmToken expired: the draft_id it showed, with no other argument. Returns a fresh ' +
      'preview and confirmToken for the same stored draft (kept up to a day, until used or the server restarts); it never sends or changes anything.',
  );
