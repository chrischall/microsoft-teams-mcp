/**
 * Token-only confirmation for `teams_send_message` and `teams_edit_message`.
 *
 * The preview returns a `confirmToken` and a `draftId`. The exact arguments of
 * that preview are kept here, in memory, under the token, so the confirm call
 * can be `{ confirmToken }` alone — nothing to repeat, nothing to mistype, and
 * the message sent is the one previewed (the token still binds the rendered
 * request, so a draft that no longer renders the same is refused as changed).
 * Drafts live as long as the token (15 minutes), are single use, and are lost
 * when the server restarts (the token is then invalid too).
 */
import { createHash } from 'node:crypto';
import { McpToolError } from '@chrischall/mcp-utils';

const TTL_MS = 15 * 60_000;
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

const stable = (v: unknown): string =>
  JSON.stringify(v, (_k, x: unknown) =>
    x !== null && typeof x === 'object' && !Array.isArray(x)
      ? Object.fromEntries(Object.entries(x as Record<string, unknown>).sort(([a], [b]) => a.localeCompare(b)))
      : x,
  );

/** `args` without `confirmToken`, `tz` (how the result is shown, not what is sent) and unset keys. */
export function draftArgs(args: Record<string, unknown>): Record<string, unknown> {
  return Object.fromEntries(Object.entries(args).filter(([k, v]) => k !== 'confirmToken' && k !== 'tz' && v !== undefined));
}

/** A short stable id for a draft: the same arguments are always the same draft. */
export function draftIdOf(tool: string, args: Record<string, unknown>): string {
  return 'draft_' + createHash('sha256').update(tool + stable(draftArgs(args))).digest('hex').slice(0, 12);
}

/**
 * The arguments to run with. A call carrying `confirmToken` and none of
 * `contentKeys` (the message itself) is a token-only confirmation: the stored
 * draft's arguments are used. Otherwise `input` is used as given.
 */
export function resolveDraft<T extends Record<string, unknown>>(tool: string, input: T, contentKeys: readonly string[]): T {
  const token = input.confirmToken;
  if (typeof token !== 'string' || token === '' || contentKeys.some((k) => input[k] !== undefined)) return input;
  sweep(Date.now());
  const d = drafts.get(token);
  if (d === undefined || d.tool !== tool) {
    throw new McpToolError(
      'No stored draft for this confirmToken: it expired, was already used, or the server restarted since the preview.',
      { hint: `Call ${tool} again WITHOUT confirmToken for a fresh preview and token.` },
    );
  }
  for (const [k, v] of Object.entries(input)) {
    if (k !== 'confirmToken' && k !== 'tz' && v !== undefined && stable(v) !== stable(d.args[k])) {
      throw new McpToolError(`${k} differs from the previewed draft (${draftIdOf(tool, d.args)}).`, {
        hint: 'Confirm with only confirmToken, or call again without confirmToken to preview the changed message.',
      });
    }
  }
  return { ...d.args, ...(input.tz !== undefined ? { tz: input.tz } : {}), confirmToken: token } as unknown as T;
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

/** The draft is used up: drop it. */
export function forgetDraft(token: string | undefined): void {
  if (token !== undefined) drafts.delete(token);
}

/** The preview's plain statement of what has and has not happened, and how to confirm. */
export const draftNote = (id: string): string =>
  `Nothing has been done yet: this is a preview (draftId ${id}). To go ahead with exactly this, call again with ONLY ` +
  'confirmToken (no other arguments needed) once the user approves — the stored draft is used. There is no confirm ' +
  'argument: confirm: true does nothing.';
