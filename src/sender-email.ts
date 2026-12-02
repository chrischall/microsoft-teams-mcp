/**
 * Sender email addresses for `teams_list_messages` and
 * `teams_export_messages` (opt-in `sender_email`).
 *
 * A chat-service message names its sender by display name and MRI only (the
 * MRI is the end of its `from` URL), never by address. So the address comes
 * from the directory (Substrate people suggestions, `substrate.ts`, with the
 * token the directory lookup already captures): the sender's display name is
 * searched and the entry with EXACTLY the sender's MRI gives its email (else
 * UPN). A namesake with another MRI is never taken.
 *
 * One lookup per distinct sender, never per message, and each answer — a
 * miss included — is cached in memory (an hour by default, a bounded number
 * of entries) so a later read or export part asks nothing again. A directory
 * failure is reported once and cached as nothing, so the next call retries.
 */
import { mapWithConcurrency, McpToolError } from '@chrischall/mcp-utils';
import type { SubstrateSearch } from './substrate.js';

/** New senders one call looks up; the rest are counted as unresolved. */
export const MAX_SENDER_LOOKUPS = 50;

const DEFAULT_TTL_MS = 60 * 60 * 1000;
const MAX_ENTRIES = 2000;
const CONCURRENCY = 4;
/** Suggestions asked per name: enough to hold namesakes. */
const SUGGESTIONS = 10;

const ORGID = /^8:orgid:(\S+)$/i;

export interface SenderRef {
  mri: string;
  name: string;
}

export interface SenderEmails {
  /** By lower-cased MRI. */
  emails: Map<string, string>;
  /** Senders left without a lookup because the call's cap was reached. */
  unresolved?: number;
  /** Why the directory could not be asked, once. */
  error?: { error: string; hint?: string };
}

type Directory = Pick<SubstrateSearch, 'suggestPeople'>;

export class SenderEmailResolver {
  readonly #directory: Directory;
  readonly #ttlMs: number;
  readonly #now: () => number;
  readonly #cache = new Map<string, { email?: string; at: number }>();

  constructor(directory: Directory, opts: { ttlMs?: number; now?: () => number } = {}) {
    this.#directory = directory;
    this.#ttlMs = opts.ttlMs ?? DEFAULT_TTL_MS;
    this.#now = opts.now ?? Date.now;
  }

  #cached(key: string): { email?: string } | undefined {
    const hit = this.#cache.get(key);
    if (hit === undefined) return undefined;
    if (this.#now() - hit.at > this.#ttlMs) {
      this.#cache.delete(key);
      return undefined;
    }
    return hit;
  }

  #remember(key: string, email: string | undefined): void {
    if (this.#cache.size >= MAX_ENTRIES) this.#cache.delete(this.#cache.keys().next().value!);
    this.#cache.set(key, { ...(email !== undefined ? { email } : {}), at: this.#now() });
  }

  async resolve(senders: readonly SenderRef[]): Promise<SenderEmails> {
    const emails = new Map<string, string>();
    const todo: SenderRef[] = [];
    const seen = new Set<string>();
    for (const s of senders) {
      const key = s.mri.toLowerCase();
      if (seen.has(key) || !ORGID.test(s.mri)) continue;
      seen.add(key);
      const hit = this.#cached(key);
      if (hit === undefined) todo.push(s);
      else if (hit.email !== undefined) emails.set(key, hit.email);
    }
    const now = todo.slice(0, MAX_SENDER_LOOKUPS);
    const unresolved = todo.length - now.length;

    let error: SenderEmails['error'];
    await mapWithConcurrency(now, CONCURRENCY, async (s) => {
      if (error !== undefined) return;
      const key = s.mri.toLowerCase();
      const name = s.name.trim();
      const text = name === '' || name.toLowerCase() === key ? ORGID.exec(s.mri)![1] : name;
      try {
        const people = await this.#directory.suggestPeople(text, { size: SUGGESTIONS });
        const p = people.find((x) => x.mri.toLowerCase() === key);
        const email = p?.email ?? p?.upn;
        this.#remember(key, email);
        if (email !== undefined) emails.set(key, email);
      } catch (err) {
        error ??= {
          error: `Sender emails could not be looked up: ${err instanceof Error ? err.message : String(err)}`,
          hint:
            (err instanceof McpToolError ? err.hint : undefined) ??
            'Run any search in the Teams search box of a signed-in Teams tab, then retry (that is what lets this ' +
              'server capture the token it searches the directory with).',
        };
      }
    });
    return { emails, ...(unresolved > 0 ? { unresolved } : {}), ...(error !== undefined ? { error } : {}) };
  }
}

const resolvers = new WeakMap<Directory, SenderEmailResolver>();

/** The one resolver (and so the one cache) per directory client. */
export function senderEmailResolver(directory: Directory): SenderEmailResolver {
  let r = resolvers.get(directory);
  if (r === undefined) {
    r = new SenderEmailResolver(directory);
    resolvers.set(directory, r);
  }
  return r;
}

type Visit = (m: Record<string, unknown> & { senderMri: string; sender: string }) => void;

/** Every message object (one with a string `senderMri` and `sender`) anywhere in `value`. */
function walk(value: unknown, visit: Visit): void {
  if (Array.isArray(value)) {
    for (const v of value) walk(v, visit);
    return;
  }
  if (value === null || typeof value !== 'object') return;
  const o = value as Record<string, unknown>;
  if (typeof o.senderMri === 'string' && typeof o.sender === 'string') visit(o as Parameters<Visit>[0]);
  for (const v of Object.values(o)) if (v !== null && typeof v === 'object') walk(v, visit);
}

/** The distinct senders of the messages in `value`, first appearance first. */
export function collectSenders(value: unknown): SenderRef[] {
  const out = new Map<string, SenderRef>();
  walk(value, (m) => {
    const key = m.senderMri.toLowerCase();
    if (!out.has(key)) out.set(key, { mri: m.senderMri, name: m.sender });
  });
  return [...out.values()];
}

/** Set `senderEmail` on each message in `value` whose sender has one in `emails`. Mutates. */
export function addSenderEmails(value: unknown, emails: ReadonlyMap<string, string>): void {
  walk(value, (m) => {
    const email = emails.get(m.senderMri.toLowerCase());
    if (email !== undefined) m.senderEmail = email;
  });
}

/**
 * Resolve and set the sender emails of every message in `value` (mutating
 * it); what could not be done comes back to be reported beside the result.
 */
export async function withSenderEmails(directory: Directory, value: unknown): Promise<Omit<SenderEmails, 'emails'>> {
  const { emails, ...rest } = await senderEmailResolver(directory).resolve(collectSenders(value));
  addSenderEmails(value, emails);
  return rest;
}
