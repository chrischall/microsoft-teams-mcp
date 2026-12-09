/**
 * Reject unknown tool arguments instead of silently dropping them.
 *
 * zod's default object schema strips keys it does not know, so a caller who
 * guesses an argument name (`parentFolderId` for `parent`) gets a result that
 * ignores it and looks fine. {@link strictArgs} wraps a tool registrar so every
 * tool it registers with a raw-shape `inputSchema` is validated as a strict
 * object; an unknown key fails the call, naming it, a close valid name when
 * there is one, and the full list of valid arguments.
 */
import type { McpServer } from '@modelcontextprotocol/server';
import { z } from 'zod';
import type { ToolRegistrar } from '@chrischall/mcp-utils';

/** Levenshtein distance. */
function distance(a: string, b: string): number {
  const row = Array.from({ length: b.length + 1 }, (_, j) => j);
  for (let i = 1; i <= a.length; i++) {
    let prev = row[0];
    row[0] = i;
    for (let j = 1; j <= b.length; j++) {
      const tmp = row[j];
      row[j] = Math.min(row[j] + 1, row[j - 1] + 1, prev + (a[i - 1] === b[j - 1] ? 0 : 1));
      prev = tmp;
    }
  }
  return row[b.length];
}

const norm = (s: string) => s.toLowerCase().replace(/[^a-z0-9]/g, '');

/** The valid argument closest to `unknown`, or undefined when none is plausibly meant. */
export function suggestArgument(unknown: string, valid: readonly string[]): string | undefined {
  const u = norm(unknown);
  if (u === '') return undefined;
  let best: { name: string; score: number } | undefined;
  for (const name of valid) {
    const v = norm(name);
    if (v === '') continue;
    let score = Infinity;
    if (v === u) score = 0;
    else if (u.includes(v) || v.includes(u)) score = 1;
    else {
      const d = distance(u, v);
      if (d <= Math.max(1, Math.floor(Math.max(u.length, v.length) / 3))) score = 1 + d;
    }
    if (score !== Infinity && (best === undefined || score < best.score)) best = { name, score };
  }
  return best?.name;
}

function strictSchema(shape: z.ZodRawShape): z.ZodType {
  const valid = Object.keys(shape);
  return z.strictObject(shape, {
    error: (issue) => {
      if (issue.code !== 'unrecognized_keys') return undefined;
      const keys = issue.keys as string[];
      const suggestions = keys
        .map((k) => [k, suggestArgument(k, valid)] as const)
        .filter((s): s is readonly [string, string] => s[1] !== undefined);
      const did = suggestions.map(([k, s]) => (keys.length > 1 ? `${k} -> ${s}` : s)).join(', ');
      return (
        `unknown argument${keys.length > 1 ? 's' : ''} ${keys.join(', ')}` +
        (did !== '' ? `; did you mean ${did}?` : '') +
        `. Valid arguments: ${valid.join(', ') || '(none)'}.`
      );
    },
  });
}

function isRawShape(v: unknown): v is z.ZodRawShape {
  if (typeof v !== 'object' || v === null) return false;
  if ('_zod' in v || 'safeParse' in v) return false; // already a schema
  return Object.values(v).every((x) => typeof x === 'object' && x !== null && '_zod' in x);
}

type Registrar<D> = ToolRegistrar<D>;

/** Wrap a registrar so the tools it registers reject unknown arguments. */
export function strictArgs<D>(registrar: Registrar<D>): Registrar<D> {
  return (server, deps) => registrar(strictServer(server), deps);
}

/** A view of `server` whose `registerTool` makes raw-shape input schemas strict. */
export function strictServer(server: McpServer): McpServer {
  {
    return new Proxy(server, {
      get(target, prop) {
        if (prop === 'registerTool') {
          return (name: string, config: { inputSchema?: unknown }, cb: unknown) => {
            const next =
              config?.inputSchema !== undefined && isRawShape(config.inputSchema)
                ? { ...config, inputSchema: strictSchema(config.inputSchema) }
                : config;
            return (target.registerTool as (...a: unknown[]) => unknown).call(target, name, next, cb);
          };
        }
        const value = Reflect.get(target, prop, target);
        return typeof value === 'function' ? value.bind(target) : value;
      },
    });
  }
}
