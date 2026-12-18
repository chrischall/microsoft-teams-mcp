/**
 * The query of `teams_search_messages`, read the way the Teams search box reads
 * it: words, `"quoted phrases"`, `OR`, and the operators below. An operator is
 * applied or refused, never searched for as a word: `is:Messages` matched
 * literally finds nothing and looks like an answer.
 */
import { McpToolError } from '@chrischall/mcp-utils';

export interface SearchQuery {
  /** The query without its operators. */
  words: string;
  from?: string;
  in?: string;
  /** Epoch ms, inclusive. */
  after?: number;
  /** Epoch ms, exclusive. */
  before?: number;
}

const OPERATORS = 'is:Messages, from:, in:, after: and before:';

const bad = (message: string, hint: string) => new McpToolError(message, { kind: 'unknown', hint });

/** A date or date-time, as epoch ms. A bare date, or a time with no zone, is read as UTC. */
function dateOf(name: string, value: string): number {
  const iso = /^\d{4}-\d\d-\d\d(?:T[\d:.]+(?:Z|[+-]\d\d:?\d\d)?)?$/i.test(value);
  const zoned = /T.*(?:Z|[+-]\d\d:?\d\d)$/i.test(value);
  const at = iso ? Date.parse(value.includes('T') && !zoned ? `${value}Z` : value) : NaN;
  if (Number.isNaN(at)) throw bad(`${name}:${value} is not a date.`, `Write it as ${name}:2026-04-01 (UTC), or a full ISO 8601 date-time.`);
  return at;
}

/**
 * Split `query` into its words and its operators.
 *
 * @throws {McpToolError} for an unknown `word:value`, a bad or repeated operator, or no words at all.
 */
export function parseSearchQuery(query: string): SearchQuery {
  const out: SearchQuery = { words: '' };
  const words: string[] = [];
  const once = (name: 'from' | 'in' | 'after' | 'before') => {
    if (out[name] !== undefined) throw bad(`${name}: is given twice.`, 'Pass it once, or run one search per value.');
  };
  for (const [token] of query.matchAll(/[a-z]+:"[^"]*"|"[^"]*"|\S+/gi)) {
    const m = /^([a-z]{2,}):(.*)$/i.exec(token);
    const name = m?.[1].toLowerCase() ?? '';
    const value = (m?.[2] ?? '').replace(/^"|"$/g, '').trim();
    const known = ['is', 'from', 'in', 'after', 'before'].includes(name);
    // A link is not an operator, nor is a word that only ends in a colon.
    if (m === null || value.startsWith('//') || (value === '' && !known)) {
      words.push(token);
      continue;
    }
    if (value === '') throw bad(`${name}: needs a value right after the colon.`, `For example ${name === 'is' ? 'is:Messages' : `${name}:${name === 'from' ? '"Ada Example"' : name === 'in' ? 'DevOps' : '2026-04-01'}`}.`);
    if (name === 'is') {
      if (!/^messages?$/i.test(value)) throw bad(`is:${value} is not supported: this tool finds messages only.`, `The operators it reads are ${OPERATORS}.`);
    } else if (name === 'from' || name === 'in') {
      once(name);
      out[name] = value;
    } else if (name === 'after' || name === 'before') {
      once(name);
      out[name] = dateOf(name, value);
    } else {
      throw bad(`${m[1]}: is not a search operator this tool knows.`, `It reads ${OPERATORS}. To search for the text itself, quote it: "${token.replace(/"/g, '')}".`);
    }
  }
  out.words = words.join(' ');
  if (queryGroups(out.words).length === 0) throw bad('The query has no word to search for.', 'Add at least one word beside the operators.');
  return out;
}

interface Term {
  text: string;
  phrase: boolean;
}

/** The query's terms, lowercased: every group must match, by any one of its terms (those `OR` joins). */
export function queryGroups(words: string): Term[][] {
  const groups: Term[][] = [];
  let joining = false;
  for (const [, phrase, word] of words.matchAll(/"([^"]*)"|(\S+)/g)) {
    if (word === 'OR') {
      joining = groups.length > 0;
      continue;
    }
    const text = (phrase ?? word).replace(/"/g, '').trim().toLowerCase();
    if (text === '') continue;
    const term = { text, phrase: phrase !== undefined };
    if (joining) groups[groups.length - 1].push(term);
    else groups.push([term]);
    joining = false;
  }
  return groups;
}

/** A word less a common English ending, so `reviews` and `deployed` find `review` and `deploy`; at least 4 letters stay. */
function stem(word: string): string {
  if (!/^[a-z]+$/.test(word) || word.endsWith('ss')) return word;
  return /^([a-z]{4,}?)(?:ing|ed|es|s)$/.exec(word)?.[1] ?? word;
}

const termIn = (haystack: string, t: Term): boolean => haystack.includes(t.phrase ? t.text : stem(t.text));

/**
 * Whether a message matches: every group is found in what it says (`own`) or
 * where it was said (`place`), and at least one in `own` — else every message
 * of a channel named "Deploy" would match `deploy`.
 */
export function matchesGroups(groups: Term[][], own: string, place = ''): boolean {
  if (groups.length === 0) return false;
  const mine = own.toLowerCase();
  const where = place.toLowerCase();
  let inOwn = false;
  for (const g of groups) {
    if (g.some((t) => termIn(mine, t))) inOwn = true;
    else if (!g.some((t) => termIn(where, t))) return false;
  }
  return inOwn;
}

/** How well a message matches, for `sort: "relevance"`: the words together, then in the subject, then as typed. */
export function relevance(groups: Term[][], subject: string, text: string): number {
  const s = subject.toLowerCase();
  const b = text.toLowerCase();
  const together = groups.map((g) => g[0].text).join(' ');
  let score = groups.length > 1 ? (s.includes(together) ? 10 : 0) + (b.includes(together) ? 5 : 0) : 0;
  for (const g of groups) {
    if (g.some((t) => termIn(s, t))) score += 3;
    if (g.some((t) => b.includes(t.text))) score += 1;
  }
  return score;
}
