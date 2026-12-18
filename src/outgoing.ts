/**
 * What `teams_send_message` / `teams_edit_message` add to the HTML they send —
 * pure functions, no I/O:
 *
 * - {@link addParagraphGaps}: Teams draws paragraphs tightly, so a blank line
 *   between paragraphs, or above a header, becomes an empty `<p>&nbsp;</p>`.
 * - {@link literalMarkupWarnings}: HTML typed into Markdown, which shows as text.
 * - {@link linkifyKeys}: ticket keys (`DATA-3553`) become `[DATA-3553](url)` links
 *   from `TEAMS_LINK_PATTERNS`, outside code and existing links.
 * - {@link sanitiseOutgoingHtml}: `format: "html"` — an allow-list of tags and
 *   attributes; everything else is dropped, so a caller cannot smuggle script,
 *   images, event handlers or other styles into a post.
 * - {@link tableHtml}: the `table` parameter, as a real `<table>` with a `<th>` row.
 */
import { z } from 'zod';
import { McpToolError, readEnvVar } from '@chrischall/mcp-utils';

/** An empty paragraph Teams keeps as a gap (a bare U+00A0 paragraph is dropped by Markdown). */
export const SPACER = '<p>&nbsp;</p>';

/** Bold text, which may hold a mention span but no second bold run. */
const BOLD = '<strong>(?:(?!</?strong>)[\\s\\S])*</strong>';
/** A paragraph opening with a bold-only line: a header, with or without text under it. */
const HEADER = new RegExp(`^${BOLD}(?:$|<br>)`);
/** A paragraph that is only a bold line: a header for whatever follows it. */
const HEADER_ONLY = new RegExp(`^${BOLD}$`);
/** A paragraph opening with bold: a header, or a lead-in such as `**Scope** (short): …`. */
const BOLD_OPENING = new RegExp(`^${BOLD}`);

/**
 * `html` (rendered Markdown) with one {@link SPACER} wherever the writer left a
 * gap Teams would not draw, and how many were added:
 *
 * - between two paragraphs, except right under a header line, which stays with
 *   the text it heads;
 * - above a header line, or a paragraph opening with bold, after anything else
 *   (a list, a code block).
 *
 * Never at the very top, and never beside a spacer already there, so running it
 * on its own output changes nothing.
 */
export function addParagraphGaps(html: string): { html: string; gaps: number } {
  let out = '';
  let at = 0;
  let gaps = 0;
  let previous: { end: number; body: string } | undefined;
  for (const m of html.matchAll(/<p>([\s\S]*?)<\/p>/g)) {
    const body = m[1];
    const above = previous !== undefined && previous.end === m.index ? previous.body : undefined;
    const spaced = m.index === 0 || m[0] === SPACER || (above !== undefined && `<p>${above}</p>` === SPACER);
    const underHeader = above !== undefined && HEADER_ONLY.test(above);
    const wanted = HEADER.test(body) || (above !== undefined ? !underHeader : BOLD_OPENING.test(body));
    out += html.slice(at, m.index);
    if (!spaced && wanted) {
      out += SPACER;
      gaps++;
    }
    out += m[0];
    at = m.index + m[0].length;
    previous = { end: at, body };
  }
  return { html: out + html.slice(at), gaps };
}

/** Tags worth a warning: ones people type expecting formatting (so `<name>` placeholders are left alone). */
const TYPED_TAG = /&lt;\/?(?:a|b|blockquote|br|code|div|em|font|h[1-6]|hr|i|img|li|ol|p|pre|s|span|strong|sub|sup|table|tbody|td|th|thead|tr|u|ul)(?:\s(?:(?!&gt;)[^<])*)?\/?&gt;/i;
const TYPED_ENTITY = /&amp;(?:nbsp|amp|lt|gt|quot|apos|copy|reg|trade|bull|middot|hellip|mdash|ndash|[lr][sd]quo|[lr]arr|#\d+|#x[0-9a-f]+);/i;

/** What in rendered Markdown will show as typed although it looks like HTML: an entity or a tag, outside code. */
export function literalMarkupWarnings(html: string): string[] {
  const shown = html.replace(/<(pre|code)>[\s\S]*?<\/\1>/g, '').replace(/<[^>]*>/g, '');
  const asTyped = (s: string) => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&');
  const entity = TYPED_ENTITY.exec(shown)?.[0];
  const tag = TYPED_TAG.exec(shown)?.[0];
  return [
    ...(entity !== undefined
      ? [`The HTML entity ${asTyped(entity)} will be shown as text. For a blank gap, put &nbsp; alone in its own paragraph; otherwise type the character itself.`]
      : []),
    ...(tag !== undefined ? [`The HTML tag ${asTyped(tag)} will be shown as text. Use Markdown, or format "html".`] : []),
  ];
}

/* ---------------------------------------------------------------- link patterns */

export const LINK_PATTERNS_ENV = 'TEAMS_LINK_PATTERNS';

export interface LinkPattern {
  /** The compiled, boundary-guarded, global matcher. */
  regex: RegExp;
  /** The URL; `$0` is the whole match and `$1`… its groups (URL-encoded). */
  url: string;
}

const LINK_PATTERNS_FORMAT =
  `${LINK_PATTERNS_ENV} is a JSON array of {"pattern": "<regular expression>", "url": "<https URL; $0 is the match>"}, ` +
  'for example [{"pattern":"(DATA|MSC)-[0-9]+","url":"https://example.atlassian.net/browse/$0"}].';

/**
 * Parse `TEAMS_LINK_PATTERNS` (JSON, see {@link LINK_PATTERNS_FORMAT}); none set is `[]`
 * (the feature is off). A malformed value is an `McpToolError` that says so.
 */
export function parseLinkPatterns(raw: string | undefined): LinkPattern[] {
  if (raw === undefined || raw.trim() === '') return [];
  const bad = (why: string) => new McpToolError(`${LINK_PATTERNS_ENV} is not valid: ${why}`, { hint: LINK_PATTERNS_FORMAT });
  let parsed: unknown;
  try {
    parsed = JSON.parse(raw);
  } catch {
    throw bad('it is not JSON.');
  }
  const list = Array.isArray(parsed) ? parsed : [parsed];
  return list.map((e, i) => {
    const o = e as { pattern?: unknown; url?: unknown } | null;
    if (o === null || typeof o !== 'object' || typeof o.pattern !== 'string' || typeof o.url !== 'string' || o.pattern === '') {
      throw bad(`entry ${i + 1} needs a "pattern" and a "url" string.`);
    }
    if (!/^https?:\/\//i.test(o.url)) throw bad(`entry ${i + 1}: url must start with http:// or https://.`);
    try {
      return { regex: new RegExp(`(?<![\\p{L}\\p{N}_-])(?:${o.pattern})(?![\\p{L}\\p{N}_-])`, 'gu'), url: o.url };
    } catch {
      throw bad(`entry ${i + 1}: "${o.pattern}" is not a regular expression.`);
    }
  });
}

/** The configured patterns, read on each call so a restart is not needed to see the setting. */
export function linkPatternsFromEnv(env: NodeJS.ProcessEnv = process.env): LinkPattern[] {
  return parseLinkPatterns(readEnvVar(LINK_PATTERNS_ENV, { env }));
}

/** Fenced code, inline code, existing Markdown links and bare URLs: never linkified. */
const NO_LINK = /```[\s\S]*?(?:```|$)|`[^`\n]*`|!?\[[^\]\n]*\]\([^)\n]*\)|\b(?:https?:\/\/|www\.)\S+|<[^>\n]+>/giu;

/** Markdown `src` with each pattern's matches as `[match](url)`, outside code and links. */
export function linkifyKeys(src: string, patterns: readonly LinkPattern[]): string {
  if (patterns.length === 0) return src;
  const skip = [...src.matchAll(NO_LINK)].map((m) => [m.index, m.index + m[0].length] as const);
  let out = '';
  let at = 0;
  const flush = (to: number) => {
    let seg = src.slice(at, to);
    for (const p of patterns) {
      seg = seg.replace(p.regex, (...a) => {
        const groups = a.slice(0, a.findIndex((x) => typeof x === 'number'));
        const url = p.url.replace(/\$(\d)/g, (_w, n: string) => encodeURIComponent(groups[Number(n)] ?? ''));
        return `[${groups[0]}](${url})`;
      });
    }
    out += seg;
    at = to;
  };
  for (const [s, e] of skip) {
    flush(s);
    out += src.slice(s, e);
    at = e;
  }
  flush(src.length);
  return out;
}

/* ------------------------------------------------------------------- HTML input */

const ALLOWED_TAGS = new Set(['table', 'thead', 'tbody', 'tr', 'th', 'td', 'a', 'strong', 'em', 'br', 'p', 'ul', 'ol', 'li']);
const VOID_TAGS = new Set(['br']);
/** Tags whose content is dropped with them. */
const DROP_WITH_CONTENT = new Set(['script', 'style', 'iframe', 'object', 'embed', 'head', 'title', 'template', 'noscript']);
const COLOUR_VALUE = /^(?:#[0-9a-f]{3,8}|[a-z]{3,20}|(?:rgb|hsl)a?\([\d\s,.%/deg]+\))$/i;

/** `color` and `background-color` declarations of a style attribute; the rest is dropped. */
function safeStyle(style: string): string {
  const keep: string[] = [];
  for (const decl of style.split(';')) {
    const i = decl.indexOf(':');
    if (i < 0) continue;
    const prop = decl.slice(0, i).trim().toLowerCase();
    const value = decl.slice(i + 1).trim();
    if ((prop === 'color' || prop === 'background-color') && COLOUR_VALUE.test(value)) keep.push(`${prop}:${value}`);
  }
  return keep.join(';');
}

const escapeAttr = (s: string): string => s.replace(/&(?!(?:#\d+|#x[0-9a-f]+|[a-z][a-z0-9]+);)/gi, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

/** Text between tags: entities kept, a stray `& < >` escaped, U+00A0 written as `&nbsp;`. */
const escapeText = (s: string): string =>
  s
    .replace(/&(?!(?:#\d+|#x[0-9a-f]+|[a-z][a-z0-9]+);)/gi, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/ /g, '&nbsp;');

function attributesOf(tag: string, raw: string): string {
  const out: string[] = [];
  const attr = /([a-zA-Z][\w:-]*)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'>]+)))?/g;
  for (const m of raw.matchAll(attr)) {
    const name = m[1].toLowerCase();
    const value = (m[2] ?? m[3] ?? m[4] ?? '').trim();
    if (name === 'style') {
      const s = safeStyle(value);
      if (s !== '') out.push(`style="${s}"`);
    } else if (name === 'href' && tag === 'a' && /^(?:https?:\/\/|mailto:)/i.test(value)) {
      out.push(`href="${escapeAttr(value)}"`);
    } else if (name === 'colspan' && (tag === 'td' || tag === 'th') && /^\d{1,2}$/.test(value) && Number(value) >= 1) {
      out.push(`colspan="${Number(value)}"`);
    }
  }
  return out.length > 0 ? ' ' + out.join(' ') : '';
}

/**
 * `html` reduced to the allow-list: tags table, thead, tbody, tr, th, td, a,
 * strong, em, br, p, ul, ol, li; attributes `href` (http, https, mailto) on a,
 * `colspan` on td/th, and `style` limited to `color` and `background-color`.
 * Any other tag is dropped (its text kept; script/style/iframe… with their
 * content), unclosed tags are closed, stray closers are dropped. Never throws.
 */
export function sanitiseOutgoingHtml(html: string): string {
  const token = /<!--[\s\S]*?-->|<\/?([a-zA-Z][a-zA-Z0-9]*)((?:"[^"]*"|'[^']*'|[^>"'])*)>|[<>]/g;
  const stack: string[] = [];
  let out = '';
  let at = 0;
  for (let m = token.exec(html); m !== null; m = token.exec(html)) {
    out += escapeText(html.slice(at, m.index));
    at = token.lastIndex;
    const name = m[1]?.toLowerCase();
    if (name === undefined) {
      if (m[0] === '<') out += '&lt;';
      else if (m[0] === '>') out += '&gt;';
      continue; // a comment
    }
    const closing = m[0].startsWith('</');
    if (!closing && DROP_WITH_CONTENT.has(name)) {
      const end = new RegExp(`</${name}\\s*>`, 'i');
      const rest = html.slice(at);
      const found = end.exec(rest);
      token.lastIndex = at = found ? at + found.index + found[0].length : html.length;
      continue;
    }
    if (!ALLOWED_TAGS.has(name)) continue;
    if (closing) {
      const i = stack.lastIndexOf(name);
      if (i < 0) continue;
      while (stack.length > i) out += `</${stack.pop()}>`;
    } else if (VOID_TAGS.has(name)) {
      out += `<${name}>`;
    } else {
      stack.push(name);
      out += `<${name}${attributesOf(name, m[2] ?? '')}>`;
    }
  }
  out += escapeText(html.slice(at));
  while (stack.length > 0) out += `</${stack.pop()}>`;
  return out;
}

/* ------------------------------------------------------------------------ table */

const cellSchema = z.union([
  z.string(),
  z.object({
    text: z.string(),
    href: z.string().optional().describe('A link for the cell: http(s):// or mailto:.'),
    color: z.string().optional().describe('Text colour: a name (red), #rrggbb or rgb(…).'),
  }),
]);

export const tableParam = z
  .object({
    headers: z.array(z.string()).min(1).max(20).describe('The header row: each is a <th> cell (bold in Teams).'),
    rows: z.array(z.array(cellSchema).max(20)).max(200).describe('Body rows; each cell is its text, or {text, href?, color?}.'),
    colspanRows: z
      .array(
        z.object({
          afterRow: z.number().int().min(0).describe('Placed after this many body rows (0 = before the first).'),
          text: z.string(),
          color: z.string().optional(),
        }),
      )
      .max(20)
      .optional()
      .describe('Full-width rows (e.g. a "cut line"), each one cell spanning every column.'),
  })
  .optional()
  .describe(
    'A table appended after text, as a real <table> with a <th> header row. Text is escaped. ' +
      'Same shape on the Outlook server. May be passed without text.',
  );

export type TableSpec = NonNullable<z.infer<typeof tableParam>>;

function checkedColor(color: string | undefined): string {
  if (color === undefined) return '';
  if (!COLOUR_VALUE.test(color.trim())) {
    throw new McpToolError(`"${color}" is not a colour a table cell may use.`, { hint: 'Use a name (red), #rrggbb or rgb(r,g,b).' });
  }
  return ` style="color:${color.trim()}"`;
}

const cellText = (s: string): string => escapeText(s).replace(/\r?\n/g, '<br>');

/** `spec` as a `<table>` with a `<thead>` of `<th>` cells and a `<tbody>`. */
export function tableHtml(spec: TableSpec): string {
  const cols = spec.headers.length;
  const cell = (c: string | { text: string; href?: string; color?: string }): string => {
    const o = typeof c === 'string' ? { text: c } : c;
    let inner = cellText(o.text);
    if (o.href !== undefined) {
      if (!/^(?:https?:\/\/|mailto:)/i.test(o.href.trim())) {
        throw new McpToolError(`Table cell link "${o.href}" must start with http://, https:// or mailto:.`, { kind: 'unknown' });
      }
      inner = `<a href="${escapeAttr(o.href.trim())}">${inner}</a>`;
    }
    return `<td${checkedColor(o.color)}>${inner}</td>`;
  };
  const span = (afterRow: number): string =>
    (spec.colspanRows ?? [])
      .filter((r) => r.afterRow === afterRow)
      .map((r) => `<tr><td colspan="${cols}"${checkedColor(r.color)}>${cellText(r.text)}</td></tr>`)
      .join('');
  let body = span(0);
  spec.rows.forEach((row, i) => {
    body += `<tr>${row.map(cell).join('')}</tr>${span(i + 1)}`;
  });
  return (
    `<table><thead><tr>${spec.headers.map((h) => `<th>${cellText(h)}</th>`).join('')}</tr></thead>` + `<tbody>${body}</tbody></table>`
  );
}
