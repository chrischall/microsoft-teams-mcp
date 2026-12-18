import { describe, expect, it } from 'vitest';
import { renderMessageHtml } from '../src/compose.js';
import { addParagraphGaps, linkifyKeys, parseLinkPatterns, sanitiseOutgoingHtml, tableHtml } from '../src/outgoing.js';

const RECAP = 'Intro line.\n\n**What we covered**\n\n- one\n- two\n\n**Next**\nfoo';

describe('header spacers', () => {
  it('puts a spacer paragraph above each bold-only header after other content', () => {
    const { html } = renderMessageHtml(RECAP, [], 'markdown');
    expect(html).toBe(
      '<p>Intro line.</p><p>&nbsp;</p><p><strong>What we covered</strong></p><ul><li>one</li><li>two</li></ul>' +
        '<p>&nbsp;</p><p><strong>Next</strong><br>foo</p>',
    );
  });

  it('adds none at the very top of the message', () => {
    expect(renderMessageHtml('**Top**\n\nbody', [], 'markdown').html).toBe('<p><strong>Top</strong></p><p>body</p>');
  });

  it('is off with headerSpacing: false', () => {
    expect(renderMessageHtml(RECAP, [], 'markdown', { headerSpacing: false }).html).not.toContain('&nbsp;');
  });

  it('never doubles an existing spacer (re-editing, or a U+00A0 line in the source)', () => {
    const once = addParagraphGaps('<p>a</p><p><strong>H</strong></p>').html;
    expect(addParagraphGaps(once)).toEqual({ html: once, gaps: 0 });
    const html = renderMessageHtml('a\n\n \n\n**H**', [], 'markdown').html;
    expect(html).toBe('<p>a</p><p>&nbsp;</p><p><strong>H</strong></p>');
  });

  it('keeps a U+00A0-only paragraph instead of stripping it', () => {
    expect(renderMessageHtml('a\n\n \n\nb', [], 'markdown').html).toBe('<p>a</p><p>&nbsp;</p><p>b</p>');
  });

  it('leaves plain text alone', () => {
    expect(renderMessageHtml('**a**', [], 'text').html).toBe('<p>**a**</p>');
  });
});

describe('ticket-key links', () => {
  const patterns = parseLinkPatterns(JSON.stringify([{ pattern: '(?:DATA|MSC)-[0-9]+', url: 'https://j.example/browse/$0' }]));

  it('links keys in markdown text', () => {
    expect(renderMessageHtml('See DATA-3553 and MSC-9.', [], 'markdown', { linkPatterns: patterns }).html).toBe(
      '<p>See <a href="https://j.example/browse/DATA-3553">DATA-3553</a> and <a href="https://j.example/browse/MSC-9">MSC-9</a>.</p>',
    );
  });

  it('skips code spans, code blocks, existing links and URLs', () => {
    const src = '`DATA-1` [DATA-2](https://x.example) https://y.example/DATA-3\n\n```\nDATA-4\n```\nDATA-5';
    expect(linkifyKeys(src, patterns)).toBe(
      '`DATA-1` [DATA-2](https://x.example) https://y.example/DATA-3\n\n```\nDATA-4\n```\n[DATA-5](https://j.example/browse/DATA-5)',
    );
  });

  it('does not match inside a longer word', () => {
    expect(linkifyKeys('XDATA-1 DATA-1x', patterns)).toBe('XDATA-1 DATA-1x');
  });

  it('is off by default', () => {
    expect(parseLinkPatterns(undefined)).toEqual([]);
    expect(renderMessageHtml('DATA-1', [], 'markdown').html).toBe('<p>DATA-1</p>');
  });

  it('rejects a malformed setting by name', () => {
    expect(() => parseLinkPatterns('nope')).toThrow(/TEAMS_LINK_PATTERNS/);
    expect(() => parseLinkPatterns('[{"pattern":"(","url":"https://x"}]')).toThrow(/regular expression/);
    expect(() => parseLinkPatterns('[{"pattern":"A","url":"javascript:x"}]')).toThrow(/http/);
  });
});

describe('html format', () => {
  it('keeps tables, links, colspan and colour styles', () => {
    const html =
      '<table><thead><tr><th>Key</th></tr></thead><tbody><tr><td colspan="2" style="color:red;background-color:#fee;position:fixed">' +
      '<a href="https://j.example/A-1">A-1</a> <strong>x</strong> <em>y</em></td></tr></tbody></table><p> </p>';
    expect(renderMessageHtml(html, [], 'html').html).toBe(
      '<table><thead><tr><th>Key</th></tr></thead><tbody><tr><td colspan="2" style="color:red;background-color:#fee">' +
        '<a href="https://j.example/A-1">A-1</a> <strong>x</strong> <em>y</em></td></tr></tbody></table><p>&nbsp;</p>',
    );
  });

  it('drops scripts, handlers, images, javascript links and other styles', () => {
    const out = sanitiseOutgoingHtml(
      '<p onclick="x()">a<script>alert(1)</script><img src=x><a href="javascript:alert(1)" style="font-size:99px">b</a></p>',
    );
    expect(out).toBe('<p>a<a>b</a></p>');
  });

  it('escapes stray markup and closes what is left open', () => {
    expect(sanitiseOutgoingHtml('<p>1 < 2 & 3 &amp; 4<ul><li>x')).toBe('<p>1 &lt; 2 &amp; 3 &amp; 4<ul><li>x</li></ul></p>');
  });

  it('refuses mentions (they cannot be placed in HTML)', () => {
    expect(() => renderMessageHtml('<p>@Sam</p>', [{ text: 'Sam', mri: '8:orgid:x' }], 'html')).toThrow(/html/);
  });
});

describe('table', () => {
  it('renders a real table with a th row, links, colours and a colspan cut line', () => {
    const html = tableHtml({
      headers: ['Rank', 'Epic'],
      rows: [
        ['1', { text: 'DATA-1', href: 'https://j.example/DATA-1' }],
        ['2', 'A & B'],
      ],
      colspanRows: [{ afterRow: 1, text: 'CUT LINE', color: 'red' }],
    });
    expect(html).toBe(
      '<table><thead><tr><th>Rank</th><th>Epic</th></tr></thead><tbody>' +
        '<tr><td>1</td><td><a href="https://j.example/DATA-1">DATA-1</a></td></tr>' +
        '<tr><td colspan="2" style="color:red">CUT LINE</td></tr>' +
        '<tr><td>2</td><td>A &amp; B</td></tr></tbody></table>',
    );
  });

  it('is appended after the text', () => {
    const { html } = renderMessageHtml('hi', [], 'text', { table: { headers: ['a'], rows: [['b']] } });
    expect(html).toBe('<p>hi</p><table><thead><tr><th>a</th></tr></thead><tbody><tr><td>b</td></tr></tbody></table>');
  });

  it('rejects an unsafe colour or link', () => {
    expect(() => tableHtml({ headers: ['a'], rows: [[{ text: 'x', color: 'red;position:fixed' }]] })).toThrow(/colour/);
    expect(() => tableHtml({ headers: ['a'], rows: [[{ text: 'x', href: 'javascript:1' }]] })).toThrow(/http/);
  });
});
