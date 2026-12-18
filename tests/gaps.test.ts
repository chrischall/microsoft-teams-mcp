import { describe, expect, it } from 'vitest';
import { renderMessageHtml } from '../src/compose.js';

const md = (text: string, opts = {}) => renderMessageHtml(text, [], 'markdown', opts);
const GAP = '<p>&nbsp;</p>';

describe('paragraph gaps (markdown)', () => {
  it('turns a blank line between two paragraphs into one visible gap, and counts it', () => {
    const r = md('one\n\ntwo\n\nthree');
    expect(r.html).toBe(`<p>one</p>${GAP}<p>two</p>${GAP}<p>three</p>`);
    expect(r.gaps).toBe(2);
  });

  it('never doubles a gap the text already holds', () => {
    const r = md('one\n\n\u00a0\n\ntwo');
    expect(r.html).toBe(`<p>one</p>${GAP}<p>two</p>`);
    expect(r.gaps).toBe(0);
  });

  it('keeps a header line tight to the paragraph under it', () => {
    expect(md('intro\n\n**Head**\n\nbody').html).toBe(`<p>intro</p>${GAP}<p><strong>Head</strong></p><p>body</p>`);
  });

  it('puts a gap above a bold lead-in that follows a list, numbered or bulleted', () => {
    const r = md('1. a\n\n**Diagrams** (two of them)\n\n- b\n\n**Text**, shorter\n\n**Not changed:** the rest');
    expect(r.html).toBe(
      `<ol><li>a</li></ol>${GAP}<p><strong>Diagrams</strong> (two of them)</p><ul><li>b</li></ul>` +
        `${GAP}<p><strong>Text</strong>, shorter</p>${GAP}<p><strong>Not changed:</strong> the rest</p>`,
    );
    expect(r.gaps).toBe(3);
  });

  it('treats a bold line holding a mention as a header', () => {
    const r = renderMessageHtml('- a\n\n**For @Bea**', [{ text: 'Bea', mri: '8:orgid:x' }], 'markdown');
    expect(r.gaps).toBe(1);
  });

  it('adds none inside a code block, and none with headerSpacing: false', () => {
    expect(md('```\na\n\nb\n```').gaps).toBe(0);
    const off = md('one\n\ntwo\n\n**H**', { headerSpacing: false });
    expect(off.html).not.toContain('&nbsp;');
    expect(off.gaps).toBe(0);
  });

  it('turns a paragraph of only &nbsp; into a real gap, but leaves it alone in code', () => {
    const r = md('one\n\n&nbsp;\n\ntwo');
    expect(r.html).toBe(`<p>one</p>${GAP}<p>two</p>`);
    expect(r.warnings).toEqual([]);
    expect(md('```\n&nbsp;\nx\n```').html).toBe('<pre><code>&amp;nbsp;\nx</code></pre>');
    expect(md('```\n\u00a0\nx\n```').html).toBe('<pre><code>\u00a0\nx</code></pre>');
  });
});

describe('literal markup warnings (markdown)', () => {
  it('warns about an HTML entity or tag that will show as typed', () => {
    const { warnings } = md('a &nbsp; b <br> c');
    expect(warnings).toHaveLength(2);
    expect(warnings.join(' ')).toContain('&nbsp;');
    expect(warnings.join(' ')).toContain('<br>');
  });

  it('does not warn about code, link targets, placeholders or a plain ampersand', () => {
    expect(md('`<br> &nbsp;` [x](https://e.example/?a=1&copy;=2) <name> R&D; 1 < 2').warnings).toEqual([]);
    expect(renderMessageHtml('a &nbsp; b', [], 'text').warnings).toEqual([]);
  });
});
