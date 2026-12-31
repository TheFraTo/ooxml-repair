import { defaultMaxNodes } from '../src/xml.js';
import { describe, expect, test } from 'vitest';
import { parseXml, serializeXml, XmlLimitError } from '../src/xml.js';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const recover = (xml: string) => {
  const doc = parseXml(xml);
  return { out: serializeXml(doc), codes: doc.problems.map((p) => p.code), doc };
};

describe('well-formed XML', () => {
  test('survives a round trip unchanged', () => {
    const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:p ${W} a="1 &amp; 2 &lt;"><!-- c --><w:t xml:space="preserve"> a &amp; b &lt; c </w:t><w:br/></w:p>`;
    const { out, codes } = recover(xml);
    expect(codes).toEqual([]);
    expect(out).toBe(xml);
  });

  test('resolves namespaces by scope, not by prefix', () => {
    const { doc } = recover('<a xmlns="urn:1"><b xmlns="urn:2"/><x:c xmlns:x="urn:3" x:d="1" e="2"/></a>');
    const [b, c] = doc.root.children as any[];
    expect([doc.root.ns, b.ns, c.ns, c.attrs[1].ns, c.attrs[2].ns]).toEqual(['urn:1', 'urn:2', 'urn:3', 'urn:3', '']);
  });

  test('keeps character references that whitespace normalisation would destroy', () => {
    const { out } = recover('<a b="x&#10;y">z&#13;</a>');
    expect(out).toBe('<a b="x&#10;y">z&#13;</a>');
  });

  test('reads CDATA as text', () => {
    const { out, codes } = recover('<a><![CDATA[1 < 2 & 3]]></a>');
    expect(codes).toEqual([]);
    expect(out).toBe('<a>1 &lt; 2 &amp; 3</a>');
  });
});

describe('recoverable XML', () => {
  test.each([
    ['bare ampersand', '<a>Q&A & more</a>', 'unescaped-ampersand', '<a>Q&amp;A &amp; more</a>'],
    ['bare ampersand in an attribute', '<a u="x?a=1&b=2"/>', 'unescaped-ampersand', '<a u="x?a=1&amp;b=2"/>'],
    ['bare less-than', '<a>1 < 2</a>', 'unescaped-less-than', '<a>1 &lt; 2</a>'],
    ['HTML entity', '<a>caf&eacute;&nbsp;!</a>', 'html-entity', '<a>caf\u00e9\u00a0!</a>'],
    ['control character', '<a>x\u000by</a>', 'invalid-character', '<a>xy</a>'],
    ['reference to a control character', '<a>x&#x0B;y</a>', 'invalid-character', '<a>xy</a>'],
    ['lone surrogate', '<a>x\ud800y</a>', 'invalid-character', '<a>xy</a>'],
    ['duplicate attribute', '<a b="1" b="2"/>', 'duplicate-attribute', '<a b="1"/>'],
    ['unquoted attribute', '<a b=1 c="2"/>', 'malformed-attribute', '<a b="1" c="2"/>'],
    ['quote inside an attribute', '<a d="A "big" deal" e="1"/>', 'malformed-attribute', '<a d="A &quot;big&quot; deal" e="1"/>'],
    ['blank before the declaration', '\n<?xml version="1.0"?><a/>', 'leading-content', '<?xml version="1.0"?><a/>'],
    ['text after the root', '<a/>junk', 'trailing-content', '<a/>'],
    ['unclosed element', '<a><b><c/></a>', 'unclosed-element', '<a><b><c/></b></a>'],
    ['stray end tag', '<a></b><c/></a>', 'stray-end-tag', '<a><c/></a>'],
    ['truncated file', '<a><b>x', 'truncated', '<a><b>x</b></a>'],
  ])('%s', (_name, xml, code, expected) => {
    const { out, codes } = recover(xml);
    expect(codes).toContain(code);
    expect(out).toBe(expected);
    expect(parseXml(out).problems).toEqual([]);
  });

  test('HTML pasted into a text element becomes literal text', () => {
    const { out, codes } = recover(`<w:r ${W}><w:t>use <b>bold</b><br> now</w:t></w:r>`);
    expect(codes).toEqual(['markup-in-text']);
    expect(out).toContain('<w:t>use &lt;b&gt;bold&lt;/b&gt;&lt;br&gt; now</w:t>');
  });

  test('a well-known prefix without a declaration gets one on the root', () => {
    const { out, codes } = recover(`<w:p ${W}><w:r><a:blip/></w:r></w:p>`);
    expect(codes).toEqual(['undeclared-prefix']);
    expect(out).toContain('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"');
  });

  test('an unknown prefix without a declaration is reported as beyond repair', () => {
    const { doc } = recover('<a><zz:b/></a>');
    expect(doc.problems[0]).toMatchObject({ code: 'undeclared-prefix', recovered: false });
  });

  test('problems carry a line and a column, and repeats are counted once', () => {
    const { doc } = recover('<a>\n  <b>x & y & z</b></a>');
    expect(doc.problems).toHaveLength(1);
    expect(doc.problems[0]).toMatchObject({ line: 2, column: 8, count: 2 });
  });
});

describe('hostile XML', () => {
  test('entities declared in a DOCTYPE are never expanded', () => {
    const { out, codes } = recover('<!DOCTYPE a [<!ENTITY x SYSTEM "file:///etc/passwd"><!ENTITY y "yy">]><a>&x;&y;</a>');
    expect(codes).toContain('doctype');
    expect(out).toBe('<a>&amp;x;&amp;y;</a>');
  });

  test('nesting is limited', () => {
    expect(() => parseXml('<a>'.repeat(5000))).toThrow(XmlLimitError);
  });

  test('the number of nodes is limited', () => {
    expect(() => parseXml(`<a>${'<b/>'.repeat(2000)}</a>`, { maxNodes: 1000 })).toThrow(XmlLimitError);
  });

  test.each([
    ['quotes that never close', '<a ' + 'b="x '.repeat(60_000)],
    ['ampersands', `<a>${'&'.repeat(300_000)}</a>`],
    ['open angle brackets', `<a>${'<'.repeat(300_000)}</a>`],
    ['stray end tags', `<a>${'</b>'.repeat(100_000)}</a>`],
    ['many prefixes', `<a ${Array.from({ length: 20_000 }, (_, i) => `xmlns:p${i}="u"`).join(' ')}>${'<b xmlns:q="v"/>'.repeat(50_000)}</a>`],
    ['blanks', `<a b="1"${' '.repeat(300_000)}c`],
    ['unterminated comments', `<a>${'<!--'.repeat(100_000)}</a>`],
    ['CDATA openers', `<a>${'<![CDATA['.repeat(100_000)}</a>`],
  ])('%s are handled in linear time', (_name, xml) => {
    const start = performance.now();
    try { parseXml(xml); } catch (e) { expect(e).toBeInstanceOf(Error); }
    expect(performance.now() - start).toBeLessThan(3000);
  });

  test('a document without any element is an error', () => {
    expect(() => parseXml('hello')).toThrow(/no root element/);
  });
});

test('the default limit fits the memory Node may use', () => {
  expect(defaultMaxNodes(2 * 1024 ** 3)).toBe(4 * 1024 ** 2);
  expect(defaultMaxNodes(512 * 1024 ** 2)).toBe(1024 ** 2);
  expect(defaultMaxNodes(64 * 1024 ** 3)).toBe(8_000_000);
});
