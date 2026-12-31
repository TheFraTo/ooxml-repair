import { getHeapStatistics } from 'node:v8';
import { HTML_ENTITIES } from './html-entities.js';
import { KNOWN_PREFIXES } from './namespaces.js';

/*
 * An XML reader that keeps going. Office stops at the first mistake; to repair
 * a part we need its tree anyway, together with a list of what had to be
 * guessed. It never expands custom entities, never fetches anything, uses no
 * recursion, and reads its input in linear time.
 */

export class XmlError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'XmlError';
  }
}

export class XmlLimitError extends XmlError {
  constructor(message: string) {
    super(message);
    this.name = 'XmlLimitError';
  }
}

export interface XmlLimits {
  maxDepth: number;
  /** Elements, attributes, texts and comments together. */
  maxNodes: number;
}

/** Far more than Office ever writes. Attributes are looked up one after the other. */
const MAX_ATTRIBUTES = 1000;

/** A node takes up to half a kilobyte while a file is repaired. Running out of memory would end the whole process. */
export const defaultMaxNodes = (heapLimit: number): number => Math.min(8_000_000, Math.floor(heapLimit / 512));

export const DEFAULT_XML_LIMITS: XmlLimits = { maxDepth: 1000, maxNodes: defaultMaxNodes(getHeapStatistics().heap_size_limit) };

export type XmlProblemCode =
  | 'unescaped-ampersand' | 'unescaped-less-than' | 'html-entity' | 'invalid-character' | 'duplicate-attribute'
  | 'malformed-attribute' | 'markup-in-text' | 'leading-content' | 'trailing-content' | 'unclosed-element'
  | 'stray-end-tag' | 'truncated' | 'doctype' | 'undeclared-prefix' | 'malformed-markup'
  | 'misplaced-declaration' | 'unescaped-section-end';

export interface XmlProblem {
  code: XmlProblemCode;
  /** What was found, for people. */
  detail: string;
  line: number;
  column: number;
  /** How many times this problem occurs in the part; the position is that of the first. */
  count: number;
  /** False when the tree still cannot be written back as valid XML. */
  recovered: boolean;
}

export interface XmlAttribute { prefix: string; local: string; ns: string; value: string }
export interface XmlText { type: 'text'; value: string }
export interface XmlRaw { type: 'raw'; value: string }
export interface XmlElement {
  type: 'element';
  prefix: string;
  local: string;
  ns: string;
  attrs: XmlAttribute[];
  children: XmlNode[];
  parent: XmlElement | null;
}
export type XmlNode = XmlElement | XmlText | XmlRaw;

export interface XmlDocument {
  /** The XML declaration and anything before the root element. */
  prolog: string;
  root: XmlElement;
  problems: XmlProblem[];
}

export const XMLNS = 'http://www.w3.org/2000/xmlns/';
const XML_NS = 'http://www.w3.org/XML/1998/namespace';

const NAME = /[\p{L}_][\p{L}\p{N}\p{M}_.\-\u00b7]*(?::[\p{L}_][\p{L}\p{N}\p{M}_.\-\u00b7]*)?/uy;
const SPACE = /[ \t\r\n]*/y;
const ENTITY = /&(?:#(\d{1,7})|#[xX]([0-9a-fA-F]{1,6})|([A-Za-z][A-Za-z0-9]{0,31}));/y;
// Whatever may follow the quote that really ends an attribute value.
const AFTER_VALUE = /[ \t\r\n]{0,64}(?:\/?>|\?>)|[ \t\r\n]{1,64}[\p{L}_][\p{L}\p{N}_.\-:]{0,128}[ \t\r\n]{0,64}=/uy;
const XML_ENTITIES: ReadonlyMap<string, string> = new Map([['amp', '&'], ['lt', '<'], ['gt', '>'], ['quot', '"'], ['apos', "'"]]);
const INVALID = /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]|[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g;
// Elements that hold text and nothing else.
const TEXT_ONLY = new Set(['t', 'delText', 'instrText', 'delInstrText', 'v', 'f', 'formula1', 'formula2', 'oddHeader', 'oddFooter', 'definedName']);
const HTML_TAG = /<\/?(?:a|abbr|b|big|blockquote|br|center|code|del|div|em|font|h[1-6]|hr|html|body|i|img|input|ins|kbd|label|li|mark|ol|p|pre|q|s|script|small|span|strike|strong|style|sub|sup|table|tbody|td|th|thead|tr|tt|u|ul|var|video)(?=[\s/>])[^<>]{0,2000}>/iy;
const QUOTE_LOOKAHEAD = 4096;

const isValidCodePoint = (c: number): boolean =>
  c === 9 || c === 10 || c === 13 || (c >= 0x20 && c <= 0xd7ff) || (c >= 0xe000 && c <= 0xfffd) || (c >= 0x10000 && c <= 0x10ffff);

export const clip = (s: string, max = 40): string => (s.length > max ? `${s.slice(0, max)}...` : s);

export function parseXml(source: string, limits: Partial<XmlLimits> = {}): XmlDocument {
  const { maxDepth, maxNodes } = { ...DEFAULT_XML_LIMITS, ...limits };
  const text = source.replace(/\r\n?/g, '\n');
  const problems = new Map<string, XmlProblem & { offset: number }>();
  const scopes = new Map<string, string[]>([['', ['']], ['xml', [XML_NS]], ['xmlns', [XMLNS]]]);
  const openNames = new Map<string, number>();
  const openStack: { element: XmlElement; name: string; declared: string[] }[] = [];
  let nodes = 0;
  let prolog = '';
  let root: XmlElement | null = null;
  let current: XmlElement | null = null;
  let pos = 0;

  const problem = (code: XmlProblemCode, offset: number, detail: string, key = '', recovered = true): void => {
    const id = `${code}\0${key}`;
    const known = problems.get(id);
    if (known) known.count++;
    else problems.set(id, { code, detail, line: 0, column: 0, count: 1, recovered, offset });
  };
  const countNode = (): void => {
    if (++nodes > maxNodes) throw new XmlLimitError(`The XML holds more than ${maxNodes} nodes.`);
  };
  const match = (re: RegExp): RegExpExecArray | null => {
    re.lastIndex = pos;
    return re.exec(text);
  };
  const skipSpace = (): number => {
    const before = pos;
    pos += match(SPACE)![0].length;
    return pos - before;
  };

  const dropInvalid = (value: string, offset: number): string =>
    value.replace(INVALID, (c) => {
      problem('invalid-character', offset, `character U+${c.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')} is not allowed in XML`);
      return '';
    });

  /** Turns character data into plain text. */
  const decode = (raw: string, offset: number, inAttribute: boolean): string => {
    let value = raw;
    if (inAttribute) value = value.replace(/[\n\t]/g, ' ');
    else if (value.includes(']]>')) problem('unescaped-section-end', offset + value.indexOf(']]>'), '"]]>" must be written "]]&gt;"');
    if (value.includes('&')) {
      let out = '';
      let from = 0;
      for (let at = value.indexOf('&'); at >= 0; at = value.indexOf('&', from)) {
        out += value.slice(from, at);
        ENTITY.lastIndex = at;
        const m = ENTITY.exec(value);
        from = at + 1;
        if (!m) {
          problem('unescaped-ampersand', offset + at, '"&" must be written "&amp;"');
          out += '&';
          continue;
        }
        const [whole, decimal, hex, name] = m;
        if (name !== undefined) {
          const plain = XML_ENTITIES.get(name);
          const html = plain ?? HTML_ENTITIES.get(name);
          if (html === undefined) {
            problem('unescaped-ampersand', offset + at, `"${whole}" is not an XML entity`);
            out += '&';
            continue;
          }
          if (plain === undefined) problem('html-entity', offset + at, `"${whole}" exists in HTML, not in XML`);
          out += html;
        } else {
          const code = decimal !== undefined ? Number(decimal) : parseInt(hex!, 16);
          if (isValidCodePoint(code)) out += String.fromCodePoint(code);
          else problem('invalid-character', offset + at, `"${whole}" names a character that is not allowed in XML`);
        }
        from = at + whole.length;
      }
      value = out + value.slice(from);
    }
    return dropInvalid(value, offset);
  };

  const addText = (value: string): void => {
    if (value === '' || !current) return;
    const last = current.children.at(-1);
    if (last?.type === 'text') last.value += value;
    else {
      countNode();
      current.children.push({ type: 'text', value });
    }
  };
  const addRaw = (raw: string): void => {
    countNode();
    const value = dropInvalid(raw, pos);
    if (current) current.children.push({ type: 'raw', value });
    else if (!root) prolog += value;
  };

  const closeTop = (): void => {
    const top = openStack.pop()!;
    openNames.set(top.name, openNames.get(top.name)! - 1);
    for (const p of top.declared) scopes.get(p)!.pop();
    current = top.element.parent;
  };

  const lookup = (prefix: string, offset: number, name: string): string => {
    const ns = scopes.get(prefix)?.at(-1);
    if (ns !== undefined) return ns;
    const known = KNOWN_PREFIXES.get(prefix);
    problem('undeclared-prefix', offset, `the prefix of "${clip(name)}" is not declared`, prefix, known !== undefined);
    if (known === undefined) return '';
    // Declared once the root is complete, and in scope from here on.
    missingPrefixes.set(prefix, known);
    scopes.set(prefix, [known]);
    return known;
  };
  const missingPrefixes = new Map<string, string>();

  /** Reads `="value"` after an attribute name. */
  const attributeValue = (name: string, nameOffset: number): string => {
    skipSpace();
    if (text[pos] !== '=') {
      problem('malformed-attribute', nameOffset, `attribute "${clip(name)}" has no value`);
      return name;
    }
    pos++;
    skipSpace();
    const quote = text[pos];
    const start = pos + 1;
    if (quote !== '"' && quote !== "'") {
      const bare = /[^\s<>"'=/]*/y;
      bare.lastIndex = pos;
      const value = bare.exec(text)![0];
      problem('malformed-attribute', nameOffset, `the value of "${clip(name)}" is not quoted`);
      pos += value.length;
      return decode(value, pos, true);
    }
    let close = text.indexOf(quote, start);
    if (close < 0) {
      // Never closed: take what comes before the end of the tag.
      const stop = text.indexOf('>', start);
      close = stop < 0 ? text.length : stop;
      problem('malformed-attribute', nameOffset, `the value of "${clip(name)}" is never closed`);
      pos = close;
      return decode(text.slice(start, close).replace(/\/$/, ''), start, true);
    }
    AFTER_VALUE.lastIndex = close + 1;
    if (!AFTER_VALUE.test(text)) {
      // The quote does not end the value: `descr="The "big" one"`.
      const limit = Math.min(text.length, close + QUOTE_LOOKAHEAD);
      for (let next = text.indexOf(quote, close + 1), tries = 0; next >= 0 && next < limit && tries < 64; next = text.indexOf(quote, next + 1), tries++) {
        AFTER_VALUE.lastIndex = next + 1;
        if (!AFTER_VALUE.test(text)) continue;
        problem('malformed-attribute', nameOffset, `the value of "${clip(name)}" holds an unescaped quote`);
        close = next;
        break;
      }
    }
    const raw = text.slice(start, close);
    if (raw.includes('<')) problem('unescaped-less-than', nameOffset, '"<" must be written "&lt;"');
    pos = close + 1;
    return decode(raw, start, true);
  };

  const startTag = (): boolean => {
    const at = pos;
    pos++;
    const name = match(NAME)?.[0];
    if (name === undefined) {
      pos = at;
      return false;
    }
    pos += name.length;
    const attributes: { name: string; value: string }[] = [];
    const seen = new Set<string>();
    let selfClosing = false;
    for (;;) {
      const spaces = skipSpace();
      const c = text[pos];
      if (c === undefined) {
        problem('truncated', at, 'the part ends inside a tag');
        break;
      }
      if (c === '>') { pos++; break; }
      if (c === '/' && text[pos + 1] === '>') { pos += 2; selfClosing = true; break; }
      if (c === '<') {
        problem('malformed-markup', at, `the tag "${clip(name)}" is never closed`);
        break;
      }
      const nameOffset = pos;
      const attribute = match(NAME)?.[0];
      if (attribute === undefined) {
        problem('malformed-attribute', pos, `unexpected "${c}" inside a tag`);
        pos++;
        continue;
      }
      if (spaces === 0) problem('malformed-attribute', pos, `no space before attribute "${clip(attribute)}"`);
      pos += attribute.length;
      const value = attributeValue(attribute, nameOffset);
      if (seen.has(attribute)) {
        problem('duplicate-attribute', nameOffset, `attribute "${clip(attribute)}" is given twice`);
        continue;
      }
      seen.add(attribute);
      if (seen.size > MAX_ATTRIBUTES) throw new XmlLimitError(`An element has more than ${MAX_ATTRIBUTES} attributes.`);
      countNode();
      attributes.push({ name: attribute, value });
    }
    countNode();
    if (root && !current) {
      problem('trailing-content', at, 'there is content after the root element');
      if (!selfClosing) skipTrailing = true;
      return true;
    }

    const declared: string[] = [];
    for (const a of attributes) {
      const prefix = a.name === 'xmlns' ? '' : a.name.startsWith('xmlns:') ? a.name.slice(6) : null;
      if (prefix === null) continue;
      declared.push(prefix);
      const stack = scopes.get(prefix);
      if (stack) stack.push(a.value);
      else scopes.set(prefix, [a.value]);
    }
    const [prefix, local] = split(name);
    const element: XmlElement = {
      type: 'element', prefix, local, ns: lookup(prefix, at, name), attrs: [], children: [], parent: current,
    };
    for (const a of attributes) {
      const [p, l] = split(a.name);
      const ns = a.name === 'xmlns' || p === 'xmlns' ? XMLNS : p === '' ? '' : lookup(p, at, a.name);
      element.attrs.push({ prefix: p, local: l, ns, value: a.value });
    }
    if (current) current.children.push(element);
    else root = element;
    if (selfClosing) {
      for (const p of declared) scopes.get(p)!.pop();
      return true;
    }
    if (openStack.length >= maxDepth) throw new XmlLimitError(`The XML is nested more than ${maxDepth} levels deep.`);
    openStack.push({ element, name, declared });
    openNames.set(name, (openNames.get(name) ?? 0) + 1);
    current = element;
    return true;
  };
  let skipTrailing = false;

  const endTag = (): boolean => {
    const at = pos;
    pos += 2;
    const name = match(NAME)?.[0];
    if (name === undefined) {
      pos = at;
      return false;
    }
    pos += name.length;
    skipSpace();
    if (text[pos] === '>') pos++;
    else problem('malformed-markup', at, `the end tag "${clip(name)}" is not closed`);
    if (!openNames.get(name)) {
      problem('stray-end-tag', at, `"</${clip(name)}>" closes nothing`);
      return true;
    }
    while (openStack.at(-1)!.name !== name) {
      problem('unclosed-element', at, `"<${clip(openStack.at(-1)!.name)}>" is not closed`);
      closeTop();
    }
    closeTop();
    return true;
  };

  /** Skips `<!DOCTYPE ... [ ... ]>`. Its entities are deliberately forgotten. */
  const doctype = (): void => {
    problem('doctype', pos, 'Office files may not contain a DOCTYPE');
    let quote = '';
    let depth = 0;
    for (; pos < text.length; pos++) {
      const c = text[pos]!;
      if (quote) { if (c === quote) quote = ''; }
      else if (c === '"' || c === "'") quote = c;
      else if (c === '[') depth++;
      else if (c === ']') depth--;
      else if (c === '>' && depth <= 0) { pos++; return; }
    }
  };

  const declaration = /<\?xml[ \t\n]/.exec(text.slice(0, 4096));
  const first = declaration ? declaration.index : 0;
  const lead = text.slice(0, first).replace(/^\ufeff/, '');
  if (lead !== '') problem('leading-content', 0, 'nothing may come before the XML declaration');
  pos = declaration ? first : text.charCodeAt(0) === 0xfeff ? 1 : 0;

  let noComment = false;
  let noCdata = false;
  let noInstruction = false;
  while (pos < text.length && !skipTrailing) {
    if (text[pos] !== '<') {
      const next = text.indexOf('<', pos);
      const stop = next < 0 ? text.length : next;
      const raw = text.slice(pos, stop);
      if (current) addText(decode(raw, pos, false));
      else if (raw.trim() === '') { if (!root) prolog += raw; }
      else problem(root ? 'trailing-content' : 'leading-content', pos, `there is text ${root ? 'after' : 'before'} the root element`);
      pos = stop;
      continue;
    }
    const c = text[pos + 1];
    if (c === '!') {
      if (!noComment && text.startsWith('<!--', pos)) {
        const stop = text.indexOf('-->', pos + 4);
        if (stop >= 0) {
          const inner = text.slice(pos + 4, stop);
          // "--" inside a comment is not XML either; such a comment is dropped.
          if (inner.includes('--') || inner.endsWith('-')) problem('malformed-markup', pos, 'a comment holds "--"');
          else addRaw(`<!--${inner}-->`);
          pos = stop + 3;
          continue;
        }
        noComment = true;
      } else if (!noCdata && current && text.startsWith('<![CDATA[', pos)) {
        const stop = text.indexOf(']]>', pos + 9);
        if (stop >= 0) {
          addText(dropInvalid(text.slice(pos + 9, stop), pos));
          pos = stop + 3;
          continue;
        }
        noCdata = true;
      } else if (!root && /^<!DOCTYPE/i.test(text.slice(pos, pos + 9))) {
        doctype();
        continue;
      }
    } else if (c === '?' && !noInstruction) {
      const stop = text.indexOf('?>', pos + 2);
      if (stop >= 0) {
        const instruction = text.slice(pos, stop + 2);
        const isDeclaration = /^<\?xml[\s?]/i.test(instruction);
        if (isDeclaration && (root !== null || prolog !== '')) problem('misplaced-declaration', pos, 'an XML declaration may only stand at the very beginning');
        else addRaw(instruction);
        pos = stop + 2;
        continue;
      }
      noInstruction = true;
    } else {
      const parent = current as XmlElement | null;
      if (parent && TEXT_ONLY.has(parent.local)) {
        const tag = match(HTML_TAG)?.[0];
        if (tag !== undefined && !openNames.get(/[A-Za-z0-9]+/.exec(tag)![0])) {
          problem('markup-in-text', pos, `"${clip(tag)}" is HTML; it is kept as plain text`);
          pos += tag.length;
          addText(decode(tag, pos, false));
          continue;
        }
      }
      if (c === '/' ? endTag() : startTag()) continue;
    }
    // A "<" that starts nothing.
    if (current) {
      problem('unescaped-less-than', pos, '"<" must be written "&lt;"');
      addText('<');
    } else problem(root ? 'trailing-content' : 'leading-content', pos, 'there is stray markup outside the root element');
    pos++;
  }
  if (!root) throw new XmlError('The part holds no root element.');
  if (openStack.length > 0) {
    problem('truncated', text.length, `the part ends before "</${clip(openStack[0]!.name)}>"`);
  }
  const top: XmlElement = root;
  for (const [prefix, uri] of missingPrefixes) {
    top.attrs.push({ prefix: 'xmlns', local: prefix, ns: XMLNS, value: uri });
  }
  return { prolog, root: top, problems: locate([...problems.values()], text) };
}

function split(name: string): [string, string] {
  const i = name.indexOf(':');
  return i < 0 ? ['', name] : [name.slice(0, i), name.slice(i + 1)];
}

function locate(problems: (XmlProblem & { offset: number })[], text: string): XmlProblem[] {
  problems.sort((a, b) => a.offset - b.offset);
  let line = 1;
  let lineStart = 0;
  return problems.map(({ offset, ...rest }) => {
    for (let nl = text.indexOf('\n', lineStart); nl >= 0 && nl < offset; nl = text.indexOf('\n', lineStart)) {
      line++;
      lineStart = nl + 1;
    }
    return { ...rest, line, column: offset - lineStart + 1 };
  });
}

const escapeText = (s: string): string =>
  s.replace(/[&<>\r]/g, (c) => (c === '&' ? '&amp;' : c === '<' ? '&lt;' : c === '>' ? '&gt;' : '&#13;'));
const escapeAttribute = (s: string): string =>
  s.replace(/[&<"\n\r\t]/g, (c) => (c === '&' ? '&amp;' : c === '<' ? '&lt;' : c === '"' ? '&quot;' : `&#${c.charCodeAt(0)};`));

export const qualifiedName = (n: { prefix: string; local: string }): string => (n.prefix ? `${n.prefix}:${n.local}` : n.local);

export function serializeXml(doc: XmlDocument): string {
  const out: string[] = [doc.prolog];
  const work: (XmlNode | string)[] = [doc.root];
  while (work.length > 0) {
    const node = work.pop()!;
    if (typeof node === 'string') out.push(node);
    else if (node.type === 'text') out.push(escapeText(node.value));
    else if (node.type === 'raw') out.push(node.value);
    else {
      const name = qualifiedName(node);
      let tag = `<${name}`;
      for (const a of node.attrs) tag += ` ${qualifiedName(a)}="${escapeAttribute(a.value)}"`;
      if (node.children.length === 0) out.push(`${tag}/>`);
      else {
        out.push(`${tag}>`);
        work.push(`</${name}>`);
        for (let i = node.children.length - 1; i >= 0; i--) work.push(node.children[i]!);
      }
    }
  }
  return out.join('');
}

// --- Small helpers for walking and editing the tree ---

export const childElements = (e: XmlElement): XmlElement[] => e.children.filter((c): c is XmlElement => c.type === 'element');

export const child = (e: XmlElement | undefined, local: string): XmlElement | undefined =>
  e?.children.find((c): c is XmlElement => c.type === 'element' && c.local === local);

/** The element and everything below it, in document order. */
export function* descendants(from: XmlElement): Generator<XmlElement> {
  const work: XmlElement[] = [from];
  while (work.length > 0) {
    const e = work.pop()!;
    yield e;
    for (let i = e.children.length - 1; i >= 0; i--) {
      const c = e.children[i]!;
      if (c.type === 'element') work.push(c);
    }
  }
}

export const attribute = (e: XmlElement, local: string, ns = ''): XmlAttribute | undefined =>
  e.attrs.find((a) => a.local === local && a.ns === ns);
export const get = (e: XmlElement | undefined, local: string, ns = ''): string | undefined =>
  e === undefined ? undefined : attribute(e, local, ns)?.value;

export function textOf(e: XmlElement): string {
  let out = '';
  const work: XmlNode[] = [e];
  while (work.length > 0) {
    const n = work.pop()!;
    if (n.type === 'text') out += n.value;
    else if (n.type === 'element') for (let i = n.children.length - 1; i >= 0; i--) work.push(n.children[i]!);
  }
  return out;
}

/** Sets an attribute without a prefix, or one that already exists under any prefix. */
export function setAttribute(e: XmlElement, local: string, value: string, like?: { ns: string; prefix: string }): void {
  const found = attribute(e, local, like?.ns ?? '');
  if (found) found.value = value;
  else e.attrs.push({ prefix: like?.prefix ?? '', local, ns: like?.ns ?? '', value });
}

export function removeAttribute(e: XmlElement, a: XmlAttribute): void {
  const i = e.attrs.indexOf(a);
  if (i >= 0) e.attrs.splice(i, 1);
}

let doomed: Set<XmlElement> | null = null;

/**
 * Runs changes that may remove many nodes. They leave together at the end,
 * because taking a hundred thousand siblings out one by one takes for ever.
 */
export function inBatch(change: () => void): void {
  const gone = new Set<XmlElement>();
  doomed = gone;
  try {
    change();
  } finally {
    doomed = null;
  }
  const parents = new Set<XmlElement>();
  for (const e of gone) if (e.parent) parents.add(e.parent);
  for (const p of parents) p.children = p.children.filter((c) => c.type !== 'element' || !gone.has(c));
}

export function removeNode(e: XmlElement): void {
  if (doomed) { doomed.add(e); return; }
  const siblings = e.parent?.children;
  const i = siblings ? siblings.indexOf(e) : -1;
  if (i >= 0) siblings!.splice(i, 1);
}

/** Makes an element in the same namespace, and with the same prefix, as `like`. */
export function createElement(like: { prefix: string; ns: string }, local: string, attrs: Record<string, string> = {}, children: XmlElement[] = []): XmlElement {
  const e: XmlElement = {
    type: 'element', prefix: like.prefix, local, ns: like.ns, children, parent: null,
    attrs: Object.entries(attrs).map(([k, value]) => ({ prefix: '', local: k, ns: '', value })),
  };
  for (const c of children) c.parent = e;
  return e;
}

export function insertChild(parent: XmlElement, node: XmlElement, index = parent.children.length): void {
  node.parent = parent;
  parent.children.splice(index, 0, node);
}

/** True when both elements read the same. Stops at the first difference. */
export function isSameTree(a: XmlElement, b: XmlElement): boolean {
  const work: [XmlNode, XmlNode][] = [[a, b]];
  while (work.length > 0) {
    const [x, y] = work.pop()!;
    if (x.type !== 'element' || y.type !== 'element') {
      if (x.type === 'element' || y.type === 'element' || x.type !== y.type || x.value !== y.value) return false;
      continue;
    }
    if (x.local !== y.local || x.ns !== y.ns || x.attrs.length !== y.attrs.length || x.children.length !== y.children.length) return false;
    for (const v of x.attrs) if (get(y, v.local, v.ns) !== v.value) return false;
    x.children.forEach((c, i) => work.push([c, y.children[i]!]));
  }
  return true;
}

const MAX_PATH = 1000;

/** The number of each child among those of the same name, or nothing for the only one of its name. */
export type Positions = Map<XmlElement, Map<XmlElement, string>>;

function positionsIn(parent: XmlElement): Map<XmlElement, string> {
  const byName = new Map<string, XmlElement[]>();
  for (const c of childElements(parent)) {
    const key = `${c.ns}|${c.local}`;
    const same = byName.get(key);
    if (same) same.push(c);
    else byName.set(key, [c]);
  }
  const positions = new Map<XmlElement, string>();
  for (const same of byName.values()) if (same.length > 1) same.forEach((c, i) => positions.set(c, `[${i + 1}]`));
  return positions;
}

/**
 * An XPath to the element, with the prefixes the part itself uses. A very long
 * one loses its beginning. `known` spares counting the same children again; it
 * is good until the tree changes.
 */
export function pathOf(e: XmlElement, known: Positions): string {
  const steps: string[] = [];
  let length = 0;
  for (let n: XmlElement | null = e; n; n = n.parent) {
    const { parent } = n;
    if (parent && !known.has(parent)) known.set(parent, positionsIn(parent));
    const step = clip(qualifiedName(n), 100) + (parent ? known.get(parent)!.get(n) ?? '' : '');
    if ((length += step.length + 1) > MAX_PATH) return `.../${steps.reverse().join('/')}`;
    steps.push(step);
  }
  return `/${steps.reverse().join('/')}`;
}
