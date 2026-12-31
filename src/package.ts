import { KNOWN_PREFIXES, NS } from './namespaces.js';
import type { Format, Limits, Severity } from './types.js';
import {
  childElements, createElement, get, insertChild, parseXml, serializeXml, setAttribute, DEFAULT_XML_LIMITS, XmlLimitError,
  type XmlDocument, type XmlElement, type XmlLimits,
} from './xml.js';
import { inflateEntry, readZip, writeZip, ZipError, type ZipEntry, type ZipLimits, type ZipSource } from './zip.js';

/** A defect as a rule reports it, together with the code that repairs it. */
export interface Found {
  rule: string;
  severity: Severity;
  part: string;
  node?: XmlElement;
  line?: number;
  column?: number;
  message: string;
  fix: { description: string; lossless: boolean; apply(): void } | null;
}

export interface Rule {
  formats?: Format[];
  check(pkg: OoxmlPackage): Iterable<Found>;
  /** Called after the fixes of the rule were applied, for work that is better done once for all of them. */
  finish?(pkg: OoxmlPackage): void;
}

/** Finds free numbers. Each search goes on where the last one for the same key ended. */
export class Numbering {
  private readonly next = new Map<string, number>();

  free(isFree: (n: number) => boolean, start: number, key = ''): number {
    let n = this.next.get(key) ?? start;
    while (!isFree(n)) n++;
    this.next.set(key, n + 1);
    return n;
  }
}

export interface Part {
  name: string;
  entry: ZipEntry | null;
  xml: XmlDocument | null;
  /** Why the part has no `xml`, when it should. */
  xmlError: string | null;
  encodingProblem: string | null;
  /** True when the data does not match what the archive says about it. */
  damaged: boolean;
  dirty: boolean;
}

export interface Relationship {
  element: XmlElement;
  id: string;
  /** Full type URI. */
  type: string;
  /** Last segment of the type, such as "slide" or "image". */
  kind: string;
  target: string;
  external: boolean;
  /** The part it points to, normalised; null for external targets. */
  resolved: string | null;
}

export class NotOfficeError extends Error {}

export const CONTENT_TYPES = '[Content_Types].xml';
const TOP_LEVEL = /^(?:\[Content_Types\]\.xml|(?:_rels|docProps|word|xl|ppt|customXml|customUI|docMetadata|_xmlsignatures)\/.+)$/i;
const RELS_TYPE = 'application/vnd.openxmlformats-package.relationships+xml';
/** Longer names cannot be written into an archive once something is added to them. */
const MAX_NAME = 4096;
const DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

const dirOf = (name: string): string => name.slice(0, name.lastIndexOf('/') + 1);
export const baseName = (name: string): string => name.slice(name.lastIndexOf('/') + 1);
export const extensionOf = (name: string): string => /\.([^./]+)$/.exec(name)?.[1]?.toLowerCase() ?? '';
export const relsNameOf = (source: string): string => `${dirOf(source)}_rels/${baseName(source)}.rels`;
const sourceOfRels = (rels: string): string => {
  const folder = dirOf(rels); // ".../_rels/"
  return dirOf(folder.slice(0, -1)) + baseName(rels).replace(/\.rels$/i, '');
};

/** Resolves a relationship target against the part that holds it. Null when it leaves the package. */
export function resolveTarget(source: string, target: string): string | null {
  const path = target.replace(/[?#].*$/s, '').replaceAll('\\', '/');
  const segments = path.startsWith('/') ? [] : dirOf(source).split('/').filter(Boolean);
  for (const s of path.split('/')) {
    if (s === '' || s === '.') continue;
    if (s === '..') { if (segments.pop() === undefined) return null; } else segments.push(s);
  }
  return segments.join('/');
}

export function relativeTarget(source: string, target: string): string {
  const from = dirOf(source).split('/').filter(Boolean);
  const to = target.split('/');
  let same = 0;
  while (same < from.length && same < to.length - 1 && from[same] === to[same]) same++;
  return [...from.slice(same).map(() => '..'), ...to.slice(same)].join('/');
}

/** The length of the UTF-8 sequence that starts at `i`, or 0 when none does. */
function sequenceLength(bytes: Uint8Array, i: number): number {
  const byte = bytes[i]!;
  if (byte < 0x80) return 1;
  const length = byte >= 0xc2 && byte < 0xe0 ? 2 : byte >= 0xe0 && byte < 0xf0 ? 3 : byte >= 0xf0 && byte < 0xf5 ? 4 : 0;
  // These would be overlong, surrogates, or beyond the last character.
  const lowest = byte === 0xe0 ? 0xa0 : byte === 0xf0 ? 0x90 : 0x80;
  const highest = byte === 0xed ? 0x9f : byte === 0xf4 ? 0x8f : 0xbf;
  for (let n = 1; n < length; n++) {
    const next = bytes[i + n] ?? 0;
    if (next < (n === 1 ? lowest : 0x80) || next > (n === 1 ? highest : 0xbf)) return 0;
  }
  return length;
}

function decodeBytes(bytes: Uint8Array): { text: string; problem: string | null } {
  const [a, b, c] = bytes;
  if (a === 0xff && b === 0xfe) return { text: new TextDecoder('utf-16le').decode(bytes), problem: null };
  if (a === 0xfe && b === 0xff) return { text: new TextDecoder('utf-16be').decode(bytes), problem: null };
  if (a === 0x3c && b === 0) return { text: new TextDecoder('utf-16le').decode(bytes), problem: 'is UTF-16 without a byte order mark' };
  const head = Buffer.from(bytes.subarray(0, 200)).toString('latin1');
  const declared = /^(?:\u00ef\u00bb\u00bf)?\s*<\?xml[^>]*?encoding\s*=\s*["']([^"']*)/.exec(head)?.[1]?.toLowerCase() ?? 'utf-8';
  if (/^(?:iso-8859-1|latin1|windows-1252|cp1252|us-ascii|ascii)$/.test(declared) && a !== 0xef) {
    return { text: new TextDecoder('windows-1252').decode(bytes), problem: `is encoded as ${declared}; Office reads UTF-8 and UTF-16 only` };
  }
  let problem = declared === 'utf-8' || declared === 'utf8' ? null : 'declares an encoding other than the UTF-8 it uses';
  if (a === 0xef && b === 0xbb && c === 0xbf) bytes = bytes.subarray(3);
  try {
    return { text: new TextDecoder('utf-8', { fatal: true, ignoreBOM: true }).decode(bytes), problem };
  } catch {
    problem = 'holds bytes that are not valid UTF-8';
  }
  // Keep every valid UTF-8 sequence, and read the stray bytes as Windows-1252.
  const legacy = Array.from(new TextDecoder('windows-1252').decode(Uint8Array.from({ length: 256 }, (_, i) => i)));
  let text = '';
  let from = 0;
  const flush = (to: number): void => { if (to > from) text += Buffer.from(bytes.buffer, bytes.byteOffset + from, to - from).toString('utf8'); };
  for (let i = 0; i < bytes.length;) {
    const length = sequenceLength(bytes, i);
    if (length > 0) { i += length; continue; }
    flush(i);
    text += legacy[bytes[i]!]!;
    from = ++i;
  }
  flush(bytes.length);
  return { text, problem };
}

/** An Office file in memory. Rules read it, and their fixes change it. */
export class OoxmlPackage {
  /** By lower-cased name: part names do not differ by case alone. */
  readonly parts = new Map<string, Part>();
  /** Defects of the archive itself. Reading the archive already set them right. */
  readonly archive: Found[] = [];
  readonly format: Format;
  readonly mainPart: string;
  /** True for ISO 29500 Strict files, whose namespaces our schema tables do not cover. */
  readonly strict: boolean;
  private nodeBudget: number;
  /** Bytes that repairs may still add by copying parts. */
  private copyBudget = 64 * 1024 * 1024;
  private overrides: Map<string, XmlElement> | null = null;
  private readonly relationshipIds = new Map<string, { used: Set<string>; numbering: Numbering }>();
  private readonly xmlLimits: Partial<XmlLimits>;

  constructor(bytes: Uint8Array, limits: Limits = {}) {
    const zipLimits: Partial<ZipLimits> = {};
    if (limits.maxEntries !== undefined) zipLimits.maxEntries = limits.maxEntries;
    if (limits.maxTotalBytes !== undefined) zipLimits.maxTotalBytes = limits.maxTotalBytes;
    this.nodeBudget = limits.maxNodes ?? DEFAULT_XML_LIMITS.maxNodes;
    this.xmlLimits = limits.maxDepth === undefined ? {} : { maxDepth: limits.maxDepth };
    this.loadEntries(readZip(bytes, zipLimits).entries);

    const main = this.findMain();
    if (main === null) throw new NotOfficeError('This ZIP archive is not a Word, Excel or PowerPoint document.');
    this.mainPart = main.name;
    this.format = main.format;
    for (const part of this.parts.values()) this.loadXml(part);
    this.strict = this.xml(main.name)?.root.ns.startsWith('http://purl.oclc.org/ooxml/') ?? false;
  }

  private loadEntries(all: ZipEntry[]): void {
    let entries = all;
    const names = entries.map((e) => e.name.replaceAll('\\', '/'));
    const wrapper = names.map((n) => /^([^/]+\/)\[Content_Types\]\.xml$/i.exec(n)?.[1]).find((n) => n !== undefined);
    if (wrapper !== undefined && !names.some((n) => TOP_LEVEL.test(n.replace(/^\//, '')))) {
      this.report('nested-package', 'error', wrapper, `The document sits inside the folder "${wrapper}" of the archive.`,
        'Move the parts to the top of the archive.', true);
      entries = entries
        .filter((e) => e.name.replaceAll('\\', '/').startsWith(wrapper))
        .map((e) => ({ ...e, name: e.name.slice(wrapper.length) }))
        .filter((e) => e.name !== '');
    }
    let separators = 0;
    let folders = 0;
    for (const entry of entries) {
      let name = entry.name.replaceAll('\\', '/').replace(/^(?:\.\/)+/, '');
      if (name.startsWith('/') && TOP_LEVEL.test(name.slice(1))) name = name.slice(1);
      if (name !== entry.name) separators++;
      if (name.endsWith('/') && entry.size === 0) {
        if (!/(?:^|\/)\.\.?(?:\/|$)|^\/|[\u0000-\u001f]/.test(name)) { folders++; continue; }
      }
      if (name === '' || Buffer.byteLength(name) > MAX_NAME || name.startsWith('/') || /^[A-Za-z]:/.test(name) || /[\u0000-\u001f\u007f]/.test(name) ||
        name.split('/').some((s) => s === '' || s === '.' || s === '..')) {
        this.report('unsafe-part-name', 'error', entry.name, 'This is not a valid part name. Names like this can overwrite files when unpacked.',
          'Leave the entry out.', true);
        continue;
      }
      const key = name.toLowerCase();
      const earlier = this.parts.get(key);
      if (earlier) {
        const same = earlier.entry!.crc === entry.crc && earlier.entry!.size === entry.size;
        this.report('duplicate-part', 'error', name, `The archive holds this part more than once${same ? '' : ', with different content'}.`,
          'Keep the last one.', same);
      }
      this.parts.set(key, { name, entry, xml: null, xmlError: null, encodingProblem: null, damaged: false, dirty: false });
    }
    if (separators > 0) {
      this.report('part-name-separators', 'error', '', `${separators} part name(s) use "\\" or start with "/" or "./".`, 'Write the names the standard way.', true);
    }
    if (folders > 0) {
      this.report('folder-entry', 'warning', '', `The archive holds ${folders} entries for folders, which Office files do not have.`, 'Leave them out.', true);
    }
  }

  private report(rule: string, severity: Severity, part: string, message: string, description: string, lossless: boolean): void {
    this.archive.push({ rule, severity, part, message, fix: { description, lossless, apply: () => {} } });
  }

  private findMain(): { name: string; format: Format } | null {
    const known: [string, Format][] = [['word/document.xml', 'docx'], ['xl/workbook.xml', 'xlsx'], ['ppt/presentation.xml', 'pptx']];
    const rels = this.parts.get('_rels/.rels');
    if (rels) {
      this.loadXml(rels);
      const target = this.relationships('').find((r) => r.kind === 'officeDocument')?.resolved;
      const part = target ? this.parts.get(target.toLowerCase()) : undefined;
      if (part && extensionOf(part.name) === 'xml') {
        this.loadXml(part);
        const root = part.xml?.root.local;
        const format = root === 'document' ? 'docx' : root === 'workbook' ? 'xlsx' : root === 'presentation' ? 'pptx' : null;
        if (format) return { name: part.name, format };
      }
    }
    for (const [name, format] of known) {
      const part = this.parts.get(name);
      if (part) return { name: part.name, format };
    }
    return null;
  }

  private loadXml(part: Part): void {
    if (part.xml || part.xmlError !== null || !part.entry) return;
    if (extensionOf(part.name) !== 'xml' && extensionOf(part.name) !== 'rels') {
      // Unpacked only to see that it can be, and that it is no larger than it says.
      try { inflateEntry(part.entry); } catch { part.damaged = true; }
      return;
    }
    const data = inflateEntry(part.entry);
    const { text, problem } = decodeBytes(data);
    part.encodingProblem = problem;
    try {
      part.xml = parseXml(text, { ...this.xmlLimits, maxNodes: this.nodeBudget });
    } catch (e) {
      if (e instanceof XmlLimitError || !(e instanceof Error)) throw e;
      part.xmlError = data.length === 0 ? 'The part is empty.' : e.message;
      return;
    }
    let used = 0;
    const work: XmlElement[] = [part.xml.root];
    while (work.length > 0) {
      const e = work.pop()!;
      used += 1 + e.attrs.length + e.children.length;
      for (const c of e.children) if (c.type === 'element') { used--; work.push(c); }
    }
    this.nodeBudget -= used;
    if (this.nodeBudget < 0) throw new XmlLimitError('The XML of the package holds too many nodes.');
  }

  get(name: string): Part | undefined {
    return this.parts.get(name.toLowerCase());
  }

  xml(name: string): XmlDocument | null {
    return this.get(name)?.xml ?? null;
  }

  touch(name: string): void {
    const part = this.get(name);
    if (part) part.dirty = true;
  }

  /** Parts whose XML could be read, without the package's own bookkeeping. */
  *documents(): Generator<{ part: Part; root: XmlElement }> {
    for (const part of [...this.parts.values()]) {
      if (part.xml && extensionOf(part.name) !== 'rels' && part.name.toLowerCase() !== CONTENT_TYPES.toLowerCase()) {
        yield { part, root: part.xml.root };
      }
    }
  }

  addXmlPart(name: string, root: XmlElement): Part {
    const part: Part = { name, entry: null, xml: { prolog: DECLARATION, root, problems: [] }, xmlError: null, encodingProblem: null, damaged: false, dirty: true };
    this.parts.set(name.toLowerCase(), part);
    return part;
  }

  /** Forgets what was remembered about the package. To be called before a rule changes it. */
  startChanges(): void {
    this.overrides = null;
    this.relationshipIds.clear();
  }

  /** The size of a part when written, roughly. */
  sizeOf(name: string): number {
    return this.get(name)?.entry?.size ?? 0;
  }

  /** False when repairs have copied so much that one more part of this size is too much. */
  canCopy(bytes: number): boolean {
    return bytes <= this.copyBudget;
  }

  copyPart(from: string, to: string): void {
    const source = this.get(from)!;
    this.copyBudget -= this.sizeOf(from);
    const xml = source.xml ? parseXml(serializeXml(source.xml)) : null;
    this.parts.set(to.toLowerCase(), { ...source, name: to, xml, dirty: xml !== null });
  }

  freeName(like: string): string {
    const [, stem, , ext] = /^(.*?)(\d*)(\.[^./]*)?$/s.exec(like)!;
    for (let n = 1; ; n++) {
      const name = `${stem}${n}${ext ?? ''}`;
      if (!this.get(name)) return name;
    }
  }

  // --- Relationships ---

  /** The relationships of a part, or of the package itself for "". */
  relationships(source: string): Relationship[] {
    const root = this.xml(relsNameOf(source))?.root;
    if (!root) return [];
    return childElements(root).filter((e) => e.local === 'Relationship').map((element) => {
      const type = get(element, 'Type') ?? '';
      const target = get(element, 'Target') ?? '';
      const external = get(element, 'TargetMode') === 'External';
      return {
        element, id: get(element, 'Id') ?? '', type, kind: type.slice(type.lastIndexOf('/') + 1), target, external,
        resolved: external ? null : resolveTarget(source, target),
      };
    });
  }

  /** The part a target names, which may be written with percent-escapes. */
  findTarget(resolved: string | null): Part | undefined {
    if (!resolved) return undefined;
    const direct = this.get(resolved);
    if (direct || !resolved.includes('%')) return direct;
    try {
      return this.get(decodeURIComponent(resolved));
    } catch {
      return undefined;
    }
  }

  /** The parts of a kind that a part points to, each one once. */
  targetsOf(source: string, kind: string): Part[] {
    const parts = this.relationships(source).filter((r) => r.kind === kind).map((r) => this.findTarget(r.resolved));
    return [...new Set(parts)].filter((p): p is Part => p !== undefined);
  }

  /** Every relationship part, with the part it belongs to. */
  *relationshipParts(): Generator<{ rels: Part; source: string }> {
    for (const part of [...this.parts.values()]) {
      if (part.xml && /(?:^|\/)_rels\/[^/]*\.rels$/i.test(part.name)) yield { rels: part, source: sourceOfRels(part.name) };
    }
  }

  addRelationship(source: string, kind: string, target: string): string {
    const name = relsNameOf(source);
    const root = this.xml(name)?.root ??
      this.addXmlPart(name, createElement({ prefix: '', ns: NS.rel }, 'Relationships', { xmlns: NS.rel })).xml!.root;
    let ids = this.relationshipIds.get(source);
    if (!ids) this.relationshipIds.set(source, ids = { used: new Set(this.relationships(source).map((r) => r.id)), numbering: new Numbering() });
    const { used, numbering } = ids;
    const n = numbering.free((i) => !used.has(`rId${i}`), 1);
    const base = this.strict ? 'http://purl.oclc.org/ooxml/officeDocument/relationships/' : `${NS.r}/`;
    insertChild(root, createElement(root, 'Relationship', { Id: `rId${n}`, Type: base + kind, Target: relativeTarget(source, target) }));
    this.touch(name);
    return `rId${n}`;
  }

  // --- Content types ---

  contentTypes(): XmlElement {
    const part = this.get(CONTENT_TYPES);
    if (part?.xml) return part.xml.root;
    return this.addXmlPart(CONTENT_TYPES, createElement({ prefix: '', ns: NS.ct }, 'Types', { xmlns: NS.ct })).xml!.root;
  }

  /** The declarations for single parts, by lower-cased name with a leading slash. */
  overrideElements(): Map<string, XmlElement> {
    const found = new Map<string, XmlElement>();
    const root = this.xml(CONTENT_TYPES)?.root;
    for (const e of root ? childElements(root) : []) {
      const name = e.local === 'Override' ? get(e, 'PartName')?.toLowerCase() : undefined;
      if (name !== undefined && !found.has(name)) found.set(name, e);
    }
    return found;
  }

  setContentType(partName: string, contentType: string): void {
    const types = this.contentTypes();
    this.overrides ??= this.overrideElements();
    const key = `/${partName}`.toLowerCase();
    const existing = this.overrides.get(key);
    if (existing) setAttribute(existing, 'ContentType', contentType);
    else {
      const added = createElement(types, 'Override', { PartName: `/${partName}`, ContentType: contentType });
      insertChild(types, added);
      this.overrides.set(key, added);
    }
    this.touch(CONTENT_TYPES);
  }

  setDefaultType(extension: string, contentType: string): void {
    const types = this.contentTypes();
    insertChild(types, createElement(types, 'Default', { Extension: extension, ContentType: contentType }), 0);
    this.touch(CONTENT_TYPES);
  }

  static readonly RELS_TYPE = RELS_TYPE;

  // --- Writing ---

  write(): Uint8Array {
    const sources: ZipSource[] = [];
    for (const part of this.parts.values()) {
      if (part.xml && (part.dirty || !part.entry)) {
        const prolog = part.xml.prolog.replace(/^<\?xml\s[^]*?\?>\s*/, DECLARATION);
        sources.push({ name: part.name, data: Buffer.from(serializeXml({ ...part.xml, prolog })) });
      } else sources.push({ ...part.entry!, name: part.name });
    }
    // Some readers expect the list of content types to come first.
    const rank = (name: string): number => (name.toLowerCase() === CONTENT_TYPES.toLowerCase() ? 0 : name.toLowerCase() === '_rels/.rels' ? 1 : 2);
    return writeZip(sources.sort((x, y) => rank(x.name) - rank(y.name)));
  }
}

export { ZipError };

/** The prefix bound to a namespace where `e` stands. Declares one when there is none. */
export function prefixFor(e: XmlElement, ns: string): string {
  const hidden = new Set<string>();
  for (let n: XmlElement | null = e; n; n = n.parent) {
    for (const a of n.attrs) {
      if (a.prefix !== 'xmlns' && !(a.prefix === '' && a.local === 'xmlns')) continue;
      const prefix = a.prefix === '' ? '' : a.local;
      if (a.value === ns && !hidden.has(prefix)) return prefix;
      hidden.add(prefix);
    }
  }
  const usual = [...KNOWN_PREFIXES].find(([, uri]) => uri === ns)?.[0] ?? 'ns';
  let prefix = usual;
  for (let n = 1; hidden.has(prefix); n++) prefix = `${usual}${n}`;
  let root = e;
  while (root.parent) root = root.parent;
  root.attrs.push({ prefix: 'xmlns', local: prefix, ns: 'http://www.w3.org/2000/xmlns/', value: ns });
  return prefix;
}

export const elementIn = (parent: XmlElement, ns: string, local: string, attrs: Record<string, string> = {}, children: XmlElement[] = []): XmlElement =>
  createElement({ prefix: prefixFor(parent, ns), ns }, local, attrs, children);
