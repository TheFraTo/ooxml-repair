import { NS } from '../namespaces.js';
import {
  baseName, CONTENT_TYPES, extensionOf, Numbering, OoxmlPackage, relativeTarget, resolveTarget,
  type Found, type Part, type Relationship, type Rule,
} from '../package.js';
import { attributeIsOptional, SCHEMA } from '../schema.js';
import type { Format } from '../types.js';
import {
  attribute, child, childElements, descendants, get, removeAttribute, removeNode, setAttribute,
  type XmlAttribute, type XmlElement,
} from '../xml.js';

const R_STRICT = 'http://purl.oclc.org/ooxml/officeDocument/relationships';

const MAIN_TYPES: Record<Format, string> = {
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml',
};

const MACRO_TYPES: Record<Format, string> = {
  docx: 'application/vnd.ms-word.document.macroEnabled.main+xml',
  xlsx: 'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
  pptx: 'application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml',
};

const BINARY_TYPES: ReadonlyMap<string, string> = new Map(Object.entries({
  png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', jpe: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp',
  tif: 'image/tiff', tiff: 'image/tiff', svg: 'image/svg+xml', webp: 'image/webp', emf: 'image/x-emf', wmf: 'image/x-wmf', ico: 'image/x-icon',
  vml: 'application/vnd.openxmlformats-officedocument.vmlDrawing', bin: 'application/vnd.openxmlformats-officedocument.oleObject',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  mp3: 'audio/mpeg', m4a: 'audio/mp4', wav: 'audio/wav', mp4: 'video/mp4', m4v: 'video/mp4', mov: 'video/quicktime', avi: 'video/x-msvideo', wmv: 'video/x-ms-wmv',
  odttf: 'application/vnd.openxmlformats-officedocument.obfuscatedFont', fntdata: 'application/x-fontdata',
  rtf: 'application/rtf', html: 'text/html', htm: 'text/html', txt: 'text/plain', json: 'application/json',
}));

/**
 * The standard relationship types by their last word alone, since Strict files
 * write the rest in another way. Those of Microsoft in full: some end in a word
 * of the standard, such as "comments", and mean something else.
 */
const keyOf = (type: string): string => {
  const at = type.lastIndexOf('/');
  const base = type.slice(0, at);
  return base === NS.r || base === R_STRICT ? type.slice(at + 1) : type;
};

const typesByKey = new Map<string, Set<string>>();
for (const [type, contentType] of SCHEMA.parts) {
  if (!contentType.startsWith('application/vnd.')) continue;
  const key = keyOf(type);
  if (!typesByKey.has(key)) typesByKey.set(key, new Set());
  typesByKey.get(key)!.add(contentType);
}
typesByKey.delete('officeDocument');
typesByKey.set('http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
  new Set(['application/vnd.openxmlformats-package.core-properties+xml']));

const FAMILY: Record<Format, string> = { docx: '.wordprocessingml.', xlsx: '.spreadsheetml.', pptx: '.presentationml.' };

/** The one content type that parts of a kind can have. Some kinds, such as "styles", differ between applications. */
function typeOfKind(key: string, format: Format): string | undefined {
  const all = [...(typesByKey.get(key) ?? [])];
  const own = all.length > 1 ? all.filter((t) => t.includes(FAMILY[format])) : all;
  return own.length === 1 ? own[0] : undefined;
}

/** The content type a part must have, going by what points to it. */
function expectedTypes(pkg: OoxmlPackage): Map<Part, string> {
  const expected = new Map<Part, string>();
  const add = (source: string): void => {
    for (const r of pkg.relationships(source)) {
      const type = typeOfKind(keyOf(r.type), pkg.format);
      const part = pkg.findTarget(r.resolved);
      if (part && type && !expected.has(part)) expected.set(part, type);
    }
  };
  for (const { source } of pkg.relationshipParts()) add(source);
  const main = pkg.get(pkg.mainPart);
  if (main) {
    const hasMacros = pkg.relationships(main.name).some((r) => r.kind === 'vbaProject' && pkg.findTarget(r.resolved));
    expected.set(main, (hasMacros ? MACRO_TYPES : MAIN_TYPES)[pkg.format]);
  }
  return expected;
}

export const contentTypes: Rule = {
  *check(pkg) {
    const file = pkg.get(CONTENT_TYPES);
    const defaults = new Map<string, string>();
    const overrides = new Map<string, string>();
    const root = file?.xml?.root;
    for (const e of root ? childElements(root) : []) {
      const isDefault = e.local === 'Default';
      const written = get(e, isDefault ? 'Extension' : 'PartName') ?? '';
      const key = written.toLowerCase();
      const table = isDefault ? defaults : overrides;
      const type = get(e, 'ContentType') ?? '';
      const label = isDefault ? `the extension "${written}"` : `"${written}"`;
      const remove = { lossless: true, apply: () => { removeNode(e); pkg.touch(CONTENT_TYPES); } };
      if (table.has(key)) {
        yield { rule: 'duplicate-content-type', severity: 'error', part: CONTENT_TYPES, node: e, message: `The content type of ${label} is declared twice.`, fix: { description: 'Keep the first declaration.', ...remove } };
        continue;
      }
      table.set(key, type);
      if (!isDefault && !pkg.findTarget(key.replace(/^\//, ''))) {
        // Excel leaves these behind itself, in files of shared workbooks.
        yield { rule: 'dangling-content-type', severity: pkg.format === 'pptx' ? 'error' : 'warning', part: CONTENT_TYPES, node: e, message: `A content type is declared for ${label}, which is not in the package.`, fix: { description: 'Remove the declaration.', ...remove } };
      }
    }
    const expected = expectedTypes(pkg);
    if (!root) {
      yield {
        rule: 'missing-content-type', severity: 'error', part: CONTENT_TYPES, message: 'The list of content types is missing.',
        // The next pass of the repair finds the parts that have no type, and adds them.
        fix: { description: 'Build it from the parts in the package.', lossless: true, apply: () => { if (file) file.xmlError = null; pkg.contentTypes(); } },
      };
      return;
    }
    const added = new Set<string>();
    for (const part of [...pkg.parts.values()]) {
      if (part === file) continue;
      const extension = extensionOf(part.name);
      const type = overrides.get(`/${part.name.toLowerCase()}`) ?? defaults.get(extension);
      const wanted = expected.get(part);
      if (type === undefined) {
        const isRels = extension === 'rels';
        const guess = isRels ? OoxmlPackage.RELS_TYPE : wanted ?? BINARY_TYPES.get(extension) ?? (extension === 'xml' ? 'application/xml' : 'application/octet-stream');
        const byExtension = wanted === undefined && extension !== '';
        if (byExtension && added.has(extension)) continue;
        if (byExtension) added.add(extension);
        yield {
          rule: 'missing-content-type', severity: 'error', part: part.name, message: 'The part has no content type.',
          fix: {
            description: `Declare it as ${guess}.`, lossless: true,
            apply: () => (byExtension ? pkg.setDefaultType(extension, guess) : pkg.setContentType(part.name, guess)),
          },
        };
      } else if (wanted?.endsWith('+xml') && type !== wanted && (part.name !== pkg.mainPart || !/\.main\+xml$/i.test(type))) {
        yield {
          rule: 'wrong-content-type', severity: wanted.startsWith('application/vnd.ms-') ? 'warning' : 'error', part: part.name, message: `The part is declared as "${type}".`,
          fix: { description: `Declare it as ${wanted}.`, lossless: true, apply: () => pkg.setContentType(part.name, wanted) },
        };
      }
    }
  },
};

export const mainRelationship: Rule = {
  *check(pkg) {
    const known = pkg.relationships('').some((r) => r.kind === 'officeDocument' && pkg.findTarget(r.resolved)?.name === pkg.mainPart);
    if (known) return;
    yield {
      rule: 'missing-main-relationship', severity: 'error', part: '_rels/.rels', message: `Nothing says that "${pkg.mainPart}" is the main part.`,
      fix: {
        description: 'Add the relationship.', lossless: true,
        apply: () => {
          for (const r of pkg.relationships('')) if (r.kind === 'officeDocument') removeNode(r.element);
          const rels = pkg.get('_rels/.rels');
          if (rels) rels.xmlError = null;
          pkg.addRelationship('', 'officeDocument', pkg.mainPart);
        },
      },
    };
  },
};

const isRelationshipAttribute = (a: XmlAttribute): boolean => a.ns === NS.r || a.ns === R_STRICT;

/** Elements of a part that use relationships, by id. */
function references(root: XmlElement | undefined): Map<string, { e: XmlElement; a: XmlAttribute }[]> {
  const found = new Map<string, { e: XmlElement; a: XmlAttribute }[]>();
  if (!root) return found;
  for (const e of descendants(root)) {
    for (const a of e.attrs) {
      if (!isRelationshipAttribute(a) || a.value === '') continue;
      const list = found.get(a.value);
      if (list) list.push({ e, a });
      else found.set(a.value, [{ e, a }]);
    }
  }
  return found;
}

const ID = /^[\p{L}_][\p{L}\p{N}\p{M}_.\-\u00b7]*$/u;
const LOOKS_EXTERNAL = /^(?:[a-z][a-z0-9+.-]*:|www\.)/i;
// Characters that make Office reject a link. A "%" is only wrong when it starts no escape.
// Backslashes and bars are no better in a URI, but Office writes them in links to files.
const BAD_IN_URI = /[\s<>"{}^`\u0000-\u001f]|%(?![0-9a-fA-F]{2})/;
/** Targets that name no part on purpose: a place in the same part, or a picture Office itself has lost. */
const isPlaceholder = (r: Relationship): boolean => r.target.startsWith('#') || r.target === 'NULL';

export const relationshipSyntax: Rule = {
  *check(pkg) {
    for (const { rels, source } of pkg.relationshipParts()) {
      const seen = new Map<string, Relationship>();
      const list = pkg.relationships(source);
      const ids = new Set(list.map((r) => r.id));
      const numbering = new Numbering();
      let uses: ReturnType<typeof references> | undefined;
      const usesOf = (id: string): { a: XmlAttribute }[] => (uses ??= references(pkg.xml(source)?.root)).get(id) ?? [];
      // An id that is used but not defined is not free either: it would start to mean something else.
      const freeId = (): string => `rId${numbering.free((n) => !ids.has(`rId${n}`) && usesOf(`rId${n}`).length === 0, 1)}`;
      for (const r of list) {
        const base = { severity: 'error' as const, part: rels.name, node: r.element };
        const first = seen.get(r.id);
        if (first && r.id !== '') {
          const same = first.type === r.type && first.target === r.target;
          yield {
            ...base, rule: 'duplicate-relationship-id', message: `Two relationships have the id "${r.id}".`,
            fix: {
              description: same ? 'Remove the copy.' : 'Give the second one an id of its own.', lossless: true,
              apply: () => { if (same) removeNode(r.element); else setAttribute(r.element, 'Id', freeId()); rels.dirty = true; },
            },
          };
        } else if (!ID.test(r.id)) {
          yield {
            ...base, rule: 'invalid-relationship-id', message: `"${r.id}" is not a valid relationship id.`,
            fix: {
              description: 'Rename it here and where it is used.', lossless: true,
              apply: () => {
                const id = freeId();
                setAttribute(r.element, 'Id', id);
                rels.dirty = true;
                if (r.id === '') return;
                for (const { a } of usesOf(r.id)) a.value = id;
                pkg.touch(source);
              },
            },
          };
        }
        if (!first) seen.set(r.id, r);

        const looksExternal = LOOKS_EXTERNAL.test(r.target) || (r.kind === 'hyperlink' && r.target !== '');
        if (!r.external && looksExternal && !isPlaceholder(r) && !pkg.findTarget(r.resolved)) {
          yield {
            ...base, rule: 'external-target-mode', message: `"${r.target}" is outside the package, but the relationship does not say so.`,
            fix: { description: 'Add TargetMode="External".', lossless: true, apply: () => { setAttribute(r.element, 'TargetMode', 'External'); rels.dirty = true; } },
          };
        }
        if ((r.external || looksExternal) && BAD_IN_URI.test(r.target)) {
          yield {
            ...base, rule: 'invalid-target-uri', message: `"${r.target}" holds characters that are not allowed in a URI.`,
            fix: {
              description: 'Percent-encode them.', lossless: true,
              apply: () => {
                const fixed = r.target.trim().replace(new RegExp(BAD_IN_URI, 'g'), (c) => encodeURIComponent(c));
                setAttribute(r.element, 'Target', fixed);
                rels.dirty = true;
              },
            },
          };
        }
      }
    }
  },
};

/** What an element that uses a relationship points to. */
const EXPECTED_KIND: ReadonlyMap<string, string> = new Map(Object.entries({
  sldId: 'slide', sldMasterId: 'slideMaster', sldLayoutId: 'slideLayout', notesMasterId: 'notesMaster', handoutMasterId: 'handoutMaster',
  sheet: 'worksheet', headerReference: 'header', footerReference: 'footer', drawing: 'drawing', tablePart: 'table', chart: 'chart',
}));
const REMOVABLE = new Set([
  'sldId', 'sldLayoutId', 'notesMasterId', 'handoutMasterId', 'sheet', 'headerReference', 'footerReference', 'hyperlink', 'drawing',
  'legacyDrawing', 'legacyDrawingHF', 'picture', 'tablePart', 'pivotCache', 'externalReference', 'control', 'oleObject', 'altChunk',
  'subDoc', 'attachedTemplate', 'externalData', 'userShapes', 'custData', 'tags', 'embeddedFont', 'hlinkClick', 'hlinkHover',
  'hlinkMouseOver', 'snd', 'embedRegular', 'embedBold', 'embedItalic', 'embedBoldItalic', 'regular', 'bold', 'italic', 'boldItalic',
]);
const FRAMES = new Set(['graphicFrame', 'drawing', 'twoCellAnchor', 'oneCellAnchor', 'absoluteAnchor']);

/** True when the workbook has a sheet that can be found. */
const hasSheet = (pkg: OoxmlPackage): boolean => {
  const found = new Set(pkg.relationships(pkg.mainPart).filter((r) => pkg.findTarget(r.resolved)).map((r) => r.id));
  const sheets = child(pkg.xml(pkg.mainPart)?.root, 'sheets');
  return Boolean(sheets) && childElements(sheets!).some((s) => s.attrs.some((a) => isRelationshipAttribute(a) && found.has(a.value)));
};

/** The sheets as they were before some of them were removed: other elements count them. */
const sheetsBefore = new WeakMap<OoxmlPackage, { list: XmlElement; sheets: XmlElement[] }>();
function rememberSheets(pkg: OoxmlPackage, list: XmlElement): void {
  if (!sheetsBefore.has(pkg)) sheetsBefore.set(pkg, { list, sheets: childElements(list) });
}

/** Makes what refers to a sheet by its position follow, after sheets were removed. */
function renumberSheets(pkg: OoxmlPackage): void {
  const before = sheetsBefore.get(pkg);
  const root = pkg.xml(pkg.mainPart)?.root;
  if (!before || !root) return;
  sheetsBefore.delete(pkg);
  const now = new Map(childElements(before.list).map((s, i) => [s, String(i)]));
  const follow = (e: XmlElement, name: string): boolean => {
    const a = attribute(e, name);
    if (!a) return true;
    const place = now.get(before.sheets[Number(a.value)]!);
    if (place !== undefined) a.value = place;
    return place !== undefined;
  };
  const names = child(root, 'definedNames');
  if (names) names.children = names.children.filter((e) => e.type !== 'element' || follow(e, 'localSheetId'));
  for (const view of childElements(child(root, 'bookViews') ?? root)) {
    if (view.local !== 'workbookView') continue;
    for (const name of ['firstSheet', 'activeTab']) if (!follow(view, name)) removeAttribute(view, attribute(view, name)!);
  }
}

/** How to get rid of a use of a relationship that does not exist. Null when that would break the document. */
function dropReference(pkg: OoxmlPackage, e: XmlElement, a: XmlAttribute, sheetsLeft: boolean): { description: string; apply(): void } | null {
  if (e.local === 'hyperlink' && (e.ns === NS.w || get(e, 'location') !== undefined)) {
    return { description: 'Keep the text and remove the link.', apply: () => removeAttribute(e, a) };
  }
  if (e.local === 'blip' || e.local === 'imagedata') return { description: 'Leave the picture empty.', apply: () => removeAttribute(e, a) };
  if (!e.parent) return null; // Without its root, a part is nothing.
  if (e.local === 'svgBlip') return { description: 'Use the fallback picture.', apply: () => removeNode(e.parent!) };
  if (e.local === 'sheet') {
    // A workbook needs one sheet at least.
    return sheetsLeft ? { description: 'Remove the sheet from the workbook.', apply: () => { rememberSheets(pkg, e.parent!); removeNode(e); } } : null;
  }
  if (e.local === 'chart' || e.local === 'relIds') {
    let frame: XmlElement | null = e;
    while (frame && !FRAMES.has(frame.local)) frame = frame.parent;
    if (frame?.parent?.local.endsWith('Anchor')) frame = frame.parent;
    return frame?.parent ? { description: 'Remove the empty frame.', apply: () => removeNode(frame!) } : null;
  }
  if (REMOVABLE.has(e.local)) return { description: `Remove the ${e.local} element.`, apply: () => removeNode(e) };
  if (attributeIsOptional(e, a)) return { description: 'Remove the attribute.', apply: () => removeAttribute(e, a) };
  return null;
}

/** Finds the part a broken target was meant to name, if only one can be meant. */
function findIntended(pkg: OoxmlPackage, byName: Map<string, Part[]>, source: string, r: Relationship): Part | null {
  const fromRoot = pkg.findTarget(resolveTarget('', r.target));
  if (fromRoot) return fromRoot;
  const name = baseName(r.target.replaceAll('\\', '/')).toLowerCase();
  if (name === '') return null;
  // The glossary of a Word document is a document of its own, with its own styles and notes.
  const inGlossary = (path: string): boolean => /(?:^|\/)glossary\//i.test(path);
  const same = (byName.get(name) ?? []).filter((p) => p.name !== source && inGlossary(p.name) === inGlossary(source));
  return same.length === 1 ? same[0]! : null;
}

export const relationshipTargets: Rule = {
  finish: renumberSheets,
  *check(pkg) {
    const sheetsLeft = hasSheet(pkg);
    const byName = new Map<string, Part[]>();
    for (const part of pkg.parts.values()) {
      const name = baseName(part.name).toLowerCase();
      const same = byName.get(name);
      if (!same) byName.set(name, [part]);
      else if (same.length < 3) same.push(part); // more would not make the choice any clearer
    }
    for (const { rels, source } of pkg.relationshipParts()) {
      const sourcePart = source === '' ? undefined : pkg.get(source);
      const list = pkg.relationships(source);
      const uses = references(sourcePart?.xml?.root);
      const readable = source === '' || Boolean(sourcePart?.xml);
      for (const r of list) {
        if (r.external || isPlaceholder(r) || pkg.findTarget(r.resolved)) continue;
        if (r.kind === 'officeDocument' && source === '') continue; // see mainRelationship
        const found: Omit<Found, 'fix'> = {
          rule: 'missing-relationship-target', severity: 'error', part: rels.name, node: r.element,
          message: `The ${r.kind || 'relationship'} "${r.target}" is not in the package.`,
        };
        const intended = findIntended(pkg, byName, source, r);
        if (intended) {
          yield {
            ...found,
            fix: {
              description: `Point to "${intended.name}".`, lossless: true,
              apply: () => { setAttribute(r.element, 'Target', relativeTarget(source, intended.name)); rels.dirty = true; },
            },
          };
          continue;
        }
        const users = uses.get(r.id) ?? [];
        const drops = users.map(({ e, a }) => dropReference(pkg, e, a, sheetsLeft));
        if (!readable || drops.includes(null)) {
          yield { ...found, fix: null };
          continue;
        }
        yield {
          ...found,
          fix: {
            description: users.length === 0 ? 'Remove the relationship; nothing uses it.' : `Remove the relationship. ${[...new Set(drops.map((d) => d!.description))].join(' ')}`,
            lossless: users.length === 0,
            apply: () => {
              removeNode(r.element);
              rels.dirty = true;
              for (const d of drops) d!.apply();
              if (drops.length > 0) sourcePart!.dirty = true;
            },
          },
        };
      }
    }
  },
};

function partsPointedTo(pkg: OoxmlPackage): Set<Part> {
  const pointedTo = new Set<Part>();
  for (const { source } of pkg.relationshipParts()) {
    for (const r of pkg.relationships(source)) {
      const part = pkg.findTarget(r.resolved);
      if (part) pointedTo.add(part);
    }
  }
  return pointedTo;
}

/** Parts the main part is lost without, and that no element of it names: the root element of each kind. */
const IMPLICIT: Record<Format, [kind: string, root: string][]> = {
  docx: [['styles', 'styles'], ['numbering', 'numbering'], ['footnotes', 'footnotes'], ['endnotes', 'endnotes'], ['comments', 'comments']],
  xlsx: [['sharedStrings', 'sst'], ['styles', 'styleSheet']],
  pptx: [],
};

/** The part of such a kind, when the package holds just one and nothing points to it. */
export function lostPart(pkg: OoxmlPackage, kind: string, pointedTo = partsPointedTo(pkg)): Part | undefined {
  const main = pkg.get(pkg.mainPart);
  const local = IMPLICIT[pkg.format].find(([k]) => k === kind)?.[1];
  if (!main?.xml || local === undefined || pkg.relationships(main.name).some((r) => r.kind === kind)) return undefined;
  const { ns } = main.xml.root;
  const folder = main.name.slice(0, -baseName(main.name).length);
  const lost = [...pkg.parts.values()].filter((p) => p.xml?.root.local === local && p.xml.root.ns === ns && p.name === folder + baseName(p.name) && !pointedTo.has(p));
  return lost.length === 1 ? lost[0] : undefined;
}

export const implicitParts: Rule = {
  *check(pkg) {
    const pointedTo = partsPointedTo(pkg);
    for (const [kind] of IMPLICIT[pkg.format]) {
      const part = lostPart(pkg, kind, pointedTo);
      if (!part) continue;
      yield {
        rule: 'missing-relationship', severity: 'error', part: part.name, message: `Nothing points to this part, so its ${kind} are not used.`,
        fix: { description: `Add a relationship from "${pkg.mainPart}".`, lossless: true, apply: () => { pkg.addRelationship(pkg.mainPart, kind, part.name); } },
      };
    }
  },
};

export const relationshipUses: Rule = {
  finish: renumberSheets,
  *check(pkg) {
    const sheetsLeft = hasSheet(pkg);
    const pointedTo = partsPointedTo(pkg);
    const declared = pkg.overrideElements();
    const declaredType = (p: Part): string | undefined => get(declared.get(`/${p.name.toLowerCase()}`), 'ContentType');
    // Parts that nothing points to, by kind. Looked up once, for all the parts that miss one.
    const orphans = new Map<string, string[]>();
    const byName = (a: string, b: string): number => a.localeCompare(b, 'en', { numeric: true });
    const orphansOf = (kind: string): string[] => {
      let names = orphans.get(kind);
      if (!names) {
        const type = typeOfKind(kind, pkg.format);
        names = [...pkg.parts.values()]
          .filter((p) => !pointedTo.has(p) && p.xml && (partKind(p.name) === kind || (type !== undefined && declaredType(p) === type)))
          .map((p) => p.name).sort(byName).map((name) => `part:${name}`);
        orphans.set(kind, names);
      }
      return names;
    };
    for (const { part, root } of pkg.documents()) {
      const uses = references(root);
      if (uses.size === 0) continue;
      const list = pkg.relationships(part.name);
      const ids = new Set(list.map((r) => r.id));
      const dangling = [...uses].filter(([id]) => !ids.has(id));
      if (dangling.length === 0) continue;

      // If one slide has a wrong id and one slide is left without a user, they belong together.
      const wantedKind = (id: string): string | undefined => EXPECTED_KIND.get(uses.get(id)![0]!.e.local);
      const candidates = new Map<string, string[]>();
      for (const kind of new Set(dangling.map(([id]) => wantedKind(id)))) {
        if (!kind) continue;
        const unused = list.filter((r) => r.kind === kind && !uses.has(r.id) && pkg.findTarget(r.resolved)).map((r) => r.id);
        candidates.set(kind, unused.length > 0 ? unused : orphansOf(kind));
      }
      const perKind = new Map<string, number>();
      for (const [id] of dangling) {
        const kind = wantedKind(id);
        if (kind) perKind.set(kind, (perKind.get(kind) ?? 0) + 1);
      }

      const next = new Map<string, number>();
      for (const [id, users] of dangling) {
        const kind = wantedKind(id);
        const { e } = users[0]!;
        const found: Omit<Found, 'fix'> = {
          rule: 'missing-relationship', severity: 'error', part: part.name, node: e, message: `The relationship "${id}" is used but not defined.`,
        };
        const pool = kind ? candidates.get(kind)! : [];
        if (kind && pool.length > 0 && pool.length === perKind.get(kind)) {
          const index = next.get(kind) ?? 0;
          next.set(kind, index + 1);
          const choice = pool[index]!;
          const target = choice.startsWith('part:') ? choice.slice(5) : null;
          yield {
            ...found,
            fix: {
              description: target ? `Define it as "${target}", which nothing else uses.` : `Use "${choice}" instead, the only ${kind} left.`,
              // With several to match, their order is a guess.
              lossless: pool.length === 1,
              apply: () => {
                const newId = target ? pkg.addRelationship(part.name, kind, target) : choice;
                for (const { a } of users) a.value = newId;
                part.dirty = true;
              },
            },
          };
          continue;
        }
        const drops = users.map((u) => dropReference(pkg, u.e, u.a, sheetsLeft));
        yield {
          ...found,
          fix: drops.includes(null) ? null : {
            description: [...new Set(drops.map((d) => d!.description))].join(' '), lossless: false,
            apply: () => { for (const d of drops) d!.apply(); part.dirty = true; },
          },
        };
      }
    }
  },
};

function partKind(name: string): string | undefined {
  return /(?:^|\/)(slide|slideLayout|slideMaster|notesMaster|handoutMaster|header|footer|drawing|table|chart)\d+\.xml$/i.exec(name)?.[1] ??
    (/\/worksheets\/[^/]+\.xml$/i.test(name) ? 'worksheet' : undefined);
}
