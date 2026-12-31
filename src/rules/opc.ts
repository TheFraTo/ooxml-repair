import { NS } from '../namespaces.js';
import {
  baseName, CONTENT_TYPES, extensionOf, Numbering, OoxmlPackage, relativeTarget, resolveTarget,
  type Found, type Part, type Relationship, type Rule,
} from '../package.js';
import { attributeIsOptional, SCHEMA } from '../schema.js';
import type { Format } from '../types.js';
import {
  childElements, descendants, get, removeAttribute, removeNode, setAttribute,
  type XmlAttribute, type XmlElement,
} from '../xml.js';

const R_STRICT = 'http://purl.oclc.org/ooxml/officeDocument/relationships';

const MAIN_TYPES: Record<Format, string> = {
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml',
};

const BINARY_TYPES: Record<string, string> = {
  png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', jpe: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp',
  tif: 'image/tiff', tiff: 'image/tiff', svg: 'image/svg+xml', webp: 'image/webp', emf: 'image/x-emf', wmf: 'image/x-wmf', ico: 'image/x-icon',
  vml: 'application/vnd.openxmlformats-officedocument.vmlDrawing', bin: 'application/vnd.openxmlformats-officedocument.oleObject',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  mp3: 'audio/mpeg', m4a: 'audio/mp4', wav: 'audio/wav', mp4: 'video/mp4', m4v: 'video/mp4', mov: 'video/quicktime', avi: 'video/x-msvideo', wmv: 'video/x-ms-wmv',
  odttf: 'application/vnd.openxmlformats-officedocument.obfuscatedFont', fntdata: 'application/x-fontdata',
  rtf: 'application/rtf', html: 'text/html', htm: 'text/html', txt: 'text/plain', json: 'application/json',
};

const typesByKind = new Map<string, Set<string>>();
for (const [type, contentType] of SCHEMA.parts) {
  if (!contentType.endsWith('+xml')) continue;
  const kind = type.slice(type.lastIndexOf('/') + 1);
  if (!typesByKind.has(kind)) typesByKind.set(kind, new Set());
  typesByKind.get(kind)!.add(contentType);
}
typesByKind.delete('officeDocument');
typesByKind.set('core-properties', new Set(['application/vnd.openxmlformats-package.core-properties+xml']));

const FAMILY: Record<Format, string> = { docx: '.wordprocessingml.', xlsx: '.spreadsheetml.', pptx: '.presentationml.' };

/** The one content type that parts of a kind can have. Some kinds, such as "styles", differ between applications. */
function typeOfKind(kind: string, format: Format): string | undefined {
  const all = [...(typesByKind.get(kind) ?? [])];
  const own = all.length > 1 ? all.filter((t) => t.includes(FAMILY[format])) : all;
  return own.length === 1 ? own[0] : undefined;
}

/** The content type a part must have, going by what points to it. */
function expectedTypes(pkg: OoxmlPackage): Map<Part, string> {
  const expected = new Map<Part, string>();
  const add = (source: string): void => {
    for (const r of pkg.relationships(source)) {
      const type = typeOfKind(r.kind, pkg.format);
      const part = pkg.findTarget(r.resolved);
      if (part && type && !expected.has(part)) expected.set(part, type);
    }
  };
  for (const { source } of pkg.relationshipParts()) add(source);
  const main = pkg.get(pkg.mainPart);
  if (main) expected.set(main, MAIN_TYPES[pkg.format]);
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
        const guess = isRels ? OoxmlPackage.RELS_TYPE : wanted ?? BINARY_TYPES[extension] ?? (extension === 'xml' ? 'application/xml' : 'application/octet-stream');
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
      } else if (wanted !== undefined && type !== wanted && (part.name !== pkg.mainPart || !/\.main\+xml$/i.test(type))) {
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
      const freeId = (): string => `rId${numbering.free((n) => !ids.has(`rId${n}`), 1)}`;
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
                for (const { a } of references(pkg.xml(source)?.root).get(r.id) ?? []) a.value = id;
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
const EXPECTED_KIND: Record<string, string> = {
  sldId: 'slide', sldMasterId: 'slideMaster', sldLayoutId: 'slideLayout', notesMasterId: 'notesMaster', handoutMasterId: 'handoutMaster',
  sheet: 'worksheet', headerReference: 'header', footerReference: 'footer', drawing: 'drawing', tablePart: 'table', chart: 'chart',
};
const REMOVABLE = new Set([
  'sldId', 'sldLayoutId', 'notesMasterId', 'handoutMasterId', 'sheet', 'headerReference', 'footerReference', 'hyperlink', 'drawing',
  'legacyDrawing', 'legacyDrawingHF', 'picture', 'tablePart', 'pivotCache', 'externalReference', 'control', 'oleObject', 'altChunk',
  'subDoc', 'attachedTemplate', 'externalData', 'userShapes', 'custData', 'tags', 'embeddedFont', 'hlinkClick', 'hlinkHover',
  'hlinkMouseOver', 'snd', 'embedRegular', 'embedBold', 'embedItalic', 'embedBoldItalic', 'regular', 'bold', 'italic', 'boldItalic',
]);
const FRAMES = new Set(['graphicFrame', 'drawing', 'twoCellAnchor', 'oneCellAnchor', 'absoluteAnchor']);

/** How to get rid of a use of a relationship that does not exist. Null when that would break the document. */
function dropReference(e: XmlElement, a: XmlAttribute): { description: string; apply(): void } | null {
  if (e.local === 'hyperlink' && (e.ns === NS.w || get(e, 'location') !== undefined)) {
    return { description: 'Keep the text and remove the link.', apply: () => removeAttribute(e, a) };
  }
  if (e.local === 'blip' || e.local === 'imagedata') return { description: 'Leave the picture empty.', apply: () => removeAttribute(e, a) };
  if (e.local === 'svgBlip') return { description: 'Use the fallback picture.', apply: () => removeNode(e.parent ?? e) };
  if (e.local === 'sheet' && childElements(e.parent!).length < 2) return null;
  if (e.local === 'chart' || e.local === 'relIds') {
    let frame: XmlElement | null = e;
    while (frame && !FRAMES.has(frame.local)) frame = frame.parent;
    if (frame?.parent?.local.endsWith('Anchor')) frame = frame.parent;
    return frame ? { description: 'Remove the empty frame.', apply: () => removeNode(frame) } : null;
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
  const same = (byName.get(name) ?? []).filter((p) => p.name !== source);
  return same.length === 1 ? same[0]! : null;
}

export const relationshipTargets: Rule = {
  *check(pkg) {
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
        const drops = users.map(({ e, a }) => dropReference(e, a));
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

export const relationshipUses: Rule = {
  *check(pkg) {
    const pointedTo = new Set<Part>();
    for (const { source } of pkg.relationshipParts()) {
      for (const r of pkg.relationships(source)) {
        const part = pkg.findTarget(r.resolved);
        if (part) pointedTo.add(part);
      }
    }
    const declared = pkg.overrideElements();
    const declaredType = (p: Part): string | undefined => get(declared.get(`/${p.name.toLowerCase()}`), 'ContentType');
    for (const { part, root } of pkg.documents()) {
      const uses = references(root);
      if (uses.size === 0) continue;
      const list = pkg.relationships(part.name);
      const ids = new Set(list.map((r) => r.id));
      const dangling = [...uses].filter(([id]) => !ids.has(id));
      if (dangling.length === 0) continue;

      // If one slide has a wrong id and one slide is left without a user, they belong together.
      const wantedKind = (id: string): string | undefined => EXPECTED_KIND[uses.get(id)![0]!.e.local];
      const candidates = new Map<string, string[]>();
      const byName = (a: string, b: string): number => a.localeCompare(b, 'en', { numeric: true });
      for (const kind of new Set(dangling.map(([id]) => wantedKind(id)))) {
        if (!kind) continue;
        const unused = list.filter((r) => r.kind === kind && !uses.has(r.id) && pkg.findTarget(r.resolved)).map((r) => r.id);
        const type = typeOfKind(kind, pkg.format);
        const orphans = [...pkg.parts.values()]
          .filter((p) => !pointedTo.has(p) && p.xml && (partKind(p.name) === kind || (type !== undefined && declaredType(p) === type)))
          .map((p) => p.name).sort(byName).map((name) => `part:${name}`);
        candidates.set(kind, unused.length > 0 ? unused : orphans);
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
        const drops = users.map((u) => dropReference(u.e, u.a));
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
