import { NS } from '../namespaces.js';
import { elementIn, Numbering, relativeTarget, relsNameOf, type OoxmlPackage, type Part, type Rule } from '../package.js';
import { attribute, child, childElements, descendants, get, insertChild, removeNode, setAttribute, type XmlElement } from '../xml.js';
import { outsideFallback } from './docx.js';

const SLIDE_ROOTS = new Set(['sld', 'sldLayout', 'sldMaster', 'notes', 'notesMaster', 'handoutMaster']);

export const shapeIds: Rule = {
  formats: ['pptx'],
  *check(pkg) {
    for (const { part, root } of pkg.documents()) {
      if (root.ns !== NS.p || !SLIDE_ROOTS.has(root.local)) continue;
      const shapes = [...outsideFallback(root)].filter((e) => e.local === 'cNvPr' && e.ns === NS.p);
      const seen = new Set<string>();
      let highest = 1;
      for (const e of shapes) {
        const n = Number(get(e, 'id'));
        if (n < 2 ** 31 - 1 && n > highest) highest = n;
      }
      for (const e of shapes) {
        const id = attribute(e, 'id');
        if (!id) continue;
        if (!seen.has(id.value)) { seen.add(id.value); continue; }
        yield {
          rule: 'duplicate-shape-id', severity: 'warning', part: part.name, node: e, message: `Two shapes on this slide have the id ${id.value}.`,
          fix: { description: 'Give this one an id of its own.', lossless: true, apply: () => { id.value = String(++highest); part.dirty = true; } },
        };
      }
    }
  },
};

/** Slides are numbered from 256; masters and their layouts share the numbers from 2147483648. */
export const slideIds: Rule = {
  formats: ['pptx'],
  *check(pkg) {
    const presentation = pkg.get(pkg.mainPart);
    if (!presentation?.xml) return;
    const root = presentation.xml.root;
    const items = (part: Part, parent: XmlElement | undefined, local: string): { part: Part; e: XmlElement }[] =>
      parent ? childElements(parent).filter((e) => e.local === local).map((e) => ({ part, e })) : [];
    const slides = items(presentation, child(root, 'sldIdLst'), 'sldId');
    const masters = items(presentation, child(root, 'sldMasterIdLst'), 'sldMasterId');
    for (const part of new Set(pkg.targetsOf(pkg.mainPart, 'slideMaster'))) {
      if (part.xml) for (const item of items(part, child(part.xml.root, 'sldLayoutIdLst'), 'sldLayoutId')) masters.push(item);
    }
    const sections = new Map<string | undefined, XmlElement[]>();
    for (const e of descendants(root)) {
      if (e.local !== 'sldId' || e.ns === NS.p) continue;
      const same = sections.get(get(e, 'id'));
      if (same) same.push(e);
      else sections.set(get(e, 'id'), [e]);
    }

    for (const [list, low, high] of [[slides, 256, 2 ** 31 - 1], [masters, 2 ** 31, 2 ** 32 - 1]] as const) {
      const used = new Set(list.map(({ e }) => get(e, 'id')));
      const seen = new Set<string>();
      const numbering = new Numbering();
      for (const { part, e } of list) {
        const id = get(e, 'id');
        const valid = id !== undefined && /^\d{1,10}$/.test(id) && Number(id) >= low && Number(id) <= high;
        // The id of a master or a layout may be left out.
        if (id === undefined && list === masters) continue;
        if (valid && !seen.has(id)) { seen.add(id); continue; }
        yield {
          rule: 'invalid-slide-id', severity: 'error', part: part.name, node: e,
          message: valid ? `The id ${id} is used twice.` : `The id "${id ?? ''}" is not between ${low} and ${high}.`,
          fix: {
            description: 'Give it an id of its own.', lossless: true,
            apply: () => {
              const n = String(numbering.free((i) => !used.has(String(i)), low));
              setAttribute(e, 'id', n);
              if (!valid) {
                for (const s of sections.get(id) ?? []) setAttribute(s, 'id', n);
                sections.delete(id);
              }
              part.dirty = true;
            },
          },
        };
      }
    }
  },
};

/**
 * Every master needs a theme part of its own. PowerPoint overlooks a notes
 * master that shares one only while notesMasterIdLst is out of order, so this
 * must be repaired before the order is.
 */
export const sharedThemes: Rule = {
  formats: ['pptx'],
  *check(pkg) {
    const owners = new Map<Part, string>();
    const masters = ['slideMaster', 'notesMaster', 'handoutMaster'].flatMap((kind) => pkg.targetsOf(pkg.mainPart, kind));
    let copied = 0;
    for (const master of masters) {
      const relationship = pkg.relationships(master.name).find((r) => r.kind === 'theme');
      const theme = pkg.findTarget(relationship?.resolved ?? null);
      if (!relationship || !theme) continue;
      const owner = owners.get(theme);
      if (owner === undefined) { owners.set(theme, master.name); continue; }
      copied += pkg.sizeOf(theme.name) + pkg.sizeOf(relsNameOf(theme.name));
      yield {
        rule: 'shared-theme', severity: isInert(pkg, master) ? 'warning' : 'error', part: master.name,
        message: `This master uses "${theme.name}", which already belongs to "${owner}".`,
        fix: !pkg.canCopy(copied) ? null : {
          description: 'Give it a copy of the theme.', lossless: true,
          apply: () => {
            const copy = pkg.freeName(theme.name);
            pkg.copyPart(theme.name, copy);
            if (pkg.get(relsNameOf(theme.name))) pkg.copyPart(relsNameOf(theme.name), relsNameOf(copy));
            pkg.setContentType(copy, 'application/vnd.openxmlformats-officedocument.theme+xml');
            setAttribute(relationship.element, 'Target', relativeTarget(master.name, copy));
            pkg.touch(relsNameOf(master.name));
          },
        },
      };
    }
  },
};

function isInert(pkg: OoxmlPackage, master: Part): boolean {
  const presentation = pkg.xml(pkg.mainPart)?.root;
  const list = presentation ? childElements(presentation).map((e) => e.local) : [];
  return master.xml?.root.local === 'notesMaster' && list.includes('sldIdLst') && list.indexOf('notesMasterIdLst') > list.indexOf('sldIdLst');
}

export const slideLayouts: Rule = {
  formats: ['pptx'],
  *check(pkg) {
    const layouts = pkg.targetsOf(pkg.mainPart, 'slideMaster').flatMap((m) => pkg.targetsOf(m.name, 'slideLayout'));
    for (const slide of pkg.targetsOf(pkg.mainPart, 'slide')) {
      const own = pkg.relationships(slide.name).filter((r) => r.kind === 'slideLayout');
      if (own.length === 1) continue;
      const first = layouts[0];
      yield {
        rule: 'missing-slide-layout', severity: 'error', part: slide.name,
        message: own.length === 0 ? 'The slide names no layout.' : `The slide names ${own.length} layouts; it must name one.`,
        fix: own.length > 1 ? {
          description: 'Keep the first one.', lossless: true,
          apply: () => { for (const r of own.slice(1)) removeNode(r.element); pkg.touch(relsNameOf(slide.name)); },
        } : first ? {
          description: `Use "${first.name}".`, lossless: true, apply: () => { pkg.addRelationship(slide.name, 'slideLayout', first.name); },
        } : null,
      };
    }
  },
};

export const strandedAnimations: Rule = {
  formats: ['pptx'],
  *check(pkg) {
    for (const { part, root } of pkg.documents()) {
      if (root.ns !== NS.p || !SLIDE_ROOTS.has(root.local)) continue;
      const elements = [...descendants(root)];
      const timing = elements.find((e) => e.local === 'timing' && e.ns === NS.p);
      if (!timing) continue;
      const shapes = new Set(elements.filter((e) => e.local === 'cNvPr').map((e) => get(e, 'id')));
      const gone = [...descendants(timing)].map((e) => get(e, 'spid')).find((id) => id !== undefined && !shapes.has(id));
      if (gone === undefined) continue;
      yield {
        rule: 'stranded-animation', severity: 'error', part: part.name, node: timing, message: `An animation moves shape ${gone}, which is not on the slide.`,
        fix: { description: 'Remove the animations of this slide.', lossless: false, apply: () => { removeNode(timing); part.dirty = true; } },
      };
    }
  },
};

/** How many cells the repair may add. A padded table is as large as its grid, and a tiny file must not ask for a huge one. */
const MAX_NEW_CELLS = 100_000;

export const raggedTables: Rule = {
  formats: ['pptx'],
  *check(pkg) {
    let added = 0;
    for (const { part, root } of pkg.documents()) {
      for (const table of descendants(root)) {
        if (table.local !== 'tbl' || table.ns !== NS.a) continue;
        const grid = child(table, 'tblGrid');
        if (!grid) continue;
        const rows = childElements(table).filter((e) => e.local === 'tr');
        const counts = rows.map((r) => childElements(r).filter((c) => c.local === 'tc').length);
        const columns = childElements(grid).filter((c) => c.local === 'gridCol');
        const width = counts.reduce((a, b) => Math.max(a, b), columns.length);
        if (columns.length === width && counts.every((n) => n === width)) continue;
        const missing = counts.reduce((sum, n) => sum + width - n, width - columns.length);
        const reasonable = added + missing <= MAX_NEW_CELLS;
        if (reasonable) added += missing;
        yield {
          rule: 'ragged-table', severity: 'error', part: part.name, node: table,
          message: `The table defines ${columns.length} columns, but its rows have ${[...new Set(counts)].slice(0, 5).join(', ')} cells.`,
          fix: !reasonable ? null : {
            description: 'Add empty cells and columns until they match.', lossless: true,
            apply: () => {
              const last = get(columns.at(-1), 'w') ?? '';
              const w = /^\d{1,10}$/.test(last) ? last : '914400';
              for (let n = columns.length; n < width; n++) insertChild(grid, elementIn(grid, NS.a, 'gridCol', { w }));
              rows.forEach((row, i) => {
                for (let n = counts[i]!; n < width; n++) {
                  const make = (local: string, children: XmlElement[] = []): XmlElement => elementIn(row, NS.a, local, {}, children);
                  const cell = make('tc', [make('txBody', [make('bodyPr'), make('p')]), make('tcPr')]);
                  const at = row.children.findLastIndex((c) => c.type === 'element' && c.local === 'tc') + 1;
                  insertChild(row, cell, at);
                }
              });
              part.dirty = true;
            },
          },
        };
      }
    }
  },
};
