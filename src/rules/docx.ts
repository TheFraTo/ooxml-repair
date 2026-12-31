import { NS } from '../namespaces.js';
import { Numbering, type Found, type Rule } from '../package.js';
import { attribute, childElements, createElement, descendants, get, insertChild, removeAttribute, removeNode, type XmlElement } from '../xml.js';
import { lostPart } from './opc.js';

const isW = (e: XmlElement, local: string): boolean => e.ns === NS.w && e.local === local;

/** Word calls a file corrupt when a cell, header or text box does not end with a paragraph. */
export const lastParagraph: Rule = {
  formats: ['docx'],
  *check(pkg) {
    for (const { part, root } of pkg.documents()) {
      for (const e of descendants(root)) {
        if (e.ns !== NS.w || !/^(?:tc|hdr|ftr|txbxContent)$/.test(e.local)) continue;
        const last = childElements(e).filter((c) => /^(?:p|tbl|sdt|customXml|altChunk|ins|del|moveFrom|moveTo|AlternateContent)$/.test(c.local)).at(-1);
        if (last && last.local !== 'tbl' && last.local !== 'altChunk') continue;
        yield {
          rule: 'missing-paragraph', severity: 'error', part: part.name, node: e,
          message: last ? `<w:${e.local}> must end with a paragraph, not with a table.` : `<w:${e.local}> holds no paragraph.`,
          fix: { description: 'Add an empty paragraph.', lossless: true, apply: () => { insertChild(e, createElement(e, 'p')); part.dirty = true; } },
        };
      }
    }
  },
};

export const emptyTable: Rule = {
  formats: ['docx'],
  *check(pkg) {
    for (const { part, root } of pkg.documents()) {
      for (const e of descendants(root)) {
        const isTable = isW(e, 'tbl');
        if (!isTable && !isW(e, 'tr')) continue;
        const holds = childElements(e).some((c) => !/^(?:tblPr|tblGrid|tblPrEx|trPr|bookmarkStart|bookmarkEnd|proofErr)$/.test(c.local));
        if (holds) continue;
        yield {
          rule: 'empty-table', severity: 'error', part: part.name, node: e, message: isTable ? 'The table has no rows.' : 'The table row has no cells.',
          fix: { description: 'Remove it; it shows nothing.', lossless: true, apply: () => { removeNode(e); part.dirty = true; } },
        };
      }
    }
  },
};

export const drawingIds: Rule = {
  formats: ['docx'],
  *check(pkg) {
    for (const { part, root } of pkg.documents()) {
      // The two branches of an AlternateContent describe one drawing, so they may share an id.
      const drawings = [...outsideFallback(root)].filter((e) => e.local === 'docPr' && e.ns.endsWith('/wordprocessingDrawing'));
      const used = new Set(drawings.map((e) => get(e, 'id')));
      const seen = new Set<string>();
      const numbering = new Numbering();
      for (const e of drawings) {
        const id = attribute(e, 'id');
        if (!id) continue;
        if (!seen.has(id.value)) { seen.add(id.value); continue; }
        yield {
          rule: 'duplicate-drawing-id', severity: 'warning', part: part.name, node: e, message: `Two drawings have the id ${id.value}.`,
          fix: {
            description: 'Give this one an id of its own.', lossless: true,
            apply: () => { id.value = String(numbering.free((n) => !used.has(String(n)), 1)); part.dirty = true; },
          },
        };
      }
    }
  },
};

export function* outsideFallback(from: XmlElement): Generator<XmlElement> {
  const work: XmlElement[] = [from];
  while (work.length > 0) {
    const e = work.pop()!;
    if (e.ns === NS.mc && e.local === 'Fallback') continue;
    yield e;
    for (let i = e.children.length - 1; i >= 0; i--) {
      const c = e.children[i]!;
      if (c.type === 'element') work.push(c);
    }
  }
}

/** w14:paraId and w14:textId are hex numbers from 1 to 7FFFFFFF, and paraId is unique in its part. */
export const paragraphIds: Rule = {
  formats: ['docx'],
  *check(pkg) {
    // Comment threads refer to paragraphs by id; those must keep theirs.
    const referenced = new Set<string>();
    for (const { root } of pkg.documents()) {
      if (/^comments(?:Ex|Ids)$/.test(root.local)) for (const e of childElements(root)) for (const a of e.attrs) referenced.add(a.value.toUpperCase());
    }
    for (const { part, root } of pkg.documents()) {
      const seen = new Set<string>();
      for (const e of outsideFallback(root)) {
        for (const a of [...e.attrs]) {
          if (a.ns !== NS.w14 || (a.local !== 'paraId' && a.local !== 'textId')) continue;
          const valid = /^[0-7][0-9A-F]{7}$/i.test(a.value) && !/^0+$/.test(a.value);
          const repeated = a.local === 'paraId' && seen.has(a.value.toUpperCase());
          if (a.local === 'paraId') seen.add(a.value.toUpperCase());
          if (valid && !repeated) continue;
          yield {
            rule: 'invalid-paragraph-id', severity: 'error', part: part.name, node: e,
            message: valid ? `Two paragraphs have the id ${a.value}.` : `w14:${a.local}="${a.value}" is not between 00000001 and 7FFFFFFF.`,
            fix: referenced.has(a.value.toUpperCase()) && !repeated ? null : {
              description: 'Remove the id; Word makes a new one.', lossless: true, apply: () => { removeAttribute(e, a); part.dirty = true; },
            },
          };
        }
      }
    }
  },
};

const NOTES: Record<string, string> = { footnoteReference: 'footnote', endnoteReference: 'endnote', commentReference: 'comment', commentRangeStart: 'comment', commentRangeEnd: 'comment' };

export const missingNotes: Rule = {
  formats: ['docx'],
  *check(pkg): Iterable<Found> {
    const idsOf = new Map<string, Set<string>>();
    /** The notes a part can refer to: its own, as in the glossary, or those of the document. */
    const ids = (source: string, kind: string): Set<string> => {
      const key = `${kind} ${source}`;
      let known = idsOf.get(key);
      if (!known) {
        const own = pkg.targetsOf(source, `${kind}s`);
        const lost = source === pkg.mainPart ? lostPart(pkg, `${kind}s`) : undefined;
        if (lost) own.push(lost);
        known = own.length === 0 && source !== pkg.mainPart ? ids(pkg.mainPart, kind) : new Set(
          own.flatMap((p) => (p.xml ? childElements(p.xml.root) : [])).filter((e) => e.local === kind).map((e) => get(e, 'id', NS.w) ?? ''),
        );
        idsOf.set(key, known);
      }
      return known;
    };
    for (const { part, root } of pkg.documents()) {
      for (const e of descendants(root)) {
        const kind = e.ns === NS.w && Object.hasOwn(NOTES, e.local) ? NOTES[e.local]! : undefined;
        if (!kind) continue;
        const id = get(e, 'id', NS.w) ?? '';
        if (ids(part.name, kind).has(id)) continue;
        yield {
          rule: 'missing-note', severity: 'error', part: part.name, node: e, message: `The text refers to ${kind} "${id}", which does not exist.`,
          fix: { description: 'Remove the reference mark.', lossless: false, apply: () => { removeNode(e); part.dirty = true; } },
        };
      }
    }
  },
};
