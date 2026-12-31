import { KNOWN_PREFIXES, NS } from '../namespaces.js';
import type { Found, OoxmlPackage, Rule } from '../package.js';
import { attribute, descendants, removeAttribute, XMLNS, type XmlElement, type XmlProblemCode } from '../xml.js';

const REPAIRS: Record<XmlProblemCode, [description: string, lossless: boolean]> = {
  'unescaped-ampersand': ['Escape it.', true],
  'unescaped-less-than': ['Escape it.', true],
  'html-entity': ['Write the character itself.', true],
  'invalid-character': ['Leave the character out; XML cannot hold it.', true],
  'malformed-attribute': ['Quote and escape the value.', true],
  'markup-in-text': ['Escape it, so that it shows as text.', true],
  'leading-content': ['Leave it out.', true],
  doctype: ['Leave the DOCTYPE out.', true],
  'undeclared-prefix': ['Declare the prefix.', true],
  'duplicate-attribute': ['Keep the first value.', false],
  'trailing-content': ['Leave it out.', false],
  'unclosed-element': ['Close the element where its parent ends.', false],
  'stray-end-tag': ['Leave the end tag out.', false],
  truncated: ['Close the open elements. What came after the cut is lost already.', false],
  'malformed-markup': ['Keep what can be read.', false],
  'misplaced-declaration': ['Leave it out.', true],
  'unescaped-section-end': ['Escape it.', true],
};

/** True when reading a part already lost something, which writing it would make final. */
export const lostSomething = (pkg: OoxmlPackage): boolean =>
  [...pkg.parts.values()].some((part) => part.xml?.problems.some((p) => p.recovered && !REPAIRS[p.code][1]));

export const wellFormed: Rule = {
  *check(pkg: OoxmlPackage): Iterable<Found> {
    for (const part of [...pkg.parts.values()]) {
      if (part.damaged) {
        yield { rule: 'damaged-entry', severity: 'error', part: part.name, message: 'The data of this part is damaged: it does not match its size or checksum.', fix: null };
      }
      if (part.xmlError !== null) {
        yield { rule: 'unreadable-xml', severity: 'error', part: part.name, message: `This part is not XML: ${part.xmlError}`, fix: null };
        continue;
      }
      if (!part.xml) continue;
      if (part.encodingProblem) {
        yield {
          rule: 'wrong-encoding', severity: 'error', part: part.name, message: `This part ${part.encodingProblem}.`,
          fix: { description: 'Write it as UTF-8.', lossless: true, apply: () => { part.encodingProblem = null; part.dirty = true; } },
        };
      }
      for (const p of [...part.xml.problems]) {
        const [description, lossless] = REPAIRS[p.code];
        yield {
          rule: 'malformed-xml', severity: 'error', part: part.name, line: p.line, column: p.column,
          message: `The XML is not well formed: ${p.detail}${p.count > 1 ? ` (${p.count} times)` : ''}.`,
          fix: !p.recovered ? null : {
            description, lossless,
            apply: () => {
              part.xml!.problems.splice(part.xml!.problems.indexOf(p), 1);
              part.dirty = true;
            },
          },
        };
      }
    }
  },
};

function declaredPrefixes(e: XmlElement): Set<string> {
  const prefixes = new Set<string>();
  for (let n: XmlElement | null = e; n; n = n.parent) {
    for (const a of n.attrs) if (a.prefix === 'xmlns') prefixes.add(a.local);
  }
  return prefixes;
}

/** Markup compatibility attributes name prefixes; tools that rewrite XML often drop their declarations. */
export const ignorable: Rule = {
  *check(pkg) {
    for (const { part, root } of pkg.documents()) {
      for (const e of descendants(root)) {
        const list = attribute(e, 'Ignorable', NS.mc) ?? (e.ns === NS.mc && e.local === 'Choice' ? attribute(e, 'Requires') : undefined);
        if (!list) continue;
        const declared = declaredPrefixes(e);
        const missing = [...new Set(list.value.split(/\s+/))].filter((p) => p !== '' && !declared.has(p));
        if (missing.length === 0) continue;
        const unknown = new Set(missing.filter((p) => !KNOWN_PREFIXES.has(p)));
        const isChoice = list.local === 'Requires';
        yield {
          rule: 'undeclared-ignorable', severity: 'error', part: part.name, node: e,
          message: `mc:${list.local} names ${missing.map((p) => `"${p}"`).join(', ')}, which is not declared as a prefix.`,
          fix: isChoice && unknown.size > 0 ? null : {
            description: unknown.size > 0 ? 'Declare the known prefixes and remove the others from the list.' : 'Declare the prefix.',
            lossless: true,
            apply: () => {
              for (const p of missing) {
                const uri = KNOWN_PREFIXES.get(p);
                if (uri) e.attrs.push({ prefix: 'xmlns', local: p, ns: XMLNS, value: uri });
              }
              list.value = list.value.split(/\s+/).filter((p) => p !== '' && !unknown.has(p)).join(' ');
              if (list.value === '') removeAttribute(e, list);
              part.dirty = true;
            },
          },
        };
      }
    }
  },
};
