import { NS } from '../namespaces.js';
import { NUMBER } from '../numbers.js';
import type { Rule } from '../package.js';
import { child, childElements, descendants, get, removeNode, textOf } from '../xml.js';

/** What Office writes for a cell that holds an error. */
const ERROR_VALUE = /^#(?:N\/A|REF!|VALUE!|DIV\/0!|NUM!|NAME\?|NULL!|SPILL!|CALC!|GETTING_DATA)$/;

export const chartValues: Rule = {
  *check(pkg) {
    for (const { part, root } of pkg.documents()) {
      if (root.local !== 'chartSpace' || root.ns !== NS.c) continue;
      for (const cache of descendants(root)) {
        if (cache.local !== 'numCache' && cache.local !== 'numLit') continue;
        for (const point of childElements(cache)) {
          if (point.local !== 'pt') continue;
          const v = child(point, 'v');
          const text = v ? textOf(v) : '';
          if (NUMBER.test(text) || ERROR_VALUE.test(text)) continue;
          const empty = text.trim() === '';
          yield {
            rule: 'invalid-chart-value', severity: 'error', part: part.name, node: point,
            message: empty ? 'A chart value is empty.' : `A chart value is "${text.slice(0, 40)}", which is not a number.`,
            fix: { description: 'Leave a gap in the chart.', lossless: empty, apply: () => { removeNode(point); part.dirty = true; } },
          };
        }
      }
    }
  },
};

/** PptxGenJS gives every chart three axis ids, even where only two axes exist. */
export const chartAxes: Rule = {
  *check(pkg) {
    for (const { part, root } of pkg.documents()) {
      if (root.local !== 'chartSpace' || root.ns !== NS.c) continue;
      for (const area of descendants(root)) {
        if (area.local !== 'plotArea') continue;
        const children = childElements(area);
        const axes = new Set(children.filter((e) => /^(?:cat|val|date|ser)Ax$/.test(e.local)).map((e) => get(child(e, 'axId'), 'val')));
        for (const chart of children) {
          const ids = childElements(chart).filter((e) => e.local === 'axId');
          if (!chart.local.endsWith('Chart') || ids.length < 3) continue;
          const unknown = ids.filter((e) => !axes.has(get(e, 'val')));
          if (unknown.length === 0 || ids.length - unknown.length < 2) continue;
          yield {
            rule: 'dangling-chart-axis', severity: 'warning', part: part.name, node: unknown[0]!, message: 'The chart names an axis that does not exist.',
            fix: { description: 'Remove the reference.', lossless: true, apply: () => { for (const e of unknown) removeNode(e); part.dirty = true; } },
          };
        }
      }
    }
  },
};
