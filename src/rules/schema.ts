import { nearestHighlight, parseColor } from '../color.js';
import { NS } from '../namespaces.js';
import { elementIn, type Found, type Part, type Rule } from '../package.js';
import { enumValues, keyOf, rootType, type AttributeSpec, type ElementType, type Slot } from '../schema.js';
import { NUMBER } from '../numbers.js';
import type { Severity } from '../types.js';
import {
  childElements, insertChild, qualifiedName, isSameTree, removeAttribute, removeNode,
  type XmlAttribute, type XmlElement, type XmlNode,
} from '../xml.js';

/** Namespaces the tables cover completely, so that an unlisted child is a mistake and not an extension. */
const CORE = new Set<string>([
  NS.w, NS.x, NS.p, NS.a, NS.c,
  'http://schemas.openxmlformats.org/drawingml/2006/picture',
  'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
  'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
]);

/** The SDK lists the children of these as a sequence; the standard, Excel and every library allow any order. */
const UNORDERED = new Set([`${NS.x}|font`, `${NS.x}|rPr`]);

/** In the standard and in many old files, but dropped from the SDK's tables along with the feature. Word ignores them. */
const RETIRED = new Set(['smartTag', 'smartTagType', 'doNotEmbedSmartTags', 'saveSmartTagsAsXml'].map((n) => `${NS.w}|${n}`));

export const schema: Rule = {
  *check(pkg) {
    if (pkg.strict) return;
    for (const { part, root } of pkg.documents()) {
      const type = rootType(root);
      if (!type || !CORE.has(root.ns)) continue;
      const work: { e: XmlElement; type: ElementType; slot: Slot | null }[] = [{ e: root, type, slot: null }];
      while (work.length > 0) {
        const { e, type, slot } = work.pop()!;
        yield* checkAttributes(part, e, type, slot);
        if (!type.children) continue;
        const typed = childElements(e).map((c) => ({ c, found: lookup(c, type) }));
        yield* checkChildren(part, e, type, slot, typed);
        for (const { c, found } of typed) {
          if (isAlternate(c)) {
            for (const branch of childElements(c)) {
              for (const inner of childElements(branch)) {
                const known = type.children.byKey.get(keyOf(inner));
                if (known) work.push({ e: inner, type: known.type, slot: known.slot });
              }
            }
          } else if (found) work.push({ e: c, type: found.type, slot: found.slot });
        }
      }
    }
  },
};

const isAlternate = (e: XmlElement): boolean => e.ns === NS.mc && e.local === 'AlternateContent';

/** Finds the place of a child. AlternateContent stands where its content would. */
function lookup(c: XmlElement, type: ElementType): { slot: Slot; type: ElementType } | undefined {
  if (!isAlternate(c)) return type.children!.byKey.get(keyOf(c));
  for (const branch of childElements(c)) {
    for (const inner of childElements(branch)) {
      const found = type.children!.byKey.get(keyOf(inner));
      if (found) return found;
    }
  }
  return undefined;
}

type Typed = { c: XmlElement; found: ReturnType<typeof lookup> }[];

/** Word forgives missing pieces that PowerPoint and Excel do not. */
const severityOf = (e: XmlElement): Severity => (e.ns === NS.w ? 'warning' : 'error');

function* checkChildren(part: Part, e: XmlElement, type: ElementType, slot: Slot | null, typed: Typed): Iterable<Found> {
  const { slots, ordered, open } = type.children!;
  const dirty = (): void => { part.dirty = true; };

  for (const { c, found } of typed) {
    if (found || open || isAlternate(c) || !CORE.has(c.ns) || RETIRED.has(keyOf(c))) continue;
    yield {
      rule: 'unexpected-element', severity: 'error', part: part.name, node: c,
      message: `<${qualifiedName(c)}> is not allowed inside <${qualifiedName(e)}>.`, fix: null,
    };
  }

  if (!ordered) return;
  const count = new Map<Slot, XmlElement[]>();
  let highest = -1;
  let late: XmlElement | null = null;
  for (const { c, found } of typed) {
    if (!found) continue;
    if (found.slot.index < highest) late ??= c;
    else highest = found.slot.index;
    if (isAlternate(c)) continue;
    const same = count.get(found.slot);
    if (same) same.push(c);
    else count.set(found.slot, [c]);
  }

  if (late && !UNORDERED.has(keyOf(e))) {
    // PptxGenJS writes notesMasterIdLst after sldIdLst, and PowerPoint reads it.
    const tolerated = e.local === 'presentation' && late.local === 'notesMasterIdLst';
    yield {
      rule: 'element-order', severity: tolerated ? 'warning' : 'error', part: part.name, node: late,
      message: `<${qualifiedName(late)}> comes too late inside <${qualifiedName(e)}>; the order of elements is fixed.`,
      fix: { description: 'Put the elements in the right order.', lossless: true, apply: () => { sortChildren(e, type); dirty(); } },
    };
  }

  for (const [s, list] of count) {
    if (!s.once || list.length < 2) continue;
    const last = list.at(-1)!;
    const same = list.every((c) => c === last || isSameTree(c, last));
    // In a list of properties the last one written is the one meant. Elsewhere it could be content.
    const properties = /(?:Pr|PrBase|PrEx|Borders|CellMar|pBdr|numPr|ln)$/.test(e.local);
    yield {
      rule: 'repeated-element', severity: 'error', part: part.name, node: last,
      message: list.every((c) => c.local === last.local)
        ? `<${qualifiedName(last)}> appears ${list.length} times inside <${qualifiedName(e)}>; one is allowed.`
        : `${list.map((c) => `<${qualifiedName(c)}>`).join(' and ')} exclude each other inside <${qualifiedName(e)}>.`,
      fix: !same && !properties ? null : {
        description: same ? 'Remove the copies.' : 'Keep the last one.', lossless: same,
        apply: () => { for (const c of list) if (c !== last) removeNode(c); dirty(); },
      },
    };
  }

  for (const s of slots) {
    if (!s.required || count.has(s) || typed.some((t) => t.found?.slot === s)) continue;
    const wanted = s.types[0]!;
    const build = canBeEmpty(wanted, 0);
    const name = `${wanted.prefix === 'x' ? '' : `${wanted.prefix}:`}${wanted.local}`;
    if (!build && slot && !slot.required && e.children.length === 0 && e.attrs.every((a) => a.local === 'count')) {
      yield {
        rule: 'empty-container', severity: 'error', part: part.name, node: e, message: `<${qualifiedName(e)}> is empty; it must hold at least one <${name}>.`,
        fix: { description: 'Remove the empty element.', lossless: true, apply: () => { removeNode(e); dirty(); } },
      };
      return;
    }
    yield {
      rule: 'missing-element', severity: severityOf(e), part: part.name, node: e, message: `<${qualifiedName(e)}> lacks its <${name}>.`,
      fix: !build ? null : {
        description: 'Add an empty one.', lossless: true,
        apply: () => { insertInOrder(e, type, s, makeEmpty(e, wanted)); dirty(); },
      },
    };
  }
}

const hasRequiredAttribute = (type: ElementType): boolean => [...type.attributes.values()].some((spec) => spec[2] === 1);
const SAMPLE: Record<string, Record<string, string>> = { [`${NS.p}|notesSz`]: { cx: '6858000', cy: '9144000' } };

/** True when an element of this type can be made up without inventing data. */
function canBeEmpty(type: ElementType, depth: number): boolean {
  if (SAMPLE[keyOf(type)]) return true;
  if (depth > 4 || !type.children || hasRequiredAttribute(type)) return false;
  return type.children.slots.every((s) => !s.required || canBeEmpty(s.types[0]!, depth + 1));
}

function makeEmpty(parent: XmlElement, type: ElementType): XmlElement {
  const e = elementIn(parent, type.ns, type.local, SAMPLE[keyOf(type)]);
  e.parent = parent;
  for (const s of type.children?.slots ?? []) if (s.required) insertChild(e, makeEmpty(e, s.types[0]!));
  return e;
}

function insertInOrder(parent: XmlElement, type: ElementType, slot: Slot, node: XmlElement): void {
  const index = parent.children.findIndex((c) => c.type === 'element' && (lookup(c, type)?.slot.index ?? -1) > slot.index);
  insertChild(parent, node, index < 0 ? parent.children.length : index);
}

/** Sorts children by their place. Anything unknown stays behind the element it follows. */
function sortChildren(e: XmlElement, type: ElementType): void {
  let place = -1;
  const keyed = e.children.map((node: XmlNode, i) => {
    if (node.type === 'element') place = lookup(node, type)?.slot.index ?? place;
    return { node, place, i };
  });
  e.children = keyed.sort((a, b) => a.place - b.place || a.i - b.i).map((k) => k.node);
}

// --- Attributes ---

interface AttributeFix {
  rule: string;
  message: string;
  /** The new value, or null to remove the attribute. */
  value: string | null;
  lossless: boolean;
  severity?: Severity;
  /** For changes that need more than a new value. */
  also?: () => void;
}

function* checkAttributes(part: Part, e: XmlElement, type: ElementType, slot: Slot | null): Iterable<Found> {
  const seen = new Set<AttributeSpec>();
  for (const a of [...e.attrs]) {
    const spec = type.attributes.get(keyOf(a));
    if (!spec) continue;
    seen.add(spec);
    const fix = checkValue(e, a, spec);
    if (!fix) continue;
    const shown = a.value.length > 40 ? `${a.value.slice(0, 40)}...` : a.value;
    const base = {
      rule: fix.rule, severity: fix.severity ?? 'error' as const, part: part.name, node: e,
      message: `${qualifiedName(a)}="${shown}" on <${qualifiedName(e)}>: ${fix.message}`,
    };
    if (fix.value !== null) {
      const { value, also } = fix;
      yield { ...base, fix: { description: `Write "${value}".`, lossless: fix.lossless, apply: () => { a.value = value; also?.(); part.dirty = true; } } };
    } else if (spec[2] === 0) {
      yield { ...base, fix: { description: 'Remove the attribute, so that the default applies.', lossless: false, apply: () => { removeAttribute(e, a); part.dirty = true; } } };
    } else if (slot && !slot.required && e.children.length === 0 && /Pr$/.test(e.parent?.local ?? '')) {
      yield { ...base, fix: { description: 'Remove the element, so that the default applies.', lossless: false, apply: () => { removeNode(e); part.dirty = true; } } };
    } else yield { ...base, fix: null };
  }
  for (const spec of type.attributes.values()) {
    if (spec[2] === 0 || seen.has(spec)) continue;
    yield {
      rule: 'missing-attribute', severity: severityOf(e), part: part.name, node: e,
      message: `<${qualifiedName(e)}> lacks its required attribute "${spec[0]}".`, fix: null,
    };
  }
}

const EMU: Record<string, number> = { in: 914400, cm: 360000, mm: 36000, pt: 12700, pc: 152400, pi: 152400 };

function checkValue(e: XmlElement, a: XmlAttribute, spec: AttributeSpec): AttributeFix | null {
  const [, kind, , ...detail] = spec;
  const value = a.value.trim();
  switch (kind) {
    case 'i': return checkInteger(e, a, value, detail[0]!, detail[1]!);
    case 'd': {
      if (NUMBER.test(value)) return null;
      const point = /^[+-]?\d+,\d+$/.test(value) ? value.replace(',', '.') : null;
      return {
        rule: 'invalid-number', message: 'not a number.', value: point,
        // "1,234" may just as well mean 1234.
        lossless: point !== null && !/^[+-]?\d{1,3},\d{3}$/.test(value),
      };
    }
    case 'm': {
      if (/^[+-]?\d+$|^-?\d+(?:\.\d+)?(?:mm|cm|in|pt|pc|pi|%)$|^auto$/.test(value)) return null;
      const rounded = NUMBER.test(value) ? String(Math.round(Number(value))) : null;
      return { rule: 'invalid-number', message: rounded ? 'must be a whole number, or have a unit.' : 'not a measure.', value: rounded, lossless: rounded !== null };
    }
    case 'b':
    case 'o': {
      if (/^(?:0|1|true|false)$/.test(value) || (kind === 'o' && /^(?:on|off)$/.test(value))) return null;
      const plain = /^(?:true|yes|on)$/i.test(value) ? '1' : /^(?:false|no|off|none|)$/i.test(value) ? '0' : null;
      return { rule: 'invalid-boolean', message: 'must be 1 or 0.', value: plain, lossless: plain !== null };
    }
    case 'e': return checkEnum(e, a, value, spec);
    case 'c': {
      if (value === 'auto' || /^[0-9a-f]{6}$/i.test(value)) return null;
      const color = parseColor(value);
      return {
        rule: 'invalid-color', message: 'a colour is six hex digits, or "auto".',
        value: color?.hex ?? (spec[2] === 1 ? 'auto' : null), lossless: color !== null && color.alpha === undefined,
      };
    }
    case 'h': return checkHex(e, a, value, detail[0]!);
    default: return null;
  }
}

function checkInteger(e: XmlElement, a: XmlAttribute, value: string, min: number, max: number): AttributeFix | null {
  const rule = 'invalid-number';
  const inRange = (n: number): boolean => n >= min && n <= max;
  const clamp = (n: number): string => String(Math.min(max, Math.max(min, n)));
  if (/^[+-]?\d+$/.test(value)) {
    const n = Number(value);
    if (inRange(n)) return null;
    // Font sizes are in hundredths of a point. Whoever writes 18 means 18 points.
    if (e.ns === NS.a && a.local === 'sz' && n >= 1 && n < 100) {
      return { rule, message: 'font sizes are in hundredths of a point.', value: String(n * 100), lossless: true };
    }
    // Axis ids are only labels, and python-pptx writes negative ones that PowerPoint reads.
    if (e.ns === NS.c && /^(?:axId|crossAx)$/.test(e.local) && n < 0) {
      return { rule, severity: 'warning', message: 'an id cannot be negative.', value: String(n >= -(2 ** 31) ? n + 2 ** 31 : 0), lossless: true };
    }
    return { rule, message: `must be between ${min} and ${max}.`, value: clamp(n), lossless: false };
  }
  if (NUMBER.test(value)) {
    let n = Number(value);
    if (e.ns === NS.a && a.local === 'sz' && n >= 1 && n < 100) n *= 100;
    const rounded = Math.round(n);
    return { rule, message: 'must be a whole number.', value: Number.isSafeInteger(rounded) ? clamp(rounded) : null, lossless: inRange(rounded) };
  }
  if (e.ns === NS.a) {
    const unit = /^(-?\d+(?:\.\d+)?)(in|cm|mm|pt|pc|pi)$/.exec(value);
    if (unit && max > 1e7) {
      const n = Math.round(Number(unit[1]) * EMU[unit[2]!]!);
      return { rule, message: 'must be a whole number of EMU.', value: clamp(n), lossless: inRange(n) };
    }
    const percent = /^(-?\d+(?:\.\d+)?)%$/.exec(value);
    if (percent) {
      const n = Math.round(Number(percent[1]) * 1000);
      return { rule, message: 'percentages are written in thousandths.', value: clamp(n), lossless: inRange(n) };
    }
  }
  // A position has no default, and an unknown one is best put at the origin.
  const isPosition = e.ns === NS.a && /^(?:off|ext|chOff|chExt)$/.test(e.local);
  return { rule, message: 'not a number.', value: isPosition ? clamp(0) : null, lossless: false };
}

/** What people write, and what the enumerations call it. */
const SYNONYMS: Record<string, string[]> = {
  center: ['ctr', 'center'], centre: ['ctr', 'center'], centered: ['ctr', 'center'], middle: ['ctr', 'center'],
  left: ['l', 'left', 'start'], start: ['l', 'left'], right: ['r', 'right', 'end'], end: ['r', 'right'],
  justify: ['just', 'both', 'justify'], justified: ['just', 'both', 'justify'], both: ['just', 'justify'],
  top: ['t', 'top'], bottom: ['b', 'bottom'], dashed: ['dash', 'dashed'], dash: ['dashed'], dotted: ['sysDot', 'dotted'], dot: ['sysDot', 'dotted'],
  solid: ['solid', 'single'], single: ['sng', 'single'], underline: ['sng', 'single'], double: ['dbl', 'double'], none: ['none', 'nil'],
  rectangle: ['rect'], circle: ['ellipse'], oval: ['ellipse'], roundedrect: ['roundRect'], roundedrectangle: ['roundRect'],
};

function checkEnum(e: XmlElement, a: XmlAttribute, value: string, spec: AttributeSpec): AttributeFix | null {
  const values = enumValues(spec);
  if (values.includes(value)) return null;
  if (e.local === 'schemeClr' && e.ns === NS.a) {
    const color = parseColor(value);
    if (color) {
      return {
        rule: 'invalid-color', message: 'a theme colour has a name; this is a plain colour.', value: color.hex, lossless: true,
        also: () => { e.local = 'srgbClr'; },
      };
    }
    return { rule: 'invalid-color', message: 'not the name of a theme colour.', value: null, lossless: false };
  }
  if (e.local === 'highlight' && e.ns === NS.w) {
    const color = parseColor(value);
    const near = color && nearestHighlight(color.hex);
    if (near) return { rule: 'invalid-color', message: 'highlights use sixteen named colours.', value: near.name, lossless: near.exact };
  }
  const plain = value.toLowerCase();
  const alias = values.find((v) => v.toLowerCase() === plain) ??
    (Object.hasOwn(SYNONYMS, plain) ? SYNONYMS[plain]!.find((s) => values.includes(s)) : undefined) ??
    (a.local === 'u' && /^(?:1|true)$/i.test(value) ? values.find((v) => v === 'sng') : undefined);
  return { rule: 'invalid-enum', message: 'not one of the allowed values.', value: alias ?? null, lossless: alias !== undefined };
}

function checkHex(e: XmlElement, a: XmlAttribute, value: string, bytes: number): AttributeFix | null {
  if (value.length === bytes * 2 && /^[0-9a-f]*$/i.test(value)) return null;
  const isRgb = bytes === 3 && e.ns === NS.a && (e.local === 'srgbClr' || a.local === 'lastClr');
  const isArgb = bytes === 4 && a.local === 'rgb';
  if (isArgb) {
    const argb = /^(?:#|0x)([0-9a-f]{8})$/i.exec(value)?.[1];
    const color = argb ? null : parseColor(value);
    return {
      rule: 'invalid-color', message: 'a colour here is eight hex digits, alpha first.',
      value: argb?.toUpperCase() ?? (color ? `FF${color.hex}` : null), lossless: argb !== undefined || color !== null,
    };
  }
  if (isRgb) {
    const color = parseColor(value);
    const { alpha } = color ?? {};
    return {
      rule: 'invalid-color', message: 'a colour is six hex digits.', value: color?.hex ?? '000000',
      // Eight digits may be RRGGBBAA or AARRGGBB. The first is the usual one outside Office, but it is a guess.
      lossless: color !== null && alpha === undefined,
      also: () => {
        if (alpha !== undefined && alpha < 1 && e.local === 'srgbClr' && !childElements(e).some((c) => c.local === 'alpha')) {
          insertChild(e, elementIn(e, NS.a, 'alpha', { val: String(Math.round(alpha * 100000)) }));
        }
      },
    };
  }
  return { rule: 'invalid-number', message: `must be ${bytes * 2} hex digits.`, value: null, lossless: false };
}
