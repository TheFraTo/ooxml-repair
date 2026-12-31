import { SCHEMA_JSON } from './generated/schema-data.js';
import type { XmlAttribute, XmlElement } from './xml.js';

/*
 * The tables made by scripts/generate-schema.mjs, and how to look things up in
 * them. An element name can stand for several types (w:rPr has a dozen), so a
 * type is always found through the type of the parent.
 */

/** [name, kind, required, ...detail]. Kinds: i integer, d decimal, b boolean, o on/off, e enum, h hex bytes, c colour, m measure, s any. */
export type AttributeSpec = [name: string, kind: string, required: 0 | 1, ...detail: number[]];

interface SchemaData {
  ns: Record<string, string>;
  enums: string[][];
  attrs: AttributeSpec[][];
  slots: [ordered: 0 | 1, slots: [flags: number, types: number[]][]][];
  types: [name: string, attrs: number, children: number][];
  parts: [relationshipType: string, contentType: string, rootElement: string][];
}

export const SCHEMA = JSON.parse(SCHEMA_JSON) as SchemaData;

export interface Slot { index: number; once: boolean; required: boolean; types: ElementType[] }
export interface Children {
  ordered: boolean;
  /** Elements the tables do not list may appear here. */
  open: boolean;
  slots: Slot[];
  byKey: Map<string, { slot: Slot; type: ElementType }>;
}
export interface ElementType {
  prefix: string;
  local: string;
  ns: string;
  attributes: Map<string, AttributeSpec>;
  /** Null when nothing is known about the children. */
  children: Children | null;
}

export const keyOf = (n: { ns: string; local: string }): string => `${n.ns}|${n.local}`;

const splitName = (name: string): [prefix: string, local: string] => {
  const i = name.indexOf(':');
  return i < 0 ? ['', name] : [name.slice(0, i), name.slice(i + 1)];
};

const attributeMaps = new Map<number, Map<string, AttributeSpec>>();
const childrenCache = new Map<number, Children>();
const typeCache = new Map<number, ElementType>();

function typeAt(index: number): ElementType {
  const cached = typeCache.get(index);
  if (cached) return cached;
  const [name, attrs, children] = SCHEMA.types[index]!;
  const [prefix, local] = splitName(name);
  let attributes = attributeMaps.get(attrs);
  if (!attributes) {
    attributes = new Map(SCHEMA.attrs[attrs]!.map((spec) => {
      const [p, l] = splitName(spec[0]);
      return [`${p === '' ? '' : SCHEMA.ns[p]}|${l}`, spec];
    }));
    attributeMaps.set(attrs, attributes);
  }
  const type: ElementType = { prefix, local, ns: SCHEMA.ns[prefix] ?? '', attributes, children: null };
  typeCache.set(index, type);
  if (children >= 0) Object.defineProperty(type, 'children', { get: () => childrenAt(children), enumerable: true });
  return type;
}

function childrenAt(index: number): Children {
  const cached = childrenCache.get(index);
  if (cached) return cached;
  const [ordered, list] = SCHEMA.slots[index]!;
  const byKey: Children['byKey'] = new Map();
  const slots = list.map(([flags, types], i): Slot => {
    const slot: Slot = { index: i, once: (flags & 1) !== 0, required: (flags & 2) !== 0, types: types.map(typeAt) };
    for (const type of slot.types) if (!byKey.has(keyOf(type))) byKey.set(keyOf(type), { slot, type });
    return slot;
  });
  const children: Children = { ordered: ordered === 1, open: list.some(([flags]) => (flags & 4) !== 0), slots, byKey };
  childrenCache.set(index, children);
  return children;
}

const roots = new Map<string, number[]>();
SCHEMA.types.forEach(([name], i) => {
  const [prefix, local] = splitName(name);
  const key = `${SCHEMA.ns[prefix]}|${local}`;
  const list = roots.get(key);
  if (list) list.push(i);
  else roots.set(key, [i]);
});

/**
 * The type of a root element. A few names, such as p:sld, also stand for small
 * settings elsewhere; the one with the most children is the document.
 */
export function rootType(e: XmlElement): ElementType | null {
  const size = (t: ElementType): number => t.children?.byKey.size ?? 0;
  const types = (roots.get(keyOf(e)) ?? []).map(typeAt).sort((a, b) => size(b) - size(a));
  return types.length > 1 && size(types[0]!) === size(types[1]!) ? null : types[0] ?? null;
}

/** True when every type an element of this name can have lets the attribute be left out. */
export function attributeIsOptional(e: XmlElement, a: XmlAttribute): boolean {
  const list = roots.get(keyOf(e));
  return list !== undefined && list.every((i) => typeAt(i).attributes.get(keyOf(a))?.[2] === 0);
}

export const enumValues = (spec: AttributeSpec): string[] => SCHEMA.enums[spec[3]!]!;
