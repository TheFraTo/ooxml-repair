// Turns the schema data published with the Open XML SDK (MIT, .NET Foundation)
// into the compact tables in src/generated/schema-data.ts.
//
//   git clone --depth 1 https://github.com/dotnet/Open-XML-SDK sdk
//   node scripts/generate-schema.mjs sdk
//
// Only facts the checks need are kept: which children an element takes, in which
// order, how often, and the lexical type of each attribute.
import { readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

const sdk = process.argv[2];
if (!sdk) throw new Error('usage: node scripts/generate-schema.mjs <Open-XML-SDK checkout>');
const readJson = (path) => JSON.parse(readFileSync(path, 'utf8').replace(/^\uFEFF/, ''));
const data = join(sdk, 'data');

// Ribbon customisation, ink and binary-file namespaces never cause a repair prompt we can fix.
const SKIP = /customui|emma|InkML|schemas-microsoft-com|office_2006_(activeX|coverPageProps|customDoc|metadata)/i;

const prefixes = Object.fromEntries(readJson(join(data, 'namespaces.json')).map((n) => [n.Prefix, n.Uri]));
const clr = Object.fromEntries(readJson(join(data, 'typed', 'namespaces.json')).map((n) => [n.Prefix, n.Namespace]));
const prefixOf = Object.fromEntries(Object.entries(prefixes).map(([p, u]) => [u, p]));

const types = new Map(); // "w:CT_RPr/w:rPr" -> type
const bases = new Map(); // "w|StringType" -> abstract type
const enums = new Map(); // CLR enum name -> values
for (const file of readdirSync(join(data, 'schemas'))) {
  if (SKIP.test(file)) continue;
  const schema = readJson(join(data, 'schemas', file));
  const prefix = prefixOf[schema.TargetNamespace];
  for (const type of schema.Types ?? []) {
    type.prefix = prefix;
    if (type.IsAbstract) bases.set(`${prefix}|${type.ClassName}`, type);
    else types.set(type.Name, type);
  }
  for (const e of schema.Enums ?? []) {
    enums.set(`${clr[prefix]}.${e.Name}`, (e.Facets ?? []).map((f) => f.Value));
  }
}

const INT_RANGE = {
  SByteValue: [-128, 127], ByteValue: [0, 255],
  Int16Value: [-32768, 32767], UInt16Value: [0, 65535],
  Int32Value: [-2147483648, 2147483647], UInt32Value: [0, 4294967295],
  Int64Value: [Number.MIN_SAFE_INTEGER, Number.MAX_SAFE_INTEGER], UInt64Value: [0, Number.MAX_SAFE_INTEGER],
  IntegerValue: [Number.MIN_SAFE_INTEGER, Number.MAX_SAFE_INTEGER],
};

const enumTable = [];
const enumIndex = new Map();
const missingEnums = new Set();
function enumId(name) {
  const values = enums.get(name);
  if (!values) { missingEnums.add(name); return -1; }
  const key = values.join(' ');
  if (!enumIndex.has(key)) { enumIndex.set(key, enumTable.length); enumTable.push(values); }
  return enumIndex.get(key);
}

const arg = (validator, name) => validator.Arguments?.find((a) => a.Name === name)?.Value;

// [name, kind, required, ...detail]
function attribute(a) {
  const validators = a.Validators ?? [];
  const required = validators.some((v) => v.Name === 'RequiredValidator' && !v.Version) ? 1 : 0;
  const name = a.QName.replace(/^:/, '');
  const out = (kind, ...detail) => [name, kind, required, ...detail];
  const type = a.Type ?? '';
  if (INT_RANGE[type]) {
    let [min, max] = INT_RANGE[type];
    const ranges = validators.filter((v) => v.Name === 'NumberValidator' && v.UnionId === undefined);
    for (const v of ranges) {
      if (v.Version && v.Version !== 'Office2007' && !v.IsInitialVersion) continue;
      const lo = arg(v, 'MinInclusive'), hi = arg(v, 'MaxInclusive');
      if (lo !== undefined) min = Math.max(min, Number(lo));
      if (hi !== undefined) max = Math.min(max, Number(hi));
    }
    return out('i', min, max);
  }
  if (/^(Double|Single|Decimal)Value$/.test(type)) return out('d');
  if (type === 'BooleanValue') return out('b');
  if (type === 'OnOffValue') return out('o');
  if (type.startsWith('EnumValue<')) {
    const id = enumId(type.slice(10, -1));
    return id < 0 ? out('s') : out('e', id);
  }
  if (type === 'HexBinaryValue') {
    const length = validators.map((v) => arg(v, 'Length')).find((v) => v !== undefined);
    return length === undefined ? out('s') : out('h', Number(length));
  }
  if (type === 'StringValue') {
    const named = validators.map((v) => v.Type ?? '').join(' ');
    if (/ST_HexColorRGB/.test(named)) return out('c');
    // Twips, half-points, percentages: "240", "12pt", "50%" - but never "12.5" or "NaN".
    if (/ST_(UnsignedDecimalNumber|SignedTwipsMeasure|DecimalNumber|TwipsMeasure|HpsMeasure)/.test(named) ||
      validators.some((v) => /mm\|cm\|in\|pt|\)\?%/.test(arg(v, 'Pattern') ?? ''))) return out('m');
  }
  return out('s');
}

const isOnce = (p) => p.Occurs === undefined || p.Occurs.every((o) => o.Max === 1);
const isRequired = (p) => p.Occurs === undefined || p.Occurs.some((o) => (o.Min ?? 0) >= 1);
const namesIn = (p) => (p.Name ? [p.Name] : (p.Items ?? []).flatMap(namesIn));

// A slot is a position in the parent's sequence: { names, once, required }.
function slots(p, required = true) {
  const req = required && isRequired(p);
  if (p.Name) return [{ names: [p.Name], once: isOnce(p), required: req }];
  if (p.Kind === 'Any') return [{ names: [], once: false, required: false, any: true }];
  const items = p.Items ?? [];
  if (isOnce(p) && (p.Kind === 'Sequence' || (p.Kind === 'Group' && items.length === 1))) {
    return items.flatMap((i) => slots(i, req));
  }
  const names = [...new Set(namesIn(p))];
  const plainChoice = p.Kind === 'Choice' && isOnce(p) && items.every((i) => slots(i).length === 1 && slots(i)[0].once);
  const any = JSON.stringify(p).includes('"Any"');
  return [{ names, once: plainChoice, required: false, any }];
}

const typeNames = [...types.keys()].sort();
const typeIndex = new Map(typeNames.map((n, i) => [n, i]));
const attrTable = [];
const attrIndex = new Map();
const slotTable = [];
const slotIndex = new Map();
const intern = (table, index, value) => {
  const key = JSON.stringify(value);
  if (!index.has(key)) { index.set(key, table.length); table.push(value); }
  return index.get(key);
};
const missingChildren = new Set();

const typeTable = typeNames.map((name) => {
  const type = types.get(name);
  const base = bases.get(`${type.prefix}|${type.BaseClass}`);
  const attributes = [...(base?.Attributes ?? []), ...(type.Attributes ?? [])].map(attribute);
  const particle = type.Particle ?? base?.Particle;
  // -1: nothing is known about the children, so nothing is reported about them.
  let children = -1;
  if (particle) {
    let list = slots(particle).filter((s) => s.names.length || s.any);
    const seen = new Map();
    let ordered = 1;
    for (const s of list) for (const n of s.names) {
      const q = n.split('/')[1];
      if (seen.has(q)) ordered = 0; // one name at two positions: the order cannot be told apart
      seen.set(q, 1);
    }
    const encoded = list.map((s) => [
      (s.once ? 1 : 0) | (s.required ? 2 : 0) | (s.any ? 4 : 0),
      s.names.map((n) => { if (!typeIndex.has(n)) missingChildren.add(n); return typeIndex.get(n) ?? -1; }).filter((i) => i >= 0),
    ]);
    children = intern(slotTable, slotIndex, [ordered, encoded]);
  } else if (type.IsLeafElement || type.BaseClass === 'OpenXmlLeafElement') {
    children = intern(slotTable, slotIndex, [1, []]);
  }
  return [name.split('/')[1], intern(attrTable, attrIndex, attributes), children];
});

// Part facts: relationship type -> content types and root element.
const parts = [];
for (const file of readdirSync(join(data, 'parts'))) {
  const part = readJson(join(data, 'parts', file));
  if (!part.RelationshipType || part.RelationshipType.includes('purl.oclc.org')) continue;
  parts.push([part.RelationshipType, part.ContentType ?? '', part.RootElement ?? '']);
}

const used = new Set(['mc']);
const usePrefix = (n) => { const i = n.indexOf(':'); if (i > 0) used.add(n.slice(0, i)); };
typeTable.forEach((t) => usePrefix(t[0]));
attrTable.flat().forEach((a) => usePrefix(a[0]));
const out = {
  ns: Object.fromEntries([...used].sort().map((p) => [p, prefixes[p]])),
  enums: enumTable, attrs: attrTable, slots: slotTable, types: typeTable, parts,
};
const literal = JSON.stringify(out).replace(/\\/g, '\\\\').replace(/'/g, "\\'");
writeFileSync(new URL('../src/generated/schema-data.ts', import.meta.url),
  `// Generated by scripts/generate-schema.mjs. Do not edit.\n` +
  `// Derived from the Open XML SDK schema data, Copyright (c) .NET Foundation and Contributors, MIT. See NOTICE.\n` +
  `export const SCHEMA_JSON: string =\n  '${literal}';\n`);
console.log({ types: typeTable.length, enums: enumTable.length, attrs: attrTable.length, slots: slotTable.length, parts: parts.length, bytes: literal.length });
console.log('enums not found:', [...missingEnums].slice(0, 10), missingEnums.size, 'children not found:', [...missingChildren].slice(0, 10), missingChildren.size);
console.log('undefined prefixes:', Object.entries(out.ns).filter(([, u]) => !u));
