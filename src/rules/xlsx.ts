import { NS } from '../namespaces.js';
import { NUMBER } from '../numbers.js';
import { Numbering, type Found, type OoxmlPackage, type Part, type Rule } from '../package.js';
import {
  attribute, child, childElements, createElement, descendants, get, insertChild, removeAttribute, removeNode, setAttribute, textOf,
  type XmlElement,
} from '../xml.js';
import { lostPart } from './opc.js';

const LAST_ROW = 1_048_576;
const LAST_COLUMN = 16_384;
const MAX_TEXT = 32_767;

interface Cell { row: number; column: number }
interface Range { top: number; left: number; bottom: number; right: number }

export function parseCell(ref: string): Cell | null {
  const m = /^\$?([A-Za-z]{1,3})\$?([1-9]\d{0,6})$/.exec(ref);
  if (!m) return null;
  let column = 0;
  for (const c of m[1]!.toUpperCase()) column = column * 26 + c.charCodeAt(0) - 64;
  const row = Number(m[2]);
  return column <= LAST_COLUMN && row <= LAST_ROW ? { row, column } : null;
}

export function parseRange(ref: string): Range | null {
  const [a, b, extra] = ref.split(':');
  const from = parseCell(a ?? '');
  const to = b === undefined ? from : parseCell(b);
  if (!from || !to || extra !== undefined) return null;
  return {
    top: Math.min(from.row, to.row), bottom: Math.max(from.row, to.row),
    left: Math.min(from.column, to.column), right: Math.max(from.column, to.column),
  };
}

function* worksheets(pkg: OoxmlPackage): Generator<{ part: Part; root: XmlElement; data: XmlElement | undefined }> {
  for (const part of pkg.targetsOf(pkg.mainPart, 'worksheet')) {
    if (part.xml) yield { part, root: part.xml.root, data: child(part.xml.root, 'sheetData') };
  }
}

const rowsOf = (data: XmlElement | undefined): XmlElement[] => (data ? childElements(data).filter((e) => e.local === 'row') : []);
const cellsOf = (row: XmlElement): XmlElement[] => childElements(row).filter((e) => e.local === 'c');

const sharedStrings = (pkg: OoxmlPackage): XmlElement[] | null => {
  const part = pkg.targetsOf(pkg.mainPart, 'sharedStrings')[0] ?? lostPart(pkg, 'sharedStrings');
  return part?.xml ? childElements(part.xml.root).filter((e) => e.local === 'si') : null;
};

/** The text of an <si> or <is>, without phonetic hints. */
const stringOf = (e: XmlElement): string =>
  childElements(e).filter((c) => c.local === 't' || c.local === 'r').map((c) => textOf(c.local === 't' ? c : child(c, 't') ?? createElement(c, 't'))).join('');

// --- Workbook ---

export const sheetIds: Rule = {
  formats: ['xlsx'],
  *check(pkg) {
    const sheets = child(pkg.xml(pkg.mainPart)?.root, 'sheets');
    if (!sheets) return;
    const list = childElements(sheets);
    const used = new Set(list.map((s) => get(s, 'sheetId')));
    const seen = new Set<string>();
    const numbering = new Numbering();
    for (const s of list) {
      const id = get(s, 'sheetId') ?? '';
      const valid = /^[1-9]\d{0,4}$/.test(id) && Number(id) <= 65534;
      if (valid && !seen.has(id)) { seen.add(id); continue; }
      yield {
        rule: 'duplicate-sheet-id', severity: 'error', part: pkg.mainPart, node: s,
        message: valid ? `Two sheets have the sheetId ${id}.` : `"${id}" is not a valid sheetId.`,
        fix: {
          description: 'Give this one an id of its own.', lossless: true,
          apply: () => {
            setAttribute(s, 'sheetId', String(numbering.free((n) => !used.has(String(n)), 1)));
            pkg.touch(pkg.mainPart);
          },
        },
      };
    }
  },
};

/** Old and new names, for the formulas that use them. Emptied when these are done. */
class Renames {
  private readonly all = new WeakMap<OoxmlPackage, Map<string, string>>();

  add(pkg: OoxmlPackage, from: string, to: string): void {
    const names = this.all.get(pkg) ?? new Map<string, string>();
    this.all.set(pkg, names);
    if (!names.has(from)) names.set(from, to);
  }

  take(pkg: OoxmlPackage): Map<string, string> | undefined {
    const names = this.all.get(pkg);
    this.all.delete(pkg);
    return names;
  }
}
const renamedSheets = new Renames();
/** The key is the lower-cased name of the table, a "[", and the name of the column. */
const renamedColumns = new Renames();

// The pieces of a formula that matter here. Texts and quoted names come first, so that nothing inside them is mistaken for a name.
const SHEET_USES = /"[^"]*(?:""[^"]*)*"|'([^']*(?:''[^']*)*)'!?|(?<![\p{L}\p{N}_.])([\p{L}_][\p{L}\p{N}_.]*)!/gu;
const TABLE_USES = /"[^"]*(?:""[^"]*)*"|'[^']*(?:''[^']*)*'|(?<![\p{L}\p{N}_.\\])([\p{L}_\\][\p{L}\p{N}_.\\]*)\[/gu;

function renameSheets(formula: string, names: Map<string, string>): string {
  return formula.replace(SHEET_USES, (match: string, quoted?: string, plain?: string) => {
    const to = match.endsWith('!') ? names.get(quoted?.replaceAll("''", "'") ?? plain ?? '') : undefined;
    return to === undefined ? match : `'${to.replaceAll("'", "''")}'!`;
  });
}

/** Renames columns in references such as Table[Column] and Table[[#Totals],[Column]]. */
function renameColumns(formula: string, names: Map<string, string>): string {
  let out = '';
  let from = 0;
  TABLE_USES.lastIndex = 0;
  for (let m = TABLE_USES.exec(formula); m; m = TABLE_USES.exec(formula)) {
    if (m[1] === undefined) continue;
    const table = `${m[1].toLowerCase()}[`;
    const start = TABLE_USES.lastIndex;
    let end = start;
    for (let depth = 1; end < formula.length; end++) {
      const c = formula[end];
      if (c === "'") end++; // escapes the next character
      else if (c === '[') depth++;
      else if (c === ']' && --depth === 0) break;
    }
    if (end >= formula.length) break;
    const inside = formula.slice(start, end);
    out += formula.slice(from, start) + (inside.includes('[')
      ? inside.replace(/\[([^[\]]*)\]/g, (match, name: string) => (names.has(table + name) ? `[${names.get(table + name)!}]` : match))
      : names.get(table + inside) ?? inside);
    from = end;
    TABLE_USES.lastIndex = end;
  }
  return out + formula.slice(from);
}

export const sheetNames: Rule = {
  formats: ['xlsx'],
  finish(pkg) {
    const names = renamedSheets.take(pkg);
    if (names) editFormulas(pkg, (f) => renameSheets(f, names));
  },
  *check(pkg) {
    const sheets = child(pkg.xml(pkg.mainPart)?.root, 'sheets');
    if (!sheets) return;
    const list = childElements(sheets);
    const taken = new Set<string>();
    const valid = (name: string): boolean => name !== '' && name.length <= 31 && !/[:\\/?*[\]\u0000-\u001f]|^'|'$/.test(name) && name.toLowerCase() !== 'history';
    const names = new Set(list.map((s) => (get(s, 'name') ?? '').toLowerCase()));
    const numbering = new Numbering();
    for (const s of list) {
      const name = get(s, 'name') ?? '';
      const duplicate = taken.has(name.toLowerCase());
      if (valid(name) && !duplicate) { taken.add(name.toLowerCase()); continue; }
      const plain = name.replace(/[:\\/?*[\]\u0000-\u001f]/g, '-');
      let start = 0;
      let end = plain.length;
      while (start < end && plain[start] === "'") start++;
      while (end > start && plain[end - 1] === "'") end--;
      const cleaned = plain.slice(start, end).trim() || 'Sheet';
      const numbered = (n: number): string => {
        const suffix = n < 2 ? '' : ` (${n})`;
        return cleaned.slice(0, 31 - suffix.length).trimEnd() + suffix;
      };
      const isFree = (s: string): boolean => valid(s) && !taken.has(s.toLowerCase()) && (s === name || !names.has(s.toLowerCase()));
      const fixed = numbered(numbering.free((n) => isFree(numbered(n)), 1, cleaned.slice(0, 31).toLowerCase()));
      taken.add(fixed.toLowerCase());
      yield {
        rule: 'invalid-sheet-name', severity: 'error', part: pkg.mainPart, node: s,
        message: duplicate ? `Two sheets are named "${name}".` : `"${name}" is not a valid sheet name: 31 characters at most, and none of : \\ / ? * [ ].`,
        fix: {
          description: `Rename it to "${fixed}"${duplicate ? '' : ', in formulas too'}.`, lossless: duplicate && valid(name),
          apply: () => {
            setAttribute(s, 'name', fixed);
            pkg.touch(pkg.mainPart);
            // Formulas that name a duplicate mean the first of the two, which keeps its name.
            if (!duplicate && name !== '') renamedSheets.add(pkg, name, fixed);
          },
        },
      };
    }
  },
};

/** Excel stops at 8192 characters. What is far beyond that is no formula, and could take for ever to search. */
const MAX_FORMULA = 32_767;

function editFormulas(pkg: OoxmlPackage, edit: (formula: string) => string): void {
  for (const { part, root } of pkg.documents()) {
    for (const e of descendants(root)) {
      if (e.local === 'hyperlink') {
        const location = attribute(e, 'location');
        if (location && location.value.length <= MAX_FORMULA) {
          const value = edit(location.value);
          if (value !== location.value) { location.value = value; part.dirty = true; }
        }
      }
      if (!/^(?:f|formula|formula1|formula2|definedName|calculatedColumnFormula|totalsRowFormula)$/.test(e.local)) continue;
      const text = textOf(e);
      if (text.length > MAX_FORMULA) continue;
      const value = edit(text);
      if (value !== text) { e.children = [{ type: 'text', value }]; part.dirty = true; }
    }
  }
}

// --- Cells ---

export const cellOrder: Rule = {
  formats: ['xlsx'],
  *check(pkg) {
    for (const { part, data } of worksheets(pkg)) {
      const rows = rowsOf(data);
      const numbers = rows.map((r) => Number(get(r, 'r') ?? NaN));
      if (numbers.length > 0 && numbers.every((n) => Number.isInteger(n) && n > 0) && numbers.some((n, i) => i > 0 && n <= numbers[i - 1]!)) {
        const repeated = new Set(numbers).size < numbers.length;
        const settings = (row: XmlElement): string => row.attrs.filter((a) => a.local !== 'spans').map((a) => `${a.ns} ${a.local}=${a.value}`).sort().join('\n');
        const firsts = new Map<number, string>();
        const alike = !repeated || rows.every((row, i) => {
          const first = firsts.get(numbers[i]!);
          if (first === undefined) firsts.set(numbers[i]!, settings(row));
          return first === undefined || first === settings(row);
        });
        yield {
          rule: 'cell-order', severity: 'error', part: part.name, node: data!, message: repeated ? 'Some rows appear twice.' : 'The rows are not in order.',
          fix: {
            description: repeated ? 'Merge rows with the same number, and sort them.' : 'Sort them.', lossless: alike,
            apply: () => {
              const byNumber = new Map<number, XmlElement>();
              rows.forEach((row, i) => {
                const first = byNumber.get(numbers[i]!);
                if (!first) byNumber.set(numbers[i]!, row);
                else for (const c of childElements(row)) insertChild(first, c);
              });
              data!.children = [...byNumber].sort((a, b) => a[0] - b[0]).map(([, row]) => row);
              part.dirty = true;
            },
          },
        };
      }
      for (const row of rows) {
        const cells = cellsOf(row);
        const columns = cells.map((c) => parseCell(get(c, 'r') ?? '')?.column ?? 0);
        if (columns.includes(0) || !columns.some((n, i) => i > 0 && n <= columns[i - 1]!)) continue;
        const repeated = new Set(columns).size < columns.length;
        yield {
          rule: 'cell-order', severity: 'error', part: part.name, node: row,
          message: `Row ${get(row, 'r') ?? '?'} ${repeated ? 'holds a cell twice' : 'has its cells out of order'}.`,
          fix: {
            description: repeated ? 'Keep the last cell that has content, and sort them.' : 'Sort them.', lossless: !repeated,
            apply: () => {
              const byColumn = new Map<number, XmlElement>();
              cells.forEach((c, i) => {
                const earlier = byColumn.get(columns[i]!);
                if (!earlier || c.children.length > 0 || earlier.children.length === 0) byColumn.set(columns[i]!, c);
              });
              const rest = childElements(row).filter((c) => c.local !== 'c');
              row.children = [...[...byColumn].sort((a, b) => a[0] - b[0]).map(([, c]) => c), ...rest];
              part.dirty = true;
            },
          },
        };
      }
    }
  },
};

export const cellValues: Rule = {
  formats: ['xlsx'],
  *check(pkg) {
    const strings = sharedStrings(pkg);
    for (const { part, data } of worksheets(pkg)) {
      for (const row of rowsOf(data)) {
        for (const cell of cellsOf(row)) {
          const v = child(cell, 'v');
          if (!v) continue;
          const value = textOf(v);
          const type = get(cell, 't') ?? 'n';
          const found = (message: string, description: string, lossless: boolean, change: () => void): Found => ({
            rule: 'invalid-cell-value', severity: 'error', part: part.name, node: cell, message: `Cell ${get(cell, 'r') ?? '?'} ${message}`,
            fix: { description, lossless, apply: () => { change(); part.dirty = true; } },
          });
          const write = (t: string, text: string): void => { setAttribute(cell, 't', t); v.children = [{ type: 'text', value: text }]; };
          if (type === 'n' && value.trim() !== '' && !(NUMBER.test(value) && Number.isFinite(Number(value)))) {
            const shown = value.length > 40 ? `${value.slice(0, 40)}...` : value;
            if (/^\s*[+-]?(?:nan|inf|infinity)\s*$/i.test(value) || NUMBER.test(value)) {
              yield found(`holds "${shown}", which Excel cannot store as a number.`, 'Show the error #NUM! instead.', true, () => write('e', '#NUM!'));
            } else yield found(`is a number cell, but holds "${shown}".`, 'Make it a text cell.', true, () => write('str', value));
          } else if (type === 'b' && !/^(?:0|1|true|false)$/.test(value.trim())) {
            const plain = /^true$/i.test(value.trim()) ? '1' : /^false$/i.test(value.trim()) ? '0' : null;
            yield plain ? found('writes its boolean in the wrong way.', `Write ${plain}.`, true, () => write('b', plain))
              : found('is a boolean cell, but holds something else.', 'Make it a text cell.', true, () => write('str', value));
          } else if (type === 's' && !(/^\s*\d+\s*$/.test(value) && Number(value) < (strings?.length ?? 0))) {
            // Without any string table, the value may well be the text itself.
            if (/^\s*\d+\s*$/.test(value)) {
              yield found(`uses shared string ${value.trim()}, which does not exist.`, 'Empty the cell; its text is not in the file.', false, () => {
                removeAttribute(cell, attribute(cell, 't')!);
                removeNode(v);
              });
            } else yield found('should hold the number of a shared string, but holds text.', 'Keep the text in the cell.', true, () => write('str', value));
          }
        }
      }
    }
  },
};

export const styleIndexes: Rule = {
  formats: ['xlsx'],
  *check(pkg) {
    const styles = (pkg.targetsOf(pkg.mainPart, 'styles')[0] ?? lostPart(pkg, 'styles'))?.xml?.root;
    const formats = child(styles, 'cellXfs');
    const count = formats ? childElements(formats).length : styles ? 0 : 1;
    for (const { part, root } of worksheets(pkg)) {
      for (const e of descendants(root)) {
        const a = e.local === 'c' || e.local === 'row' ? attribute(e, 's') : e.local === 'col' ? attribute(e, 'style') : undefined;
        if (!a || !/^\d+$/.test(a.value) || Number(a.value) < count) continue;
        yield {
          rule: 'invalid-style-index', severity: 'error', part: part.name, node: e, message: `Style ${a.value} does not exist; the workbook has ${count}.`,
          fix: { description: 'Use the default style.', lossless: false, apply: () => { removeAttribute(e, a); part.dirty = true; } },
        };
      }
    }
  },
};

/** Sets the count attribute of a list to the number of its items. */
function recount(pkg: OoxmlPackage, name: string): void {
  for (const { root } of worksheets(pkg)) {
    const list = child(root, name);
    const count = list && attribute(list, 'count');
    if (count) count.value = String(childElements(list).length);
  }
}

export const overlappingMerges: Rule = {
  formats: ['xlsx'],
  finish: (pkg) => recount(pkg, 'mergeCells'),
  *check(pkg) {
    for (const { part, root } of worksheets(pkg)) {
      const merges = child(root, 'mergeCells');
      if (!merges) continue;
      const list = childElements(merges).map((e, order) => ({ e, order, range: parseRange(get(e, 'ref') ?? '') }));
      list.sort((a, b) => (a.range?.top ?? 0) - (b.range?.top ?? 0) || a.order - b.order);
      const lastRow = new Int32Array(LAST_COLUMN + 1); // for each column, the last row merged so far
      for (const { e, range } of list) {
        let free = range !== null;
        for (let c = range?.left ?? 0; free && c <= range!.right; c++) free = lastRow[c]! < range!.top;
        if (range && free) { lastRow.fill(range.bottom, range.left, range.right + 1); continue; }
        yield {
          rule: 'overlapping-merge', severity: 'error', part: part.name, node: e,
          message: range ? `The merged cells ${get(e, 'ref')} overlap other merged cells.` : `"${get(e, 'ref') ?? ''}" is not a range of cells.`,
          fix: {
            description: 'Do not merge these cells.', lossless: false,
            apply: () => {
              removeNode(e);
              part.dirty = true;
            },
          },
        };
      }
    }
  },
};

export const formulas: Rule = {
  formats: ['xlsx'],
  *check(pkg) {
    for (const { part, data } of worksheets(pkg)) {
      for (const row of rowsOf(data)) {
        for (const cell of cellsOf(row)) {
          const f = child(cell, 'f');
          const first = f?.children[0];
          if (first?.type !== 'text' || !first.value.startsWith('=')) continue;
          yield {
            rule: 'formula-equals-sign', severity: 'warning', part: part.name, node: f!, message: `The formula of ${get(cell, 'r') ?? '?'} starts with "=", which belongs to the formula bar only.`,
            fix: { description: 'Remove the sign.', lossless: true, apply: () => { first.value = first.value.replace(/^=+/, ''); part.dirty = true; } },
          };
        }
      }
    }
  },
};

export const listValidations: Rule = {
  formats: ['xlsx'],
  finish: (pkg) => recount(pkg, 'dataValidations'),
  *check(pkg) {
    for (const { part, root } of worksheets(pkg)) {
      const validations = child(root, 'dataValidations');
      for (const e of validations ? childElements(validations) : []) {
        const list = child(e, 'formula1');
        const text = list ? textOf(list) : '';
        if (!text.startsWith('"') || text.length - 2 <= 255) continue;
        yield {
          rule: 'long-list-validation', severity: 'error', part: part.name, node: e,
          message: `The drop-down list of ${get(e, 'sqref') ?? '?'} has ${text.length - 2} characters; 255 is the limit. A list kept in cells has no such limit.`,
          fix: {
            description: 'Remove the drop-down list.', lossless: false,
            apply: () => {
              removeNode(e);
              part.dirty = true;
            },
          },
        };
      }
    }
  },
};

export const longTexts: Rule = {
  formats: ['xlsx'],
  *check(pkg) {
    for (const { part, root } of pkg.documents()) {
      if (root.local !== 'sst' && root.local !== 'worksheet') continue;
      for (const e of descendants(root)) {
        if (e.ns !== NS.x || (e.local !== 'si' && e.local !== 'is')) continue;
        const { length } = stringOf(e);
        if (length <= MAX_TEXT) continue;
        yield {
          rule: 'long-text', severity: 'error', part: part.name, node: e, message: `A cell text has ${length} characters; ${MAX_TEXT} is the limit.`,
          fix: {
            description: 'Cut it at the limit.', lossless: false,
            apply: () => {
              let left = MAX_TEXT;
              for (const c of childElements(e)) {
                const t = c.local === 't' ? c : c.local === 'r' ? child(c, 't') : undefined;
                if (!t) continue;
                const text = textOf(t).slice(0, left).replace(/[\ud800-\udbff]$/, '');
                left -= text.length;
                t.children = text === '' ? [] : [{ type: 'text', value: text }];
              }
              part.dirty = true;
            },
          },
        };
      }
    }
  },
};

// --- Tables ---

function* tables(pkg: OoxmlPackage): Generator<{ sheet: Part; data: XmlElement | undefined; part: Part; table: XmlElement }> {
  for (const { part: sheet, data } of worksheets(pkg)) {
    for (const part of pkg.targetsOf(sheet.name, 'table')) {
      if (part.xml?.root.local === 'table') yield { sheet, data, part, table: part.xml.root };
    }
  }
}

export const duplicateTables: Rule = {
  formats: ['xlsx'],
  *check(pkg) {
    const all = [...tables(pkg)];
    const usedIds = new Set(all.map((t) => get(t.table, 'id')));
    const usedNames = new Set(all.map((t) => (get(t.table, 'displayName') ?? '').toLowerCase()));
    const ids = new Set<string>();
    const names = new Set<string>();
    const numbering = new Numbering();
    for (const { part, table } of all) {
      const id = get(table, 'id') ?? '';
      const name = get(table, 'displayName') ?? '';
      const sameId = ids.has(id);
      const sameName = names.has(name.toLowerCase());
      ids.add(id);
      names.add(name.toLowerCase());
      if (!sameId && !sameName) continue;
      yield {
        rule: 'duplicate-table', severity: 'error', part: part.name, node: table,
        message: `Two tables have the ${[sameId && `id ${id}`, sameName && `name "${name}"`].filter(Boolean).join(' and the ')}.`,
        fix: {
          description: 'Give this one its own.', lossless: true,
          apply: () => {
            if (sameId) setAttribute(table, 'id', String(numbering.free((n) => !usedIds.has(String(n)), 1)));
            if (sameName) {
              const n = numbering.free((i) => !usedNames.has(`${name}_${i}`.toLowerCase()), 2, `name ${name.toLowerCase()}`);
              setAttribute(table, 'displayName', `${name}_${n}`);
              if (attribute(table, 'name')) setAttribute(table, 'name', `${name}_${n}`);
            }
            part.dirty = true;
          },
        },
      };
    }
  },
};

const unescapeName = (s: string): string => s.replace(/_x([0-9A-Fa-f]{4})_/g, (_, hex: string) => String.fromCharCode(parseInt(hex, 16)));
const escapeText = (s: string): string => s.replace(/_(?=x[0-9A-Fa-f]{4}_)/g, '_x005F_').replace(/\r/g, '_x000D_');
const escapeName = (s: string): string => escapeText(s).replace(/[\n\t]/g, (c) => `_x${c.charCodeAt(0).toString(16).padStart(4, '0')}_`);

const MAX_COLUMN_NAME = 255;

/** Excel drops a table whose column names are not exactly the texts of its header cells. */
export const tableHeaders: Rule = {
  formats: ['xlsx'],
  finish(pkg) {
    const names = renamedColumns.take(pkg);
    if (names) editFormulas(pkg, (f) => renameColumns(f, names));
    for (const { data } of worksheets(pkg)) if (data) sortNewCells(data);
  },
  *check(pkg) {
    const strings = sharedStrings(pkg) ?? [];
    const headerText = (s: string): string => unescapeName(s).slice(0, MAX_COLUMN_NAME);
    const known = new Map<number, string>();
    const sharedText = (index: number): string => {
      let text = known.get(index);
      if (text === undefined) known.set(index, text = strings[index] ? headerText(stringOf(strings[index])) : '');
      return text;
    };
    const rows = new Map<XmlElement, Map<string, XmlElement>>();
    const rowAt = (data: XmlElement | undefined, number: number): XmlElement | undefined => {
      if (!data) return undefined;
      let index = rows.get(data);
      if (!index) {
        index = new Map();
        for (const r of rowsOf(data)) if (!index.has(get(r, 'r') ?? '')) index.set(get(r, 'r') ?? '', r);
        rows.set(data, index);
      }
      return index.get(String(number));
    };
    for (const { sheet, data, part, table } of tables(pkg)) {
      const range = parseRange(get(table, 'ref') ?? '');
      const list = child(table, 'tableColumns');
      if (!range || !list || get(table, 'headerRowCount') === '0') continue;
      const columns = childElements(list);
      if (columns.length !== range.right - range.left + 1) {
        yield {
          rule: 'table-header-mismatch', severity: 'error', part: part.name, node: list,
          message: `The table spans ${range.right - range.left + 1} columns but defines ${columns.length}.`, fix: null,
        };
        continue;
      }
      const row = rowAt(data, range.top);
      const cells = new Map((row ? cellsOf(row) : []).map((c) => [parseCell(get(c, 'r') ?? '')?.column ?? 0, c]));
      const taken = new Set<string>();
      const numbering = new Numbering();
      for (const [i, column] of columns.entries()) {
        const cell = cells.get(range.left + i);
        const type = cell && (get(cell, 't') ?? 'n');
        const raw = cell && child(cell, type === 'inlineStr' ? 'is' : 'v');
        const isText = type === 's' || type === 'str' || type === 'inlineStr';
        const text = !raw ? '' : type === 's' ? sharedText(Number(textOf(raw))) : headerText(type === 'inlineStr' ? stringOf(raw) : textOf(raw));
        const name = headerText(get(column, 'name') ?? '');
        // What a cell shows for a number or a formula is not in the file, but the column has its name.
        const stem = (isText ? text || name : name || text) || `Column${i + 1}`;
        const duplicate = taken.has(stem.toLowerCase());
        const numbered = (n: number): string => stem.slice(0, MAX_COLUMN_NAME - String(n).length) + n;
        const wanted = !duplicate ? stem : numbered(numbering.free((n) => !taken.has(numbered(n).toLowerCase()), 2, stem.toLowerCase()));
        taken.add(wanted.toLowerCase());
        const cellIsRight = isText && text === wanted;
        if (cellIsRight && name === wanted) continue;
        const keepsText = cellIsRight || text === '' || (text === wanted && !child(cell!, 'f'));
        yield {
          rule: 'table-header-mismatch', severity: 'error', part: part.name, node: column,
          message: duplicate ? `Two columns of the table are named "${text || name}".`
            : cellIsRight ? `The column is named "${name}", but its header cell says "${text}".`
              : `The header cell of column "${name}" ${text === '' ? 'is empty' : 'does not hold text'}.`,
          fix: !cell && !data ? null : {
            description: cellIsRight ? `Name the column "${wanted}".` : `Write "${wanted}" in the header cell and in the table.`,
            lossless: !duplicate && keepsText,
            apply: () => {
              if (name !== wanted) {
                setAttribute(column, 'name', escapeName(wanted));
                part.dirty = true;
                if (name !== '' && !duplicate && !/[[\]#'@]/.test(name + wanted)) {
                  renamedColumns.add(pkg, `${(get(table, 'displayName') ?? '').toLowerCase()}[${name}`, wanted);
                }
              }
              if (cellIsRight) return;
              const target = cell ?? addCell(data!, rows.get(data!)!, range.top, range.left + i);
              setAttribute(target, 't', 'inlineStr');
              const t = createElement(target, 't');
              t.children = [{ type: 'text', value: escapeText(wanted) }];
              target.children = [];
              insertChild(target, createElement(target, 'is', {}, [t]));
              sheet.dirty = true;
            },
          },
        };
      }
    }
  },
};

function columnName(n: number): string {
  let name = '';
  for (; n > 0; n = Math.floor((n - 1) / 26)) name = String.fromCharCode(65 + ((n - 1) % 26)) + name;
  return name;
}

/** Adds a cell at the end of its row, and the row at the end of the sheet. See sortNewCells. */
function addCell(data: XmlElement, rows: Map<string, XmlElement>, rowNumber: number, column: number): XmlElement {
  let row = rows.get(String(rowNumber));
  if (!row) {
    row = createElement(data, 'row', { r: String(rowNumber) });
    insertChild(data, row);
    rows.set(String(rowNumber), row);
  }
  const cell = createElement(row, 'c', { r: `${columnName(column)}${rowNumber}` });
  insertChild(row, cell);
  return cell;
}

/** Puts the rows and cells that addCell left at the end in their place. */
function sortNewCells(data: XmlElement): void {
  const sort = (parent: XmlElement, place: (e: XmlElement) => number): void => {
    let last = -1;
    // Something without a number stays behind what it follows.
    const keyed = parent.children.map((node) => ({ node, place: last = (node.type === 'element' && place(node)) || last }));
    if (keyed.some((k, i) => i > 0 && k.place < keyed[i - 1]!.place)) parent.children = keyed.sort((a, b) => a.place - b.place).map((k) => k.node);
  };
  sort(data, (row) => Number(get(row, 'r')));
  for (const row of rowsOf(data)) sort(row, (cell) => (cell.local === 'c' ? parseCell(get(cell, 'r') ?? '')?.column ?? 0 : 0));
}
