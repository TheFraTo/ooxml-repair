import { NotOfficeError, OoxmlPackage, ZipError, type Found, type Rule } from './package.js';
import { chartAxes, chartValues } from './rules/chart.js';
import * as docx from './rules/docx.js';
import { contentTypes, implicitParts, mainRelationship, relationshipSyntax, relationshipTargets, relationshipUses } from './rules/opc.js';
import * as pptx from './rules/pptx.js';
import { schema } from './rules/schema.js';
import * as xlsx from './rules/xlsx.js';
import { ignorable, lostSomething, wellFormed } from './rules/xml.js';
import type { Finding, Options, RepairOptions, RepairResult, Report } from './types.js';
import { clip, inBatch, pathOf, XmlLimitError, type Positions } from './xml.js';

/** In the order in which they repair: each one may count on those before it. */
const RULES: Rule[] = [
  wellFormed, ignorable,
  mainRelationship, relationshipSyntax, relationshipTargets, relationshipUses, implicitParts,
  pptx.sharedThemes, pptx.slideLayouts, pptx.slideIds, pptx.raggedTables, pptx.strandedAnimations, pptx.shapeIds,
  chartValues, chartAxes,
  docx.emptyTable, docx.lastParagraph, docx.missingNotes, docx.paragraphIds, docx.drawingIds,
  xlsx.sheetIds, xlsx.sheetNames, xlsx.cellOrder, xlsx.cellValues, xlsx.styleIndexes, xlsx.overlappingMerges, xlsx.formulas,
  xlsx.listValidations, xlsx.longTexts, xlsx.duplicateTables, xlsx.tableHeaders,
  schema,
  contentTypes,
];

const MAX_PASSES = 6;
const DEFAULT_MAX_FINDINGS = 1000;
const MAX_MESSAGE = 500;

class Collector {
  readonly findings: Finding[] = [];
  omitted = 0;
  errors = 0;
  warnings = 0;
  /** To be forgotten whenever the package changes. */
  positions: Positions = new Map();

  constructor(private readonly max: number) {}

  add(f: Found): void {
    if (f.severity === 'error') this.errors++;
    else this.warnings++;
    if (this.findings.length >= this.max) { this.omitted++; return; }
    this.findings.push({
      rule: f.rule, severity: f.severity, part: f.part, path: f.node ? pathOf(f.node, this.positions) : null,
      line: f.line ?? null, column: f.column ?? null, message: clip(f.message, MAX_MESSAGE),
      fix: f.fix && { description: clip(f.fix.description, MAX_MESSAGE), lossless: f.fix.lossless },
    });
  }
}

const applies = (rule: Rule, pkg: OoxmlPackage): boolean => !rule.formats || rule.formats.includes(pkg.format);

/** Turns the reasons why a file cannot be read into a report. */
function unreadable(e: unknown): Report {
  let rule: string;
  if (e instanceof ZipError) rule = e.code;
  else if (e instanceof NotOfficeError) rule = 'not-an-office-file';
  else if (e instanceof XmlLimitError) rule = 'too-complex';
  else rule = 'internal-error';
  const text = e instanceof Error ? e.message : String(e);
  const message = rule === 'internal-error' ? `ooxml-repair failed on this file. This is a bug in ooxml-repair; please report it. (${clip(text, 200)})` : text;
  const finding: Finding = { rule, severity: 'error', part: '', path: null, line: null, column: null, message, fix: null };
  return { ok: false, readable: false, format: null, errors: 1, warnings: 0, findings: [finding], omitted: 0, notes: [] };
}

function notesFor(pkg: OoxmlPackage): string[] {
  return pkg.strict ? ['This is a Strict Open XML file: the order, number and type of its elements were not checked.'] : [];
}

/** Looks for defects. The input is not changed. */
export function diagnose(bytes: Uint8Array, options: Options = {}): Report {
  try {
    const pkg = new OoxmlPackage(bytes, options.limits);
    const out = new Collector(options.maxFindings ?? DEFAULT_MAX_FINDINGS);
    for (const f of pkg.archive) out.add(f);
    for (const rule of RULES) if (applies(rule, pkg)) for (const f of rule.check(pkg)) out.add(f);
    return {
      ok: out.errors === 0, readable: true, format: pkg.format, errors: out.errors, warnings: out.warnings,
      findings: out.findings, omitted: out.omitted, notes: notesFor(pkg),
    };
  } catch (e) {
    return unreadable(e);
  }
}

/** Repairs what can be repaired, into a new file. The input is not changed. */
export function repair(bytes: Uint8Array, options: RepairOptions = {}): RepairResult {
  try {
    return repairPackage(bytes, options);
  } catch (e) {
    const report = unreadable(e);
    return { status: 'unrepairable', output: null, format: null, fixed: [], fixedCount: 0, remaining: report.findings, notes: report.notes };
  }
}

function repairPackage(bytes: Uint8Array, options: RepairOptions): RepairResult {
  const { losslessOnly = false, maxFindings = DEFAULT_MAX_FINDINGS } = options;
  let pkg: OoxmlPackage | null = new OoxmlPackage(bytes, options.limits);
  const fixed = new Collector(maxFindings);
  const untouched = (): RepairResult => {
    const report = diagnose(bytes, options);
    return {
      status: report.ok ? 'clean' : 'unrepairable', output: null, format: report.format,
      fixed: [], fixedCount: 0, remaining: report.findings, notes: report.notes,
    };
  };

  // Reading the file has already chosen between parts of the same name, and between the readings of broken XML.
  if (losslessOnly && (pkg.archive.some((f) => !f.fix!.lossless) || lostSomething(pkg))) {
    const result = untouched();
    return { ...result, notes: [...result.notes, 'Nothing was written: this file cannot be read without losing something, so no repair of it is lossless.'] };
  }
  for (const f of pkg.archive) fixed.add(f);

  for (let pass = 0; pass < MAX_PASSES; pass++) {
    let changed = false;
    for (const rule of RULES) {
      if (!applies(rule, pkg)) continue;
      const found = [...rule.check(pkg)].filter((f) => f.fix && (f.fix.lossless || !losslessOnly));
      // Described before anything is changed, so that every path fits the original.
      for (const f of found) fixed.add(f);
      if (found.length === 0) continue;
      pkg.startChanges();
      inBatch(() => { for (const f of found) f.fix!.apply(); });
      rule.finish?.(pkg);
      fixed.positions = new Map();
      changed = true;
    }
    if (!changed) break;
  }
  const fixedCount = fixed.errors + fixed.warnings;
  if (fixedCount === 0) {
    pkg = null;
    return untouched();
  }

  const { format, mainPart } = pkg;
  const signed = [...pkg.parts.values()].some((p) => p.name.toLowerCase().startsWith('_xmlsignatures/'));
  const output = pkg.write();
  pkg = null; // The new file is about to be read, and a big one does not fit in memory twice.
  const after = diagnose(output, options);
  // A repair that yields nothing Office could read is no repair.
  if (!after.readable || after.findings.some((f) => f.rule === 'unreadable-xml' && f.part === mainPart)) return { ...untouched(), status: 'unrepairable' };
  const notes = [...after.notes];
  if (signed) notes.push('The document was digitally signed. Any change makes the signature invalid.');
  return { status: after.ok ? 'repaired' : 'partial', output, format, fixed: fixed.findings, fixedCount, remaining: after.findings, notes };
}
