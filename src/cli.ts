import { readFileSync } from 'node:fs';
import { parseArgs } from 'node:util';
import { diagnoseFile, FileError, repairFile, type RepairFileResult } from './files.js';
import type { Finding, Report } from './types.js';

const HELP = `Check and repair .docx, .xlsx and .pptx files.

Usage
  ooxml-repair check <file...> [--json]
  ooxml-repair fix <file...> [-o <file>] [--lossless-only] [--force] [--json]

Commands
  check   Say what is wrong. Changes nothing.
  fix     Write a repaired copy, "name.repaired.ext" unless -o says otherwise.
          The original is never changed. Nothing is written when nothing is wrong.

Options
  -o, --output <file>   Where to write the repaired copy (one input only).
  --lossless-only       Skip the repairs that lose something.
  --force               Replace the output file if it exists.
  --json                Print JSON, for programs.
  -h, --help            Show this help.
  -v, --version         Show the version.

Exit codes
  0  No error found, or none left after the repair.
  1  Errors found, or some are left.
  2  Wrong usage, or a file could not be read or written.
`;

export interface Output {
  out(text: string): void;
  err(text: string): void;
}

class UsageError extends Error {}

/** Characters that move the cursor, colour the terminal or reverse the text. Names and messages quote the file. */
const CONTROL = /[\u0000-\u0009\u000b-\u001f\u007f-\u009f\u200e\u200f\u2028-\u202e\u2066-\u2069]/g;
const escapeControl = (s: string): string => s.replace(CONTROL, (c) => `\\u${c.charCodeAt(0).toString(16).padStart(4, '0')}`);
/** For text inside a line, where a line break is no better. */
const inline = (s: string): string => escapeControl(s).replaceAll('\n', '\\n');

const count = (n: number, word: string): string => `${n} ${word}${n === 1 ? '' : 's'}`;
const SHOWN_PER_RULE = 3;

/** Findings, those of one kind together, the errors first. */
function describe(findings: Finding[], omitted: number, verb: string): string {
  const groups = new Map<string, Finding[]>();
  for (const f of [...findings].sort((a, b) => Number(a.severity === 'warning') - Number(b.severity === 'warning'))) {
    const key = `${f.severity} ${f.rule}`;
    const group = groups.get(key);
    if (group) group.push(f);
    else groups.set(key, [f]);
  }
  let text = '';
  for (const [key, group] of groups) {
    text += `\n  ${key}\n`;
    for (const f of group.slice(0, SHOWN_PER_RULE)) {
      const place = f.line !== null ? `:${f.line}:${f.column ?? 1}` : f.path ? ` ${f.path}` : '';
      if (f.part) text += `    ${inline(f.part + place)}\n`;
      text += `      ${inline(f.message)}\n`;
      text += f.fix ? `      ${verb}: ${inline(f.fix.description)}${f.fix.lossless ? '' : ' (loses something)'}\n` : '      no automatic repair\n';
    }
    if (group.length > SHOWN_PER_RULE) text += `    ... and ${group.length - SHOWN_PER_RULE} more\n`;
  }
  if (omitted > 0) text += `\n  ... and ${count(omitted, 'finding')} not listed\n`;
  return text;
}

const notes = (list: string[]): string => list.map((n) => `\n  note: ${inline(n)}\n`).join('');

function reportText(file: string, r: Report): string {
  if (r.errors + r.warnings === 0) return `${inline(file)}: no problem found\n${notes(r.notes)}`;
  const hint = r.findings.some((f) => f.fix) ? `\n  To repair a copy: ooxml-repair fix ${inline(JSON.stringify(file))}\n` : '';
  return `${inline(file)}: ${count(r.errors, 'error')}, ${count(r.warnings, 'warning')}\n${describe(r.findings, r.omitted, 'fix')}${notes(r.notes)}${hint}\n`;
}

function repairText(file: string, r: RepairFileResult): string {
  const name = inline(file);
  if (r.status === 'clean') return `${name}: nothing to repair\n${notes(r.notes)}`;
  let text = r.outputPath === null
    ? `${name}: could not be repaired\n`
    : `${name}: ${count(r.fixedCount, 'repair')}, written to ${inline(r.outputPath)}\n${describe(r.fixed, r.fixedCount - r.fixed.length, 'done')}`;
  if (r.remaining.length > 0) text += `\n  Still there:\n${describe(r.remaining, 0, 'possible fix')}`;
  return `${text}${notes(r.notes)}\n`;
}

const version = (): string => (JSON.parse(readFileSync(new URL('../package.json', import.meta.url), 'utf8')) as { version: string }).version;

function parse(args: string[]) {
  let parsed;
  try {
    parsed = parseArgs({
      args, allowPositionals: true,
      options: {
        output: { type: 'string', short: 'o' }, 'lossless-only': { type: 'boolean' }, force: { type: 'boolean' },
        json: { type: 'boolean' }, help: { type: 'boolean', short: 'h' }, version: { type: 'boolean', short: 'v' },
      },
    });
  } catch (e) {
    throw new UsageError((e as Error).message);
  }
  const { values, positionals: [command, ...files] } = parsed;
  if (values.help || values.version) return { values, command, files };
  if (command === undefined) throw new UsageError('no command given');
  if (command !== 'check' && command !== 'fix') throw new UsageError(`unknown command "${command}"`);
  if (files.length === 0) throw new UsageError('no file given');
  if (command === 'check') {
    for (const name of ['output', 'lossless-only', 'force'] as const) if (values[name] !== undefined) throw new UsageError(`--${name} is for "fix"`);
  }
  if (values.output !== undefined && files.length > 1) throw new UsageError('--output takes one input file');
  return { values, command, files };
}

/** Runs the command line and returns the exit code. */
export async function main(args: string[], io: Output): Promise<number> {
  let options;
  try {
    options = parse(args);
  } catch (e) {
    if (!(e instanceof UsageError)) throw e;
    io.err(`ooxml-repair: ${inline(e.message)}\nSee ooxml-repair --help\n`);
    return 2;
  }
  const { values, command, files } = options;
  if (values.help) { io.out(HELP); return 0; }
  if (values.version) { io.out(`${version()}\n`); return 0; }

  let code = 0;
  const results: object[] = [];
  for (const file of files) {
    try {
      if (command === 'check') {
        const report = await diagnoseFile(file);
        if (!report.ok) code = Math.max(code, 1);
        if (values.json) results.push({ file, ...report });
        else io.out(reportText(file, report));
      } else {
        const result = await repairFile(file, {
          ...(values.output !== undefined && { outputPath: values.output }), overwrite: values.force ?? false, losslessOnly: values['lossless-only'] ?? false,
        });
        if (result.status === 'partial' || result.status === 'unrepairable') code = Math.max(code, 1);
        if (values.json) {
          const { output: _bytes, outputPath, ...rest } = result;
          results.push({ file, output: outputPath, ...rest });
        } else io.out(repairText(file, result));
      }
    } catch (e) {
      if (!(e instanceof FileError)) throw e;
      code = 2;
      const message = e.code === 'output-exists' ? `${e.message}; use --force to replace it, or -o to write elsewhere` : e.message;
      if (values.json) results.push({ file, error: { code: e.code, message } });
      else io.err(`${inline(file)}: ${inline(message)}\n`);
    }
  }
  // Escaped once more: JSON leaves some of these characters as they are.
  if (values.json) io.out(`${escapeControl(JSON.stringify({ files: results }, null, 2))}\n`);
  return code;
}
