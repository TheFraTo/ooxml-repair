import { existsSync } from 'node:fs';
import { link, mkdir, mkdtemp, readdir, readFile, rm, symlink, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { main } from '../src/cli.js';
import { diagnose, diagnoseFile, FileError, repairFile } from '../src/index.js';
import { source } from './generate.js';
import { damage, fixture, swap, zipOf } from './helpers.js';

const WORK = fileURLToPath(new URL('../.work/', import.meta.url));
let dir: string;
let bad: string;
let good: string;
let badBytes: Uint8Array;

beforeEach(async () => {
  await mkdir(WORK, { recursive: true });
  dir = await mkdtemp(join(WORK, 'cli-'));
  bad = join(dir, 'report.docx');
  good = join(dir, 'fine.docx');
  badBytes = damage(await source('python-docx.docx'), (f) => swap(f, 'word/document.xml', 'Plain, ', 'R&D, '));
  await writeFile(bad, badBytes);
  await writeFile(good, fixture('python-docx.docx'));
});
afterEach(() => rm(dir, { recursive: true, force: true }));

async function run(...args: string[]): Promise<{ code: number; out: string; err: string }> {
  let out = '';
  let err = '';
  const code = await main(args, { out: (s) => { out += s; }, err: (s) => { err += s; } });
  return { code, out, err };
}

describe('check', () => {
  test('a healthy file', async () => {
    expect(await run('check', good)).toEqual({ code: 0, out: `${good}: no problem found\n`, err: '' });
  });

  test('a damaged file: says what, where, and what the repair would do', async () => {
    const { code, out } = await run('check', bad);
    expect(code).toBe(1);
    expect(out).toContain('1 error');
    expect(out).toContain('malformed-xml');
    expect(out).toContain('word/document.xml:');
    expect(out).toMatch(/fix: /);
    expect(out).toContain('ooxml-repair fix');
  });

  test('--json describes every file, and nothing else is printed', async () => {
    const { code, out } = await run('check', '--json', good, bad);
    expect(code).toBe(1);
    const { files } = JSON.parse(out);
    expect(files).toHaveLength(2);
    expect(files[0]).toMatchObject({ file: good, ok: true, format: 'docx', findings: [] });
    expect(files[1]).toMatchObject({ file: bad, ok: false, errors: 1, findings: [{ rule: 'malformed-xml', part: 'word/document.xml' }] });
  });

  test('a file that does not exist does not stop the others', async () => {
    const { code, out } = await run('check', '--json', join(dir, 'none.docx'), good);
    expect(code).toBe(2);
    expect(JSON.parse(out).files).toMatchObject([{ error: { code: 'not-found' } }, { ok: true }]);
    expect(await run('check', join(dir, 'none.docx'))).toMatchObject({ code: 2, err: expect.stringContaining('no such file') });
  });

  test('many findings of one kind are summed up', async () => {
    await writeFile(bad, damage(fixture('python-docx.docx'), (f) => swap(f, 'word/document.xml', '<w:sectPr', `${'<w:p><w:pPr><w:jc w:val="middle"/></w:pPr></w:p>'.repeat(50)}<w:sectPr`)));
    const { out } = await run('check', bad);
    expect(out).toContain('and 47 more');
    expect(out.split('\n').length).toBeLessThan(25);
  });

  test('text from the file cannot control the terminal', async () => {
    const evil = 'x\u001b]0;owned\u0007\u202e\u009b31m';
    await writeFile(bad, zipOf({ ...{ '[Content_Types].xml': '<Types/>', 'word/document.xml': '<a/>' }, [`word/${evil}.xml`]: '<a>&</a>' }));
    for (const args of [['check', bad], ['check', '--json', bad]]) {
      const { out } = await run(...args);
      expect(out).toContain('owned');
      expect(out).not.toMatch(/[\u0000-\u0009\u000b-\u001f\u007f-\u009f\u202a-\u202e]/);
    }
  });
});

describe('fix', () => {
  test('writes a new file and leaves the original alone', async () => {
    const { code, out } = await run('fix', bad);
    const output = join(dir, 'report.repaired.docx');
    expect(code).toBe(0);
    expect(out).toContain(output);
    expect(diagnose(await readFile(output)).ok).toBe(true);
    expect(await readFile(bad)).toEqual(Buffer.from(badBytes));
    expect((await readdir(dir)).sort()).toEqual(['fine.docx', 'report.docx', 'report.repaired.docx']);
  });

  test('a healthy file: nothing is written', async () => {
    const { code, out } = await run('fix', good);
    expect(code).toBe(0);
    expect(out).toContain('nothing to repair');
    expect(await readdir(dir)).toHaveLength(2);
  });

  test('-o and --json', async () => {
    const output = join(dir, 'out.docx');
    const { code, out } = await run('fix', bad, '-o', output, '--json');
    expect(code).toBe(0);
    expect(JSON.parse(out).files).toMatchObject([{ file: bad, output, status: 'repaired', fixedCount: 1, remaining: [] }]);
    expect(existsSync(output)).toBe(true);
  });

  test('an existing file is only replaced with --force', async () => {
    const output = join(dir, 'report.repaired.docx');
    await writeFile(output, 'precious');
    expect(await run('fix', bad)).toMatchObject({ code: 2, err: expect.stringContaining('--force') });
    expect(await readFile(output, 'utf8')).toBe('precious');
    expect((await run('fix', bad, '--force')).code).toBe(0);
    expect(diagnose(await readFile(output)).ok).toBe(true);
    expect(await readdir(dir)).toHaveLength(3);
  });

  test('the original is never replaced, whatever name it goes by', async () => {
    const hard = join(dir, 'hard.docx');
    await link(bad, hard);
    const names = [bad, join(dir, '.', 'sub', '..', 'report.docx'), hard];
    if (process.platform === 'win32') names.push(join(dir, 'REPORT.DOCX'));
    try {
      await symlink(bad, join(dir, 'soft.docx'));
      names.push(join(dir, 'soft.docx'));
    } catch { /* Windows may not allow symbolic links. */ }
    for (const name of names) {
      const { code, err } = await run('fix', bad, '-o', name, '--force');
      expect(code, name).toBe(2);
      expect(err, name).toContain('original');
    }
    expect(await readFile(bad)).toEqual(Buffer.from(badBytes));
  });

  test.runIf(process.platform === 'win32')('a hidden stream of the original is no place to write', async () => {
    const { code, err } = await run('fix', bad, '-o', `${bad}:hidden`);
    expect(code).toBe(2);
    expect(err).toContain('not a file name');
    await expect(readFile(`${bad}:hidden`)).rejects.toThrow();
  });

  test('what cannot be repaired fails without writing', async () => {
    await writeFile(bad, 'hello');
    const { code, out } = await run('fix', bad);
    expect(code).toBe(1);
    expect(out).toContain('not-a-zip');
    expect(await readdir(dir)).toHaveLength(2);
  });

  test('repairs that lose something are marked, and --lossless-only skips them', async () => {
    await writeFile(bad, damage(fixture('python-pptx.pptx'), (f) => { delete f['ppt/media/image1.png']; }));
    const { code, out } = await run('fix', bad, '--lossless-only');
    expect(code).toBe(1);
    expect(out).toContain('missing-relationship-target');
    const all = await run('fix', bad, '-o', join(dir, 'all.pptx'));
    expect(all.code).toBe(0);
    expect(all.out).toMatch(/loses? /i);
  });
});

describe('usage', () => {
  test.each([[[]], [['check']], [['mend', 'x.docx']], [['check', '--what', 'x.docx']], [['check', 'x.docx', '--force']], [['fix', 'a.docx', 'b.docx', '-o', 'c.docx']]])('%j is refused', async (args) => {
    const { code, out, err } = await run(...args);
    expect(code).toBe(2);
    expect(out).toBe('');
    expect(err).toContain('ooxml-repair --help');
  });

  test('--help and --version', async () => {
    expect(await run('--help')).toMatchObject({ code: 0, out: expect.stringContaining('ooxml-repair fix') });
    const { version } = JSON.parse(await readFile(new URL('../package.json', import.meta.url), 'utf8'));
    expect(await run('--version')).toEqual({ code: 0, out: `${version}\n`, err: '' });
  });
});

describe('the file functions of the library', () => {
  test('diagnoseFile and repairFile', async () => {
    expect((await diagnoseFile(bad)).errors).toBe(1);
    const result = await repairFile(bad);
    expect(result).toMatchObject({ status: 'repaired', outputPath: join(dir, 'report.repaired.docx') });
    await expect(repairFile(bad)).rejects.toMatchObject({ code: 'output-exists' });
    await expect(repairFile(bad, { outputPath: bad, overwrite: true })).rejects.toBeInstanceOf(FileError);
  });

  test('a folder and a file over the limit are refused before they are read', async () => {
    await expect(diagnoseFile(dir)).rejects.toMatchObject({ code: 'not-a-file' });
    await expect(diagnoseFile(bad, { limits: { maxTotalBytes: 100 } })).rejects.toMatchObject({ code: 'too-large' });
  });
});
