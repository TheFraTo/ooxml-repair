import { randomBytes } from 'node:crypto';
import { open, rename, stat, unlink } from 'node:fs/promises';
import { basename, dirname, extname, join, resolve } from 'node:path';
import { diagnose, repair } from './engine.js';
import type { Options, RepairOptions, RepairResult, Report } from './types.js';
import { DEFAULT_ZIP_LIMITS } from './zip.js';

export type FileErrorCode = 'not-found' | 'not-a-file' | 'too-large' | 'output-exists' | 'output-is-input' | 'read-failed' | 'write-failed';

export class FileError extends Error {
  constructor(readonly code: FileErrorCode, message: string, options?: ErrorOptions) {
    super(message, options);
    this.name = 'FileError';
  }
}

export interface RepairFileOptions extends RepairOptions {
  /** Where to write the repaired file. Default: "name.repaired.ext" next to the original. */
  outputPath?: string;
  /** Replace a file that is already there. The original itself is never replaced. */
  overwrite?: boolean;
}

export interface RepairFileResult extends RepairResult {
  /** The file that was written, or null when nothing was. */
  outputPath: string | null;
}

const reason = (e: unknown): string => (e as NodeJS.ErrnoException).code ?? (e as Error).message;

async function read(path: string, options: Options): Promise<Uint8Array> {
  try {
    const { size } = await regularFile(path);
    const max = options.limits?.maxTotalBytes ?? DEFAULT_ZIP_LIMITS.maxTotalBytes;
    if (size > max) throw new FileError('too-large', `the file has ${size} bytes; the limit is ${max}`);
    const file = await open(path, 'r');
    try {
      return await file.readFile();
    } finally {
      await file.close();
    }
  } catch (e) {
    if (e instanceof FileError) throw e;
    throw new FileError('read-failed', `the file cannot be read (${reason(e)})`, { cause: e });
  }
}

/** Looks before opening: opening a pipe or a device could wait for ever. */
async function regularFile(path: string): Promise<{ size: number }> {
  let info;
  try {
    info = await stat(path);
  } catch (e) {
    if (reason(e) === 'ENOENT') throw new FileError('not-found', 'no such file', { cause: e });
    throw e;
  }
  if (!info.isFile()) throw new FileError('not-a-file', 'this is not a file');
  return info;
}

/** True when both paths lead to one file, be it through links or through another spelling. */
async function isSameFile(a: string, b: string): Promise<boolean> {
  if (resolve(a) === resolve(b)) return true;
  try {
    const [x, y] = await Promise.all([stat(a, { bigint: true }), stat(b, { bigint: true })]);
    return x.dev === y.dev && x.ino === y.ino;
  } catch {
    return false;
  }
}

async function writeNew(path: string, bytes: Uint8Array): Promise<void> {
  const file = await open(path, 'wx');
  try {
    await file.writeFile(bytes);
    await file.close();
  } catch (e) {
    await file.close().catch(() => {});
    await unlink(path).catch(() => {});
    throw e;
  }
}

async function write(path: string, bytes: Uint8Array, overwrite: boolean): Promise<void> {
  try {
    if (!overwrite) return await writeNew(path, bytes);
    // Written next to the old file and moved over it, so that there is always a whole one.
    const temporary = join(dirname(path), `.${randomBytes(6).toString('hex')}.tmp`);
    await writeNew(temporary, bytes);
    try {
      await rename(temporary, path);
    } catch (e) {
      await unlink(temporary).catch(() => {});
      throw e;
    }
  } catch (e) {
    if (reason(e) === 'EEXIST') throw new FileError('output-exists', `"${path}" already exists`, { cause: e });
    throw new FileError('write-failed', `"${path}" cannot be written (${reason(e)})`, { cause: e });
  }
}

/** Where a repaired file goes unless told otherwise. */
export function defaultOutputPath(path: string): string {
  const extension = extname(path);
  return join(dirname(path), `${basename(path, extension)}.repaired${extension}`);
}

/** Like `diagnose`, for a file on disk. Rejects with a FileError when it cannot be read. */
export async function diagnoseFile(path: string, options: Options = {}): Promise<Report> {
  return diagnose(await read(path, options), options);
}

/**
 * Like `repair`, for a file on disk. Writes a new file when there was something
 * to repair, and never touches the original.
 */
export async function repairFile(path: string, options: RepairFileOptions = {}): Promise<RepairFileResult> {
  const { outputPath = defaultOutputPath(path), overwrite = false } = options;
  if (process.platform === 'win32' && basename(outputPath).includes(':')) {
    throw new FileError('write-failed', `"${outputPath}" is not a file name; a ":" would write into a hidden stream of another file`);
  }
  if (await isSameFile(path, outputPath)) throw new FileError('output-is-input', 'the output would replace the original file');
  const result = repair(await read(path, options), options);
  if (!result.output) return { ...result, outputPath: null };
  await write(outputPath, result.output, overwrite);
  return { ...result, outputPath };
}
