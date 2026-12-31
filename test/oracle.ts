import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { validateFile } from '@xarsh/ooxml-validator';

const ROOT = new URL('../.work/', import.meta.url);

/** What Microsoft's Open XML SDK says about a file: an opinion independent of our tables' use. */
export async function sdkErrors(bytes: Uint8Array, name: string): Promise<string[]> {
  const { mkdir } = await import('node:fs/promises');
  const { fileURLToPath } = await import('node:url');
  const root = fileURLToPath(ROOT);
  await mkdir(root, { recursive: true });
  const dir = await mkdtemp(join(root, 'oracle-'));
  try {
    const file = join(dir, `file${name.slice(name.lastIndexOf('.'))}`);
    await writeFile(file, bytes);
    const result = await validateFile(file, { officeVersion: 'Microsoft365' });
    return result.errors.map((e) => `${e.path ?? ''} ${e.xPath ?? ''} ${e.description}`);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
}
