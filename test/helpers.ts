import { readFileSync } from 'node:fs';
import { crc32, inflateEntry, readZip } from '../src/zip.js';
import { deflateRawSync } from 'node:zlib';

export type Files = Record<string, string | Uint8Array>;

interface Entry { name: string; packed: Uint8Array; size: number; crc: number }

/**
 * A deliberately naive zip writer: it writes whatever it is told, duplicates,
 * bad paths and lies about sizes included, which the real one refuses to do.
 */
export function zipOf(
  files: Files | [string, string | Uint8Array][],
  options: { raw?: Record<string, { packed: Uint8Array; size: number }> } = {},
): Uint8Array {
  const entries: Entry[] = (Array.isArray(files) ? files : Object.entries(files)).map(([name, content]) => {
    const data = typeof content === 'string' ? Buffer.from(content) : content;
    return { name, packed: deflateRawSync(data), size: data.length, crc: crc32(data) };
  });
  for (const [name, r] of Object.entries(options.raw ?? {})) entries.push({ name, ...r, crc: 0 });
  const local: Buffer[] = [];
  const central: Buffer[] = [];
  let offset = 0;
  for (const e of entries) {
    const name = Buffer.from(e.name);
    const head = Buffer.alloc(30);
    head.writeUInt32LE(0x04034b50, 0);
    head.writeUInt16LE(20, 4);
    head.writeUInt16LE(0x800, 6);
    head.writeUInt16LE(8, 8);
    head.writeUInt32LE(e.crc, 14);
    head.writeUInt32LE(e.packed.length, 18);
    head.writeUInt32LE(e.size, 22);
    head.writeUInt16LE(name.length, 26);
    const dir = Buffer.alloc(46);
    dir.writeUInt32LE(0x02014b50, 0);
    dir.writeUInt16LE(20, 6);
    dir.writeUInt16LE(0x800, 8);
    dir.writeUInt16LE(8, 10);
    dir.writeUInt32LE(e.crc, 16);
    dir.writeUInt32LE(e.packed.length, 20);
    dir.writeUInt32LE(e.size, 24);
    dir.writeUInt16LE(name.length, 28);
    dir.writeUInt32LE(offset, 42);
    local.push(head, name, Buffer.from(e.packed));
    central.push(dir, name);
    offset += 30 + name.length + e.packed.length;
  }
  const directory = Buffer.concat(central);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(entries.length, 8);
  end.writeUInt16LE(entries.length, 10);
  end.writeUInt32LE(directory.length, 12);
  end.writeUInt32LE(offset, 16);
  return Buffer.concat([...local, directory, end]);
}

/** Every part of a package as text (binary parts stay bytes). */
export function unzip(bytes: Uint8Array): Files {
  const out: Files = {};
  for (const entry of readZip(bytes).entries) {
    if (entry.name.endsWith('/')) continue;
    const data = inflateEntry(entry);
    out[entry.name] = /\.(xml|rels|vml)$/i.test(entry.name) ? Buffer.from(data).toString() : data;
  }
  return out;
}

export const fixture = (name: string): Uint8Array => readFileSync(new URL(`./fixtures/${name}`, import.meta.url));

/** Applies `edit` to the parts of a package and zips it again. */
export function damage(bytes: Uint8Array, edit: (files: Files) => void): Uint8Array {
  const files = unzip(bytes);
  edit(files);
  return zipOf(files);
}

/** Replaces text in one part, and fails when there is nothing to replace. */
export function swap(files: Files, part: string, from: string | RegExp, to: string): void {
  const before = files[part];
  if (typeof before !== 'string') throw new Error(`no such part: ${part}`);
  const after = before.replace(from, to);
  if (after === before) throw new Error(`nothing to replace in ${part}: ${from}`);
  files[part] = after;
}
