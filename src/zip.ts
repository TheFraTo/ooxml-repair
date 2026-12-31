import { deflateRawSync, inflateRawSync } from 'node:zlib';

export type ZipErrorCode =
  | 'not-a-zip' | 'ole-file' | 'encrypted' | 'unsupported' | 'damaged-entry'
  | 'too-many-entries' | 'too-large' | 'overlapping-entries';

export class ZipError extends Error {
  constructor(readonly code: ZipErrorCode, message: string) {
    super(message);
    this.name = 'ZipError';
  }
}

export interface ZipLimits {
  /** Most entries an archive may hold. */
  maxEntries: number;
  /** Most bytes all entries together may unpack to. */
  maxTotalBytes: number;
}

export const DEFAULT_ZIP_LIMITS: ZipLimits = { maxEntries: 20_000, maxTotalBytes: 512 * 1024 * 1024 };

export interface ZipEntry {
  name: string;
  /** 0 = stored, 8 = deflated. */
  method: number;
  packed: Uint8Array;
  size: number;
  crc: number;
}

const LOCAL = 0x04034b50;
const CENTRAL = 0x02014b50;
const END = 0x06054b50;

const CRC_TABLE = Uint32Array.from({ length: 256 }, (_, n) => {
  let c = n;
  for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  return c >>> 0;
});

export function crc32(bytes: Uint8Array): number {
  let crc = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) crc = CRC_TABLE[(crc ^ bytes[i]!) & 0xff]! ^ (crc >>> 8);
  return (crc ^ 0xffffffff) >>> 0;
}

function decodeName(bytes: Uint8Array): string {
  try {
    return new TextDecoder('utf-8', { fatal: true, ignoreBOM: true }).decode(bytes);
  } catch {
    return Buffer.from(bytes).toString('latin1');
  }
}

function findEnd(buf: Buffer): number {
  const lowest = Math.max(0, buf.length - 22 - 0xffff);
  for (let i = buf.length - 22; i >= lowest; i--) {
    if (buf.readUInt32LE(i) === END && i + 22 + buf.readUInt16LE(i + 20) <= buf.length) return i;
  }
  return -1;
}

/**
 * Reads the directory of an archive. Nothing is unpacked here and nothing is
 * ever written to disk, so entry names are only labels.
 */
export function readZip(bytes: Uint8Array, limits: Partial<ZipLimits> = {}): { entries: ZipEntry[] } {
  const { maxEntries, maxTotalBytes } = { ...DEFAULT_ZIP_LIMITS, ...limits };
  const buf = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (buf.length >= 8 && buf.readUInt32BE(0) === 0xd0cf11e0) {
    throw new ZipError('ole-file', 'This is a legacy (.doc, .xls, .ppt) or password-protected file, not a .docx, .xlsx or .pptx package.');
  }
  const end = buf.length < 22 ? -1 : findEnd(buf);
  if (end < 0) {
    throw new ZipError('not-a-zip', buf.length === 0 ? 'The file is empty.'
      : 'This is not a complete ZIP archive: the file is truncated, or it is not an Office document.');
  }
  const count = buf.readUInt16LE(end + 10);
  const dirSize = buf.readUInt32LE(end + 12);
  const dirOffset = buf.readUInt32LE(end + 16);
  if (count === 0xffff || dirOffset === 0xffffffff) throw new ZipError('unsupported', 'ZIP64 archives are not supported.');
  if (count > maxEntries) throw new ZipError('too-many-entries', `The archive holds ${count} entries; the limit is ${maxEntries}.`);
  if (dirOffset + dirSize > end) throw new ZipError('not-a-zip', 'The ZIP directory is damaged.');

  const entries: ZipEntry[] = [];
  const spans: [number, number][] = [];
  let total = 0;
  let at = dirOffset;
  for (let i = 0; i < count; i++) {
    if (at + 46 > end || buf.readUInt32LE(at) !== CENTRAL) throw new ZipError('not-a-zip', 'The ZIP directory is damaged.');
    const flags = buf.readUInt16LE(at + 8);
    const method = buf.readUInt16LE(at + 10);
    const crc = buf.readUInt32LE(at + 16);
    const packedSize = buf.readUInt32LE(at + 20);
    const size = buf.readUInt32LE(at + 24);
    const nameLength = buf.readUInt16LE(at + 28);
    const local = buf.readUInt32LE(at + 42);
    const name = decodeName(buf.subarray(at + 46, at + 46 + nameLength));
    at += 46 + nameLength + buf.readUInt16LE(at + 30) + buf.readUInt16LE(at + 32);

    if (flags & 1) throw new ZipError('encrypted', 'The archive is encrypted.');
    if (packedSize === 0xffffffff || size === 0xffffffff || local === 0xffffffff) {
      throw new ZipError('unsupported', 'ZIP64 archives are not supported.');
    }
    if (method !== 0 && method !== 8) throw new ZipError('unsupported', `Compression method ${method} is not allowed in Office files.`);
    total += size;
    if (total > maxTotalBytes) throw new ZipError('too-large', `The archive unpacks to more than ${maxTotalBytes} bytes.`);
    if (local + 30 > buf.length || buf.readUInt32LE(local) !== LOCAL) throw new ZipError('not-a-zip', 'A ZIP entry is damaged.');
    const start = local + 30 + buf.readUInt16LE(local + 26) + buf.readUInt16LE(local + 28);
    if (start + packedSize > dirOffset) throw new ZipError('not-a-zip', 'A ZIP entry is damaged.');
    spans.push([local, start + packedSize]);
    entries.push({ name, method, packed: buf.subarray(start, start + packedSize), size, crc });
  }
  spans.sort((a, b) => a[0] - b[0]);
  for (let i = 1; i < spans.length; i++) {
    if (spans[i]![0] < spans[i - 1]![1]) throw new ZipError('overlapping-entries', 'ZIP entries overlap, as in a ZIP bomb.');
  }
  return { entries };
}

/** Unpacks one entry, never producing more than the size it declared. */
export function inflateEntry(entry: ZipEntry): Uint8Array {
  let data: Uint8Array;
  if (entry.method === 0) data = entry.packed;
  else {
    try {
      data = inflateRawSync(entry.packed, { maxOutputLength: Math.max(1, entry.size) });
    } catch {
      throw new ZipError('damaged-entry', 'The compressed data is damaged, or larger than it declares.');
    }
  }
  if (data.length !== entry.size || crc32(data) !== entry.crc) {
    throw new ZipError('damaged-entry', 'The data does not match its checksum.');
  }
  return data;
}

export type ZipSource = { name: string; data: Uint8Array } | ZipEntry;

/** Writes an archive. The same input always gives the same bytes. */
export function writeZip(sources: ZipSource[]): Uint8Array {
  if (sources.length >= 0xffff) throw new ZipError('too-many-entries', 'Too many entries for a ZIP archive.');
  const body: Uint8Array[] = [];
  const directory: Uint8Array[] = [];
  let offset = 0;
  let directorySize = 0;
  for (const source of sources) {
    const entry = 'data' in source ? pack(source.name, source.data) : source;
    const name = Buffer.from(entry.name);
    const common = Buffer.alloc(26);
    common.writeUInt16LE(20, 0);
    common.writeUInt16LE(0x0800, 2);
    common.writeUInt16LE(entry.method, 4);
    common.writeUInt16LE(0x0021, 8); // 1980-01-01, the first date ZIP can express
    common.writeUInt32LE(entry.crc, 10);
    common.writeUInt32LE(entry.packed.length, 14);
    common.writeUInt32LE(entry.size, 18);
    common.writeUInt16LE(name.length, 22);
    const local = Buffer.alloc(4);
    local.writeUInt32LE(LOCAL, 0);
    body.push(local, common, name, entry.packed);
    const head = Buffer.alloc(6);
    head.writeUInt32LE(CENTRAL, 0);
    head.writeUInt16LE(20, 4);
    const tail = Buffer.alloc(14);
    tail.writeUInt32LE(offset, 10);
    directory.push(head, common, tail, name);
    offset += 30 + name.length + entry.packed.length;
    directorySize += 46 + name.length;
  }
  if (offset + directorySize > 0xfffffffe) throw new ZipError('too-large', 'The archive would be larger than 4 GB.');
  const end = Buffer.alloc(22);
  end.writeUInt32LE(END, 0);
  end.writeUInt16LE(sources.length, 8);
  end.writeUInt16LE(sources.length, 10);
  end.writeUInt32LE(directorySize, 12);
  end.writeUInt32LE(offset, 16);
  return Buffer.concat([...body, ...directory, end]);
}

function pack(name: string, data: Uint8Array): ZipEntry {
  const deflated = deflateRawSync(data);
  const smaller = deflated.length < data.length;
  return { name, method: smaller ? 8 : 0, packed: smaller ? deflated : data, size: data.length, crc: crc32(data) };
}
