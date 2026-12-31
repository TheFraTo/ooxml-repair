import { deflateRawSync } from 'node:zlib';
import { describe, expect, test } from 'vitest';
import { crc32, inflateEntry, readZip, writeZip, ZipError } from '../src/zip.js';
import { zipOf } from './helpers.js';

const text = (b: Uint8Array) => Buffer.from(b).toString();

describe('zip', () => {
  test('reads back what it writes', () => {
    const bytes = writeZip([{ name: 'a.xml', data: Buffer.from('<a/>') }, { name: 'd/é.bin', data: new Uint8Array(5000) }]);
    const { entries } = readZip(bytes);
    expect(entries.map((e) => e.name)).toEqual(['a.xml', 'd/é.bin']);
    expect(text(inflateEntry(entries[0]!))).toBe('<a/>');
    expect(inflateEntry(entries[1]!)).toHaveLength(5000);
  });

  test('is deterministic', () => {
    const make = () => writeZip([{ name: 'a', data: Buffer.from('x') }]);
    expect(Buffer.compare(make(), make())).toBe(0);
  });

  test.each([
    ['empty input', new Uint8Array(0), 'not-a-zip'],
    ['plain text', Buffer.from('<html>not a document</html>'), 'not-a-zip'],
    ['legacy or encrypted file', Buffer.from('d0cf11e0a1b11ae1' + '00'.repeat(600), 'hex'), 'ole-file'],
    ['truncated archive', zipOf({ 'a.xml': 'x'.repeat(500) }).subarray(0, 60), 'not-a-zip'],
  ])('refuses %s', (_n, bytes, code) => {
    expect(() => readZip(bytes)).toThrow(expect.objectContaining({ code }));
  });

  test('stops a bomb whose header lies about its size', () => {
    const packed = deflateRawSync(new Uint8Array(20_000_000));
    const bytes = zipOf({ 'a.xml': 'x' }, { raw: { 'bomb.xml': { packed, size: 10 } } });
    const entry = readZip(bytes).entries.find((e) => e.name === 'bomb.xml')!;
    expect(() => inflateEntry(entry)).toThrow(ZipError);
  });

  test('refuses an archive that declares too much data', () => {
    const packed = deflateRawSync(new Uint8Array(3_000_000));
    const bytes = zipOf({}, { raw: { 'bomb.xml': { packed, size: 3_000_000 } } });
    expect(() => readZip(bytes, { maxTotalBytes: 1_000_000 })).toThrow(expect.objectContaining({ code: 'too-large' }));
  });

  test('refuses too many entries', () => {
    const files = Object.fromEntries(Array.from({ length: 20 }, (_, i) => [`f${i}`, 'x']));
    expect(() => readZip(zipOf(files), { maxEntries: 10 })).toThrow(expect.objectContaining({ code: 'too-many-entries' }));
  });

  test('refuses entries that share the same compressed bytes', () => {
    const bytes = Buffer.from(zipOf({ a: 'same', b: 'same' }));
    // Point the second central record at the first local header.
    const second = bytes.lastIndexOf(Buffer.from('504b0102', 'hex'));
    bytes.writeUInt32LE(0, second + 42);
    expect(() => readZip(bytes)).toThrow(expect.objectContaining({ code: 'overlapping-entries' }));
  });

  test('refuses encrypted entries', () => {
    const bytes = Buffer.from(zipOf({ a: 'x' }));
    bytes.writeUInt16LE(1, bytes.indexOf(Buffer.from('504b0102', 'hex')) + 8);
    expect(() => readZip(bytes)).toThrow(expect.objectContaining({ code: 'encrypted' }));
  });

  test('reports damaged data', () => {
    const bytes = Buffer.from(zipOf({ a: 'hello' }));
    bytes.writeUInt32LE(123, bytes.indexOf(Buffer.from('504b0102', 'hex')) + 16);
    expect(() => inflateEntry(readZip(bytes).entries[0]!)).toThrow(expect.objectContaining({ code: 'damaged-entry' }));
  });

  test('computes the standard CRC', () => {
    expect(crc32(Buffer.from('123456789'))).toBe(0xcbf43926);
  });
});
