import { zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { OoxmlError } from './errors';
import { crc32, inflateEntry, isZip, readZip, writeZip } from './zip';

const enc = new TextEncoder();

describe('zip', () => {
  it('computes CRC-32', () => {
    expect(crc32(enc.encode('123456789'))).toBe(0xcbf43926);
    expect(crc32(new Uint8Array())).toBe(0);
  });

  it('writes and reads entries in the given order, including numeric and unicode names', () => {
    const names = ['b.xml', '10', '2', 'a/ü.txt', 'dir/'];
    const zip = writeZip(names.map((name) => ({ name, data: enc.encode(`content of ${name}`) })));
    expect(isZip(zip)).toBe(true);
    const entries = readZip(zip);
    expect(entries.map((e) => e.name)).toEqual(names);
    for (const e of entries) {
      expect(new TextDecoder().decode(inflateEntry(e))).toBe(`content of ${e.name}`);
    }
  });

  it('stores incompressible data and deflates compressible data', () => {
    const random = new Uint8Array(256).map((_, i) => (i * 7919 + 13) % 251);
    const repetitive = enc.encode('abc'.repeat(1000));
    const [a, b] = readZip(
      writeZip([
        { name: 'r', data: random },
        { name: 'z', data: repetitive },
      ]),
    );
    expect(a!.method).toBe(0);
    expect(b!.method).toBe(8);
    expect(inflateEntry(a!)).toEqual(random);
    expect(inflateEntry(b!)).toEqual(repetitive);
  });

  it('copies raw entries without recompressing them', () => {
    const source = readZip(writeZip([{ name: 'x.xml', data: enc.encode('<x/>'.repeat(100)) }]));
    const copy = readZip(writeZip([{ name: 'x.xml', raw: source[0]! }]));
    expect(copy[0]!.compressed).toEqual(source[0]!.compressed);
    expect(copy[0]!.crc32).toBe(source[0]!.crc32);
  });

  it('reads archives written by another implementation (fflate, with data descriptors off)', () => {
    const zip = zipSync({ 'one.txt': enc.encode('1'), 'sub/two.txt': enc.encode('22') });
    const entries = readZip(zip);
    expect(entries.map((e) => e.name)).toEqual(['one.txt', 'sub/two.txt']);
    expect(inflateEntry(entries[1]!)).toEqual(enc.encode('22'));
  });

  it('reports corrupt archives and checksum mismatches', () => {
    expect(() => readZip(enc.encode('not a zip at all, definitely not'))).toThrow(OoxmlError);
    const zip = writeZip([{ name: 'a', data: enc.encode('hello hello hello hello') }]);
    const entry = readZip(zip)[0]!;
    expect(() => inflateEntry({ ...entry, crc32: entry.crc32 ^ 1 })).toThrow(/checksum/);
  });
});
