import { deflateSync, inflateSync } from 'fflate';
import { OoxmlError } from './errors';

/**
 * A ZIP entry as stored in the archive. Compressed bytes are kept so untouched entries can be
 * copied into a new archive without recompressing them.
 */
export interface ZipEntry {
  name: string;
  /** 0 = stored, 8 = deflate. */
  method: number;
  crc32: number;
  size: number;
  compressed: Uint8Array;
  /** General-purpose flags from the central directory. */
  flags: number;
  dosTime: number;
  dosDate: number;
  externalAttributes: number;
  versionMadeBy: number;
  comment: string;
}

/** An entry to write. Either `data` (new content) or the original `raw` entry for pass-through. */
export type ZipWriteEntry = { name: string; data: Uint8Array } | { name: string; raw: ZipEntry };

const SIG_LOCAL = 0x04034b50;
const SIG_CENTRAL = 0x02014b50;
const SIG_EOCD = 0x06054b50;
const SIG_ZIP64_EOCD = 0x06064b50;
const SIG_ZIP64_LOCATOR = 0x07064b50;
const FLAG_ENCRYPTED = 0x1;
const FLAG_DATA_DESCRIPTOR = 0x8;
const FLAG_UTF8 = 0x800;

const CRC_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    table[n] = c >>> 0;
  }
  return table;
})();

/** CRC-32 (IEEE) as used by ZIP. */
export function crc32(data: Uint8Array): number {
  let c = 0xffffffff;
  for (let i = 0; i < data.length; i++) c = CRC_TABLE[(c ^ data[i]!) & 0xff]! ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

/** True when the bytes start with a ZIP local file header (or are an empty archive). */
export function isZip(bytes: Uint8Array): boolean {
  if (bytes.length < 4) return false;
  const sig = (bytes[0]! | (bytes[1]! << 8) | (bytes[2]! << 16) | (bytes[3]! << 24)) >>> 0;
  return sig === SIG_LOCAL || sig === SIG_EOCD;
}

const utf8 = new TextDecoder('utf-8');
const utf8Encoder = new TextEncoder();

function decodeName(bytes: Uint8Array, flags: number): string {
  if (flags & FLAG_UTF8) return utf8.decode(bytes);
  // Without the UTF-8 flag names are nominally CP437; in practice OOXML names are ASCII.
  let ascii = true;
  for (const b of bytes) if (b > 0x7f) ascii = false;
  if (ascii) return String.fromCharCode(...bytes);
  return new TextDecoder('utf-8', { fatal: false }).decode(bytes);
}

function corrupt(message: string): OoxmlError {
  return new OoxmlError('corrupt-zip', `Corrupt ZIP archive: ${message}`);
}

/** Reads the central directory of a ZIP archive. Entry order follows the central directory. */
export function readZip(bytes: Uint8Array): ZipEntry[] {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const u16 = (o: number) => view.getUint16(o, true);
  const u32 = (o: number) => view.getUint32(o, true);
  const u64 = (o: number) => Number(view.getBigUint64(o, true));

  let eocd = -1;
  const minPos = Math.max(0, bytes.length - 22 - 0xffff);
  for (let i = bytes.length - 22; i >= minPos; i--) {
    if (u32(i) === SIG_EOCD) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) throw corrupt('end of central directory not found');

  let count = u16(eocd + 10);
  let cdOffset = u32(eocd + 16);
  if (count === 0xffff || cdOffset === 0xffffffff) {
    const loc = eocd - 20;
    if (loc >= 0 && u32(loc) === SIG_ZIP64_LOCATOR) {
      const z = u64(loc + 8);
      if (u32(z) !== SIG_ZIP64_EOCD) throw corrupt('bad ZIP64 record');
      count = u64(z + 32);
      cdOffset = u64(z + 48);
    }
  }

  const entries: ZipEntry[] = [];
  let p = cdOffset;
  for (let n = 0; n < count; n++) {
    if (p + 46 > bytes.length || u32(p) !== SIG_CENTRAL) throw corrupt('bad central directory');
    const versionMadeBy = u16(p + 4);
    const flags = u16(p + 8);
    const method = u16(p + 10);
    const dosTime = u16(p + 12);
    const dosDate = u16(p + 14);
    const crc = u32(p + 16);
    let csize = u32(p + 20);
    let size = u32(p + 24);
    const nameLen = u16(p + 28);
    const extraLen = u16(p + 30);
    const commentLen = u16(p + 32);
    const externalAttributes = u32(p + 38);
    let localOffset = u32(p + 42);
    const name = decodeName(bytes.subarray(p + 46, p + 46 + nameLen), flags);

    let e = p + 46 + nameLen;
    const extraEnd = e + extraLen;
    while (e + 4 <= extraEnd) {
      const id = u16(e);
      const len = u16(e + 2);
      if (id === 0x0001) {
        let q = e + 4;
        if (size === 0xffffffff) {
          size = u64(q);
          q += 8;
        }
        if (csize === 0xffffffff) {
          csize = u64(q);
          q += 8;
        }
        if (localOffset === 0xffffffff) localOffset = u64(q);
      }
      e += 4 + len;
    }
    const comment = utf8.decode(bytes.subarray(extraEnd, extraEnd + commentLen));
    p = extraEnd + commentLen;

    if (flags & FLAG_ENCRYPTED) {
      throw new OoxmlError('unsupported', `ZIP entry "${name}" is encrypted`);
    }
    if (u32(localOffset) !== SIG_LOCAL) throw corrupt(`bad local header for "${name}"`);
    const dataStart = localOffset + 30 + u16(localOffset + 26) + u16(localOffset + 28);
    if (dataStart + csize > bytes.length) throw corrupt(`truncated entry "${name}"`);

    entries.push({
      name,
      method,
      crc32: crc,
      size,
      compressed: bytes.subarray(dataStart, dataStart + csize),
      flags,
      dosTime,
      dosDate,
      externalAttributes,
      versionMadeBy,
      comment,
    });
  }
  return entries;
}

/** Decompresses an entry and verifies its CRC. */
export function inflateEntry(entry: ZipEntry): Uint8Array {
  let data: Uint8Array;
  if (entry.method === 0) data = entry.compressed.slice();
  else if (entry.method === 8)
    data = inflateSync(entry.compressed, { out: new Uint8Array(entry.size) });
  else
    throw new OoxmlError('unsupported', `ZIP compression method ${entry.method} is not supported`);
  if (data.length !== entry.size || crc32(data) !== entry.crc32) {
    throw corrupt(`checksum mismatch in "${entry.name}"`);
  }
  return data;
}

function dosDateTime(date: Date): { time: number; date: number } {
  const year = Math.max(1980, date.getFullYear());
  return {
    time: (date.getHours() << 11) | (date.getMinutes() << 5) | (date.getSeconds() >> 1),
    date: ((year - 1980) << 9) | ((date.getMonth() + 1) << 5) | date.getDate(),
  };
}

/**
 * Writes a ZIP archive with entries in the given order. Raw entries are copied without
 * recompression. ZIP64 is not written: archives over 4 GiB or 65535 entries are rejected.
 */
export function writeZip(entries: readonly ZipWriteEntry[], now = new Date()): Uint8Array {
  if (entries.length > 0xffff) throw new OoxmlError('unsupported', 'Too many ZIP entries');
  const stamp = dosDateTime(now);
  const chunks: Uint8Array[] = [];
  const central: Uint8Array[] = [];
  let offset = 0;

  for (const entry of entries) {
    let method: number;
    let crc: number;
    let size: number;
    let compressed: Uint8Array;
    let time = stamp.time;
    let date = stamp.date;
    let externalAttributes = 0;
    let versionMadeBy = 20;
    let comment = '';
    let keptFlags = 0;
    if ('raw' in entry) {
      const raw = entry.raw;
      ({ method, size, compressed } = raw);
      crc = raw.crc32;
      time = raw.dosTime;
      date = raw.dosDate;
      externalAttributes = raw.externalAttributes;
      versionMadeBy = raw.versionMadeBy;
      comment = raw.comment;
      keptFlags = raw.flags & 0x6;
    } else {
      size = entry.data.length;
      crc = crc32(entry.data);
      const deflated = deflateSync(entry.data, { level: 6 });
      if (deflated.length < size) {
        method = 8;
        compressed = deflated;
      } else {
        method = 0;
        compressed = entry.data;
      }
    }
    if (size > 0xfffffffe || compressed.length > 0xfffffffe || offset > 0xfffffffe) {
      throw new OoxmlError('unsupported', 'ZIP64 archives are not supported for writing');
    }
    const nameBytes = utf8Encoder.encode(entry.name);
    const commentBytes = utf8Encoder.encode(comment);
    const ascii = nameBytes.length === entry.name.length;
    const flags = (keptFlags & ~FLAG_DATA_DESCRIPTOR) | (ascii ? 0 : FLAG_UTF8);

    const local = new Uint8Array(30 + nameBytes.length);
    const lv = new DataView(local.buffer);
    lv.setUint32(0, SIG_LOCAL, true);
    lv.setUint16(4, 20, true);
    lv.setUint16(6, flags, true);
    lv.setUint16(8, method, true);
    lv.setUint16(10, time, true);
    lv.setUint16(12, date, true);
    lv.setUint32(14, crc, true);
    lv.setUint32(18, compressed.length, true);
    lv.setUint32(22, size, true);
    lv.setUint16(26, nameBytes.length, true);
    local.set(nameBytes, 30);

    const cd = new Uint8Array(46 + nameBytes.length + commentBytes.length);
    const cv = new DataView(cd.buffer);
    cv.setUint32(0, SIG_CENTRAL, true);
    cv.setUint16(4, versionMadeBy, true);
    cv.setUint16(6, 20, true);
    cv.setUint16(8, flags, true);
    cv.setUint16(10, method, true);
    cv.setUint16(12, time, true);
    cv.setUint16(14, date, true);
    cv.setUint32(16, crc, true);
    cv.setUint32(20, compressed.length, true);
    cv.setUint32(24, size, true);
    cv.setUint16(28, nameBytes.length, true);
    cv.setUint16(32, commentBytes.length, true);
    cv.setUint32(38, externalAttributes, true);
    cv.setUint32(42, offset, true);
    cd.set(nameBytes, 46);
    cd.set(commentBytes, 46 + nameBytes.length);

    chunks.push(local, compressed);
    central.push(cd);
    offset += local.length + compressed.length;
  }

  const cdStart = offset;
  let cdSize = 0;
  for (const c of central) cdSize += c.length;
  const eocd = new Uint8Array(22);
  const ev = new DataView(eocd.buffer);
  ev.setUint32(0, SIG_EOCD, true);
  ev.setUint16(8, entries.length, true);
  ev.setUint16(10, entries.length, true);
  ev.setUint32(12, cdSize, true);
  ev.setUint32(16, cdStart, true);

  const out = new Uint8Array(cdStart + cdSize + 22);
  let q = 0;
  for (const c of [...chunks, ...central]) {
    out.set(c, q);
    q += c.length;
  }
  out.set(eocd, q);
  return out;
}
