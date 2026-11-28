import { EncryptedDocumentError, LegacyFormatError, OoxmlError, type LegacyFormat } from './errors';
import { isZip } from './zip';

const CFB_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

/** Container format of a file, judged from its first bytes. */
export type ContainerKind = 'zip' | 'cfb' | 'unknown';

/** Identifies the container from the file signature. */
export function sniffContainer(bytes: Uint8Array): ContainerKind {
  if (isZip(bytes)) return 'zip';
  if (bytes.length >= 8 && CFB_MAGIC.every((b, i) => bytes[i] === b)) return 'cfb';
  return 'unknown';
}

function utf16(name: string): Uint8Array {
  const out = new Uint8Array(name.length * 2);
  for (let i = 0; i < name.length; i++) out[i * 2] = name.charCodeAt(i);
  return out;
}

function contains(haystack: Uint8Array, needle: Uint8Array): boolean {
  const first = needle[0];
  outer: for (let i = haystack.indexOf(first!); i >= 0; i = haystack.indexOf(first!, i + 1)) {
    if (i + needle.length > haystack.length) return false;
    for (let j = 1; j < needle.length; j++) if (haystack[i + j] !== needle[j]) continue outer;
    return true;
  }
  return false;
}

/** What a CFB (OLE2) file contains: an encrypted OOXML package or a legacy binary document. */
export type CfbKind = { kind: 'encrypted' } | { kind: 'legacy'; format: LegacyFormat };

/**
 * Classifies a CFB file by looking for well-known stream names in its directory. Stream names are
 * stored as UTF-16LE in directory entries, so a byte search finds them without a full CFB parser.
 */
export function classifyCfb(bytes: Uint8Array): CfbKind {
  if (contains(bytes, utf16('EncryptedPackage')) && contains(bytes, utf16('EncryptionInfo'))) {
    return { kind: 'encrypted' };
  }
  if (contains(bytes, utf16('WordDocument'))) return { kind: 'legacy', format: 'doc' };
  if (contains(bytes, utf16('PowerPoint Document'))) return { kind: 'legacy', format: 'ppt' };
  if (contains(bytes, utf16('Workbook')) || contains(bytes, utf16('Book'))) {
    return { kind: 'legacy', format: 'xls' };
  }
  return { kind: 'legacy', format: 'unknown' };
}

/** Throws a typed error unless the bytes look like a ZIP (OPC) package. */
export function assertZipContainer(bytes: Uint8Array): void {
  const container = sniffContainer(bytes);
  if (container === 'zip') return;
  if (container === 'cfb') {
    const cfb = classifyCfb(bytes);
    if (cfb.kind === 'encrypted') throw new EncryptedDocumentError();
    throw new LegacyFormatError(cfb.format);
  }
  throw new OoxmlError('not-a-package', 'Not an Office Open XML file (no ZIP signature).');
}
