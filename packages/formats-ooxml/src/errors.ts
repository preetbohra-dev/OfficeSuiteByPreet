export type OoxmlErrorCode =
  | 'encrypted'
  | 'legacy-format'
  | 'not-a-package'
  | 'invalid-package'
  | 'corrupt-zip'
  | 'unsupported'
  | 'wrong-format'
  | 'invalid-input'
  | 'xml';

/** Base class for every error thrown by this package. `code` is stable and safe to switch on. */
export class OoxmlError extends Error {
  readonly code: OoxmlErrorCode;

  constructor(code: OoxmlErrorCode, message: string) {
    super(message);
    this.name = 'OoxmlError';
    this.code = code;
  }
}

/** The file is a password-protected (encrypted) Office document stored in a CFB container. */
export class EncryptedDocumentError extends OoxmlError {
  constructor() {
    super('encrypted', 'This document is password-protected (encrypted) and cannot be opened yet.');
    this.name = 'EncryptedDocumentError';
  }
}

export type LegacyFormat = 'doc' | 'xls' | 'ppt' | 'unknown';

/** The file is a legacy binary Office document (.doc/.xls/.ppt), which is not supported yet. */
export class LegacyFormatError extends OoxmlError {
  readonly format: LegacyFormat;

  constructor(format: LegacyFormat) {
    const label = format === 'unknown' ? 'legacy binary Office' : `.${format}`;
    super('legacy-format', `The ${label} format is not supported yet. Save it as OOXML first.`);
    this.name = 'LegacyFormatError';
    this.format = format;
  }
}

/** Malformed XML. `offset` is a character offset into the decoded text. */
export class XmlParseError extends OoxmlError {
  readonly offset: number;

  constructor(message: string, offset: number) {
    super('xml', `${message} (at offset ${offset})`);
    this.name = 'XmlParseError';
    this.offset = offset;
  }
}
