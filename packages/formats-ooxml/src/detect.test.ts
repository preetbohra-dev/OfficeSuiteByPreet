import { describe, expect, it } from 'vitest';
import { detectDocument, openDocument } from './detect';
import { EncryptedDocumentError, LegacyFormatError, OoxmlError } from './errors';
import { OpcPackage } from './opc';
import { readDocx } from './docx/reader';
import { sniffContainer } from './sniff';
import { contentTypes, R_TYPE, rels, zipOf } from './test-fixtures';
import { writeDocx } from './docx/writer';

/** A fake CFB file: the OLE2 signature plus directory entries with the given stream names. */
function cfb(...streams: string[]): Uint8Array {
  const out = new Uint8Array(2048);
  out.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
  streams.forEach((name, i) => {
    const at = 1024 + i * 128;
    for (let j = 0; j < name.length; j++) out[at + j * 2] = name.charCodeAt(j);
  });
  return out;
}

function packageWithMain(contentType: string, mainPart = '/main/doc.xml'): Uint8Array {
  return zipOf({
    '[Content_Types].xml': contentTypes({ [mainPart]: contentType }),
    '_rels/.rels': rels([['rId1', R_TYPE + 'officeDocument', mainPart.slice(1)]]),
    [mainPart.slice(1)]: '<root/>',
  });
}

describe('detectDocument', () => {
  const cases: [string, string, string, boolean, boolean][] = [
    [
      'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
      'docx',
      'wordprocessing',
      false,
      false,
    ],
    [
      'application/vnd.ms-word.document.macroEnabled.main+xml',
      'docm',
      'wordprocessing',
      true,
      false,
    ],
    [
      'application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml',
      'dotx',
      'wordprocessing',
      false,
      true,
    ],
    [
      'application/vnd.ms-word.template.macroEnabledTemplate.main+xml',
      'dotm',
      'wordprocessing',
      true,
      true,
    ],
    [
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
      'xlsx',
      'spreadsheet',
      false,
      false,
    ],
    ['application/vnd.ms-excel.sheet.macroEnabled.main+xml', 'xlsm', 'spreadsheet', true, false],
    [
      'application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml',
      'xltx',
      'spreadsheet',
      false,
      true,
    ],
    ['application/vnd.ms-excel.template.macroEnabled.main+xml', 'xltm', 'spreadsheet', true, true],
    [
      'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml',
      'pptx',
      'presentation',
      false,
      false,
    ],
    [
      'application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml',
      'pptm',
      'presentation',
      true,
      false,
    ],
    [
      'application/vnd.openxmlformats-officedocument.presentationml.template.main+xml',
      'potx',
      'presentation',
      false,
      true,
    ],
    [
      'application/vnd.ms-powerpoint.template.macroEnabled.main+xml',
      'potm',
      'presentation',
      true,
      true,
    ],
    [
      'application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml',
      'ppsx',
      'presentation',
      false,
      false,
    ],
    [
      'application/vnd.ms-powerpoint.slideshow.macroEnabled.main+xml',
      'ppsm',
      'presentation',
      true,
      false,
    ],
  ];

  it.each(cases)('detects %s as %s', (contentType, kind, family, macroEnabled, template) => {
    expect(detectDocument(packageWithMain(contentType))).toEqual({
      kind,
      family,
      macroEnabled,
      template,
      mainPart: '/main/doc.xml',
      contentType,
    });
  });

  it('finds the main part through the strict relationship type', () => {
    const ct = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml';
    const bytes = zipOf({
      '[Content_Types].xml': contentTypes({ '/xl/workbook.xml': ct }),
      '_rels/.rels': rels([
        [
          'rId1',
          'http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument',
          'xl/workbook.xml',
        ],
      ]),
      'xl/workbook.xml': '<workbook/>',
    });
    expect(detectDocument(bytes).kind).toBe('xlsx');
  });

  it('rejects encrypted documents with a typed error', () => {
    const bytes = cfb('Root Entry', 'EncryptionInfo', 'EncryptedPackage', '\u0006DataSpaces');
    expect(sniffContainer(bytes)).toBe('cfb');
    expect(() => detectDocument(bytes)).toThrow(EncryptedDocumentError);
    expect(() => readDocx(bytes)).toThrow(OoxmlError);
    expect(() => readDocx(bytes)).toThrow(expect.objectContaining({ code: 'encrypted' }));
  });

  it.each([
    [['Root Entry', 'WordDocument', '1Table'], 'doc'],
    [['Root Entry', 'Workbook'], 'xls'],
    [['Root Entry', 'Book'], 'xls'],
    [['Root Entry', 'PowerPoint Document', 'Current User'], 'ppt'],
    [['Root Entry', 'Something'], 'unknown'],
  ] as const)('reports legacy binary %j as %s', (streams, format) => {
    let error: unknown;
    try {
      detectDocument(cfb(...streams));
    } catch (e) {
      error = e;
    }
    expect(error).toBeInstanceOf(LegacyFormatError);
    expect((error as LegacyFormatError).format).toBe(format);
    expect((error as LegacyFormatError).code).toBe('legacy-format');
    expect((error as Error).message).toMatch(/not supported yet/);
  });

  it('rejects files that are not packages at all', () => {
    expect(() => detectDocument(new TextEncoder().encode('%PDF-1.7 ...'))).toThrow(
      expect.objectContaining({ code: 'not-a-package' }),
    );
  });

  it('rejects packages without a main part or with an unknown content type', () => {
    const noMain = zipOf({ '[Content_Types].xml': contentTypes({}) });
    expect(() => detectDocument(noMain)).toThrow(
      expect.objectContaining({ code: 'invalid-package' }),
    );
    expect(() => detectDocument(packageWithMain('application/x-other+xml'))).toThrow(
      expect.objectContaining({ code: 'unsupported' }),
    );
  });

  it('checks the family when opening for a specific reader', () => {
    const docx = writeDocx({ blocks: [] });
    expect(openDocument(docx, 'wordprocessing').info.kind).toBe('docx');
    expect(() => openDocument(OpcPackage.open(docx), 'spreadsheet')).toThrow(
      expect.objectContaining({ code: 'wrong-format' }),
    );
  });
});
