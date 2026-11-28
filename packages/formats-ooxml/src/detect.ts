import { OoxmlError } from './errors';
import { REL } from './namespaces';
import { OpcPackage } from './opc';

export type DocumentFamily = 'wordprocessing' | 'spreadsheet' | 'presentation';

/** File-extension style kind of an OOXML document. */
export type DocumentKind =
  | 'docx'
  | 'docm'
  | 'dotx'
  | 'dotm'
  | 'xlsx'
  | 'xlsm'
  | 'xltx'
  | 'xltm'
  | 'xlam'
  | 'xlsb'
  | 'pptx'
  | 'pptm'
  | 'potx'
  | 'potm'
  | 'ppsx'
  | 'ppsm';

export interface DocumentInfo {
  family: DocumentFamily;
  kind: DocumentKind;
  macroEnabled: boolean;
  template: boolean;
  /** Absolute name of the main part, e.g. `/word/document.xml`. */
  mainPart: string;
  contentType: string;
}

const OXML = 'application/vnd.openxmlformats-officedocument.';
const KINDS: Record<string, [DocumentKind, DocumentFamily, boolean, boolean]> = {
  [OXML + 'wordprocessingml.document.main+xml']: ['docx', 'wordprocessing', false, false],
  'application/vnd.ms-word.document.macroEnabled.main+xml': ['docm', 'wordprocessing', true, false],
  [OXML + 'wordprocessingml.template.main+xml']: ['dotx', 'wordprocessing', false, true],
  'application/vnd.ms-word.template.macroEnabledTemplate.main+xml': [
    'dotm',
    'wordprocessing',
    true,
    true,
  ],
  [OXML + 'spreadsheetml.sheet.main+xml']: ['xlsx', 'spreadsheet', false, false],
  'application/vnd.ms-excel.sheet.macroEnabled.main+xml': ['xlsm', 'spreadsheet', true, false],
  [OXML + 'spreadsheetml.template.main+xml']: ['xltx', 'spreadsheet', false, true],
  'application/vnd.ms-excel.template.macroEnabled.main+xml': ['xltm', 'spreadsheet', true, true],
  'application/vnd.ms-excel.addin.macroEnabled.main+xml': ['xlam', 'spreadsheet', true, false],
  'application/vnd.ms-excel.sheet.binary.macroEnabled.main': ['xlsb', 'spreadsheet', true, false],
  [OXML + 'presentationml.presentation.main+xml']: ['pptx', 'presentation', false, false],
  'application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml': [
    'pptm',
    'presentation',
    true,
    false,
  ],
  [OXML + 'presentationml.template.main+xml']: ['potx', 'presentation', false, true],
  'application/vnd.ms-powerpoint.template.macroEnabled.main+xml': [
    'potm',
    'presentation',
    true,
    true,
  ],
  [OXML + 'presentationml.slideshow.main+xml']: ['ppsx', 'presentation', false, false],
  'application/vnd.ms-powerpoint.slideshow.macroEnabled.main+xml': [
    'ppsm',
    'presentation',
    true,
    false,
  ],
};

/**
 * Identifies an OOXML document from its main part's content type. Accepts bytes (encrypted and
 * legacy binary files throw typed errors) or an already opened package.
 */
export function detectDocument(input: Uint8Array | OpcPackage): DocumentInfo {
  const pkg = input instanceof OpcPackage ? input : OpcPackage.open(input);
  const mainPart = pkg.findRelatedPart('/', REL.officeDocument);
  if (!mainPart || !pkg.hasPart(mainPart)) {
    throw new OoxmlError('invalid-package', 'Package has no main document part.');
  }
  const contentType = pkg.getContentType(mainPart) ?? '';
  const known = KINDS[contentType];
  if (!known) {
    throw new OoxmlError('unsupported', `Unknown main document content type "${contentType}".`);
  }
  const [kind, family, macroEnabled, template] = known;
  return { family, kind, macroEnabled, template, mainPart, contentType };
}

/** Opens a package and checks it is of the expected family. */
export function openDocument(
  input: Uint8Array | OpcPackage,
  family: DocumentFamily,
): { pkg: OpcPackage; info: DocumentInfo } {
  const pkg = input instanceof OpcPackage ? input : OpcPackage.open(input);
  const info = detectDocument(pkg);
  if (info.family !== family) {
    throw new OoxmlError('wrong-format', `Expected a ${family} document but found ${info.kind}.`);
  }
  if (info.kind === 'xlsb') {
    throw new OoxmlError('unsupported', 'Binary workbooks (.xlsb) are not supported yet.');
  }
  return { pkg, info };
}
