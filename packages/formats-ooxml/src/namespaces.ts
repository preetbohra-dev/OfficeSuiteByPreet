/** OPC package namespaces. */
export const PKG_NS = {
  contentTypes: 'http://schemas.openxmlformats.org/package/2006/content-types',
  relationships: 'http://schemas.openxmlformats.org/package/2006/relationships',
  coreProperties: 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties',
  dc: 'http://purl.org/dc/elements/1.1/',
  dcterms: 'http://purl.org/dc/terms/',
  dcmitype: 'http://purl.org/dc/dcmitype/',
  xsi: 'http://www.w3.org/2001/XMLSchema-instance',
  markupCompatibility: 'http://schemas.openxmlformats.org/markup-compatibility/2006',
} as const;

/** Transitional namespaces (what Office writes by default). */
export const NS = {
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  x: 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
  p: 'http://schemas.openxmlformats.org/presentationml/2006/main',
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
  pic: 'http://schemas.openxmlformats.org/drawingml/2006/picture',
  extendedProperties: 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties',
  docPropsVTypes: 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes',
} as const;

/** Strict (ISO 29500 strict) equivalents. */
export const STRICT_NS = {
  r: 'http://purl.oclc.org/ooxml/officeDocument/relationships',
  w: 'http://purl.oclc.org/ooxml/wordprocessingml/main',
  x: 'http://purl.oclc.org/ooxml/spreadsheetml/main',
  p: 'http://purl.oclc.org/ooxml/presentationml/main',
  a: 'http://purl.oclc.org/ooxml/drawingml/main',
} as const;

/** Accept either transitional or strict namespaces when reading. */
export const ANY_NS = {
  r: [NS.r, STRICT_NS.r],
  w: [NS.w, STRICT_NS.w],
  x: [NS.x, STRICT_NS.x],
  p: [NS.p, STRICT_NS.p],
  a: [NS.a, STRICT_NS.a],
} as const;

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const R_STRICT = 'http://purl.oclc.org/ooxml/officeDocument/relationships/';

/** Relationship types used by the readers and writers. */
export const REL = {
  officeDocument: R + 'officeDocument',
  coreProperties:
    'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
  extendedProperties: R + 'extended-properties',
  styles: R + 'styles',
  theme: R + 'theme',
  worksheet: R + 'worksheet',
  sharedStrings: R + 'sharedStrings',
  sheetMetadata: R + 'sheetMetadata',
  slide: R + 'slide',
  slideLayout: R + 'slideLayout',
  slideMaster: R + 'slideMaster',
  hyperlink: R + 'hyperlink',
  numbering: R + 'numbering',
  header: R + 'header',
  footer: R + 'footer',
  comments: R + 'comments',
  footnotes: R + 'footnotes',
  settings: R + 'settings',
  image: R + 'image',
} as const;

/** True if `type` is the given transitional relationship type or its strict equivalent. */
export function isRelType(type: string, transitional: string): boolean {
  if (type === transitional) return true;
  if (transitional.startsWith(R)) return type === R_STRICT + transitional.slice(R.length);
  if (transitional === REL.coreProperties) {
    // Some older producers used the officeDocument namespace for core properties.
    return type === R + 'metadata/core-properties';
  }
  return false;
}

/** Content types of the parts written by this package. */
export const CT = {
  relationships: 'application/vnd.openxmlformats-package.relationships+xml',
  xml: 'application/xml',
  coreProperties: 'application/vnd.openxmlformats-package.core-properties+xml',
  extendedProperties: 'application/vnd.openxmlformats-officedocument.extended-properties+xml',
  theme: 'application/vnd.openxmlformats-officedocument.theme+xml',
  docxMain: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
  docxStyles: 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml',
  docxNumbering: 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml',
  docxHeader: 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml',
  docxFooter: 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml',
  docxComments: 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml',
  docxSettings: 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml',
  docxFootnotes: 'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml',
  xlsxMain: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
  xlsxWorksheet: 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
  xlsxSharedStrings:
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml',
  xlsxStyles: 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml',
  xlsxSheetMetadata:
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml',
  pptxMain: 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml',
  pptxSlide: 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml',
  pptxSlideLayout: 'application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml',
  pptxSlideMaster: 'application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml',
} as const;
