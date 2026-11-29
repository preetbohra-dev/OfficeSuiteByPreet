import type { CoreProperties } from '@workdeck/formats-ooxml';
import type { Node } from 'prosemirror-model';
import { schema } from '../schema';
import { withChangesAccepted } from '../track';
import { readOdt, writeOdt } from '@workdeck/formats-odf';
import { docToDocx, docToDocxInput, docxModelToDoc, docxToDoc, type DocxOriginal } from './docx';
import { readRtf } from './rtf';
import { docToMarkdown, markdownToDoc } from './markdown';
import { docToText, textToDoc } from './text';

export type SaveFormat = 'docx' | 'odt' | 'txt' | 'md';

export const SAVE_FORMATS: { format: SaveFormat; label: string }[] = [
  { format: 'docx', label: 'Word Document (*.docx)' },
  { format: 'odt', label: 'OpenDocument Text (*.odt)' },
  { format: 'txt', label: 'Plain Text (*.txt)' },
  { format: 'md', label: 'Markdown (*.md)' },
];

export function extensionOf(name: string): string {
  const dot = name.lastIndexOf('.');
  return dot < 0 ? '' : name.slice(dot + 1).toLowerCase();
}

/** The format a file saves back to; anything Writer cannot write saves as docx. */
export function saveFormatFor(name: string | undefined): SaveFormat {
  const ext = name ? extensionOf(name) : '';
  if (ext === 'txt' || ext === 'text') return 'txt';
  if (ext === 'md' || ext === 'markdown') return 'md';
  if (ext === 'odt') return 'odt';
  return 'docx';
}

export interface Loaded {
  doc: Node;
  coreProperties: CoreProperties;
  /** The .docx it was opened from; saving as docx builds on it. */
  original?: DocxOriginal;
}

const decoder = new TextDecoder();
const encoder = new TextEncoder();

/** Opens file bytes by extension. Empty data is a new document. */
export function loadDocument(name: string, data: Uint8Array | undefined): Loaded {
  if (!data || data.byteLength === 0) {
    return {
      doc: schema.topNodeType.create(null, schema.nodes.paragraph!.create()),
      coreProperties: {},
    };
  }
  const ext = extensionOf(name);
  if (ext === 'txt' || ext === 'text')
    return { doc: textToDoc(decoder.decode(data)), coreProperties: {} };
  if (ext === 'md' || ext === 'markdown') {
    return { doc: markdownToDoc(decoder.decode(data)), coreProperties: {} };
  }
  if (ext === 'odt') return docxModelToDoc(readOdt(data));
  if (ext === 'rtf') return docxModelToDoc(readRtf(new TextDecoder('windows-1252').decode(data)));
  return docxToDoc(data);
}

export function serializeDocument(
  doc: Node,
  format: SaveFormat,
  coreProperties: CoreProperties,
  original?: DocxOriginal,
): Uint8Array {
  // Only .docx can hold tracked changes; other formats get the text as it would read accepted.
  if (format === 'txt') return encoder.encode(docToText(withChangesAccepted(doc)));
  if (format === 'md') return encoder.encode(docToMarkdown(withChangesAccepted(doc)));
  if (format === 'odt') return writeOdt(docToDocxInput(doc, coreProperties));
  return docToDocx(doc, coreProperties, original);
}
