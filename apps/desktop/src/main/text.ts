import { readOdp, readOds, readOdt } from '@workdeck/formats-odf';
import {
  readDocx,
  readPptx,
  readXlsx,
  runText,
  type DocxBlock,
  type XlsxWorkbook,
} from '@workdeck/formats-ooxml';
import { extensionOf } from '../shared/documents';

function blocksText(blocks: DocxBlock[]): string {
  return blocks
    .map((b) =>
      b.type === 'table'
        ? b.rows.map((r) => r.cells.map((c) => blocksText(c.blocks)).join('\t')).join('\n')
        : b.runs.map(runText).join(''),
    )
    .join('\n');
}

function workbookText(book: XlsxWorkbook): string {
  return book.sheets
    .map((s) =>
      [
        s.name,
        ...s.cells.map((c) =>
          c.value === null || typeof c.value === 'object' ? '' : String(c.value),
        ),
      ].join('\n'),
    )
    .join('\n');
}

/**
 * The searchable text of a document by its extension; undefined for formats not searched.
 * shortcut: PDF and RTF contents are not searched yet (their readers live in the renderer).
 */
export function documentText(path: string, data: Uint8Array): string | undefined {
  switch (extensionOf(path)) {
    case 'docx':
      return blocksText(readDocx(data).blocks);
    case 'odt':
      return blocksText(readOdt(data).blocks);
    case 'xlsx':
      return workbookText(readXlsx(data));
    case 'ods':
      return workbookText(readOds(data));
    case 'pptx':
      return readPptx(data)
        .slides.map((s) => s.shapes.map((sh) => sh.text).join('\n'))
        .join('\n');
    case 'odp':
      return readOdp(data)
        .slides.map((s) =>
          s.drawings
            .flatMap((d) => (d.kind === 'sp' ? (d.text?.paragraphs ?? []) : []))
            .map((p) => p.runs.map((r) => r.text).join(''))
            .join('\n'),
        )
        .join('\n');
    case 'txt':
    case 'md':
    case 'csv':
    case 'tsv':
      return new TextDecoder().decode(data);
    default:
      return undefined;
  }
}
