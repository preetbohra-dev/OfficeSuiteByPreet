import type { FontSpec } from './measure';
import type {
  Block,
  ColumnBreak,
  FieldInline,
  ImageInline,
  Inline,
  PageBreak,
  Paragraph,
  ParagraphStyle,
  Table,
  TableCell,
  TableRow,
  TextRun,
} from './model';

/** Small constructors for building layout input by hand (tests, fixtures). */

export const text = (value: string, font?: Partial<FontSpec>): TextRun =>
  font ? { type: 'text', text: value, font } : { type: 'text', text: value };

export const image = (width: number, height: number, id?: string): ImageInline =>
  id === undefined ? { type: 'image', width, height } : { type: 'image', width, height, id };

export const field = (name: FieldInline['field'], font?: Partial<FontSpec>): FieldInline =>
  font ? { type: 'field', field: name, font } : { type: 'field', field: name };

export function paragraph(
  content: string | Inline | Inline[],
  style?: Partial<ParagraphStyle>,
  font?: Partial<FontSpec>,
): Paragraph {
  const inlines =
    typeof content === 'string'
      ? content
        ? [text(content)]
        : []
      : Array.isArray(content)
        ? content
        : [content];
  const p: Paragraph = { type: 'paragraph', content: inlines };
  if (style) p.style = style;
  if (font) p.font = font;
  return p;
}

export const pageBreak = (): PageBreak => ({ type: 'pageBreak' });
export const columnBreak = (): ColumnBreak => ({ type: 'columnBreak' });

export const cell = (content: string | Paragraph[], colSpan?: number): TableCell => {
  const c: TableCell = { blocks: typeof content === 'string' ? [paragraph(content)] : content };
  if (colSpan) c.colSpan = colSpan;
  return c;
};

export const row = (
  cells: (string | TableCell)[],
  options?: Omit<TableRow, 'cells'>,
): TableRow => ({
  ...options,
  cells: cells.map((c) => (typeof c === 'string' ? cell(c) : c)),
});

export const table = (columns: number[], rows: TableRow[]): Table => ({
  type: 'table',
  columns,
  rows,
});

export const isParagraph = (block: Block | undefined): block is Paragraph =>
  block?.type === 'paragraph';
