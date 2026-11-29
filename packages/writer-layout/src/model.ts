import type { FontSpec } from './measure';
import { PAGE_SIZES, inchToPt } from './units';

/**
 * Input model. All lengths are points. The Writer adapts its ProseMirror
 * document into this shape; the engine never sees ProseMirror.
 *
 * Text offsets inside a paragraph count UTF-16 code units of text runs; every
 * atom (image, field) counts as one unit.
 */
export interface LayoutDocument {
  sections: Section[];
  /** Base font that run and paragraph fonts override. */
  defaultFont?: Partial<FontSpec>;
  /** Default tab stop interval. Word's default is 0.5 inch. */
  defaultTabStop?: number;
}

export interface Margins {
  top: number;
  right: number;
  bottom: number;
  left: number;
}

export interface PageSetup {
  width: number;
  height: number;
  /** Landscape swaps width and height when width < height. */
  orientation: 'portrait' | 'landscape';
  margins: Margins;
  /** Distance from the top edge to the top of the header. */
  headerDistance: number;
  /** Distance from the bottom edge to the bottom of the footer. */
  footerDistance: number;
}

export interface Columns {
  count: number;
  /** Space between columns. */
  gap?: number;
}

export type SectionStart = 'nextPage' | 'continuous' | 'evenPage' | 'oddPage';

export interface Section {
  page?: Partial<Omit<PageSetup, 'margins'>> & { margins?: Partial<Margins> };
  columns?: Columns;
  /** How this section begins relative to the previous one. Ignored for the first. */
  start?: SectionStart;
  /** Restart page numbering at this value on the section's first page. */
  pageNumberStart?: number;
  header?: Block[];
  footer?: Block[];
  /** When set, used instead of header/footer on the section's first page. */
  firstPageHeader?: Block[];
  firstPageFooter?: Block[];
  blocks: Block[];
}

export type Block = Paragraph | Table | PageBreak | ColumnBreak;

export interface PageBreak {
  type: 'pageBreak';
}

export interface ColumnBreak {
  type: 'columnBreak';
}

export type Alignment = 'left' | 'center' | 'right' | 'justify';

/**
 * Line spacing. Single, 1.5 and double are `multiple` with 1, 1.5 and 2.
 * `exact` and `atLeast` values are in points.
 */
export type LineSpacing =
  | { rule: 'multiple'; value: number }
  | { rule: 'exact'; value: number }
  | { rule: 'atLeast'; value: number };

export const SINGLE: LineSpacing = { rule: 'multiple', value: 1 };
export const ONE_AND_HALF: LineSpacing = { rule: 'multiple', value: 1.5 };
export const DOUBLE: LineSpacing = { rule: 'multiple', value: 2 };

export interface ParagraphStyle {
  align: Alignment;
  indentLeft: number;
  indentRight: number;
  /** Extra indent of the first line. */
  firstLine: number;
  /** Hanging indent: the first line starts this far left of `indentLeft`. */
  hanging: number;
  spaceBefore: number;
  spaceAfter: number;
  lineSpacing: LineSpacing;
  keepWithNext: boolean;
  keepLinesTogether: boolean;
  /** Widow/orphan control: never leave a single line of the paragraph alone. */
  widowControl: boolean;
  pageBreakBefore: boolean;
  /** Custom left tab stops, measured from the column's left edge. */
  tabStops: number[];
}

export const DEFAULT_PARAGRAPH_STYLE: ParagraphStyle = {
  align: 'left',
  indentLeft: 0,
  indentRight: 0,
  firstLine: 0,
  hanging: 0,
  spaceBefore: 0,
  spaceAfter: 0,
  lineSpacing: SINGLE,
  keepWithNext: false,
  keepLinesTogether: false,
  widowControl: true,
  pageBreakBefore: false,
  tabStops: [],
};

export interface Paragraph {
  type: 'paragraph';
  content: Inline[];
  style?: Partial<ParagraphStyle>;
  /** Paragraph-level font (also the paragraph mark's font for empty paragraphs). */
  font?: Partial<FontSpec>;
  /** Footnotes referenced from this paragraph, kept on the page of their reference. */
  footnotes?: Footnote[];
}

/** A footnote: its reference's offset in the paragraph, and its text. */
export interface Footnote {
  offset: number;
  content: Paragraph[];
}

export type Inline = TextRun | ImageInline | FieldInline;

/** Text; `\n` is a manual line break and `\t` a tab. */
export interface TextRun {
  type: 'text';
  text: string;
  font?: Partial<FontSpec>;
}

/** An inline image box sitting on the baseline. */
export interface ImageInline {
  type: 'image';
  width: number;
  height: number;
  id?: string;
}

/** A field token resolved at layout time. */
export interface FieldInline {
  type: 'field';
  field: 'page' | 'numPages';
  font?: Partial<FontSpec>;
}

export interface Table {
  type: 'table';
  /** Fixed column widths. */
  columns: number[];
  rows: TableRow[];
  /** Offset of the table from the column's left edge. */
  indent?: number;
  /** Cell padding. Word's default is 0.075 inch left/right, 0 top/bottom. */
  cellMargins?: Partial<Margins>;
}

export interface TableRow {
  cells: TableCell[];
  /** Leading header rows repeat at the top of each page/column the table continues on. */
  header?: boolean;
  height?: number;
  heightRule?: 'atLeast' | 'exact';
}

export interface TableCell {
  blocks: Paragraph[];
  colSpan?: number;
}

export interface ResolvedPageSetup extends PageSetup {
  contentWidth: number;
}

export function resolvePageSetup(section: Section): ResolvedPageSetup {
  const p = section.page ?? {};
  let width = p.width ?? PAGE_SIZES.letter.width;
  let height = p.height ?? PAGE_SIZES.letter.height;
  const orientation = p.orientation ?? (width > height ? 'landscape' : 'portrait');
  if ((orientation === 'landscape') !== width > height) [width, height] = [height, width];
  const inch = inchToPt(1);
  const margins: Margins = {
    top: p.margins?.top ?? inch,
    right: p.margins?.right ?? inch,
    bottom: p.margins?.bottom ?? inch,
    left: p.margins?.left ?? inch,
  };
  return {
    width,
    height,
    orientation,
    margins,
    headerDistance: p.headerDistance ?? inch / 2,
    footerDistance: p.footerDistance ?? inch / 2,
    contentWidth: Math.max(1, width - margins.left - margins.right),
  };
}

export function resolveParagraphStyle(style: Partial<ParagraphStyle> | undefined): ParagraphStyle {
  return style ? { ...DEFAULT_PARAGRAPH_STYLE, ...style } : DEFAULT_PARAGRAPH_STYLE;
}
