import type { GlyphRun } from './lines';

/** Output model. All coordinates are points from the page's top-left corner. */

export interface Rect {
  x: number;
  y: number;
  width: number;
  height: number;
}

export type Area = 'body' | 'header' | 'footer';

/** Locates a paragraph inside a table cell. */
export interface CellRef {
  row: number;
  col: number;
  /** Paragraph index within the cell. */
  para: number;
}

/**
 * Where layout resumes at the top of a page. Two layouts whose pages start
 * with equal tokens (and equal page number/section) lay out identically from
 * there on, which is what incremental relayout synchronises on.
 */
export interface BreakToken {
  /** Global block index (sections flattened in order). */
  block: number;
  /** Paragraph: first line index on the page. */
  line: number;
  /** Paragraph: text offset of that line. */
  offset: number;
  /** Table: first row on the page. */
  row: number;
  /** Table: per-cell line index when a row taller than a page is split. */
  cellLines?: number[];
  /** True after a natural (overflow) break, where space before is suppressed. */
  suppressSpaceBefore: boolean;
}

export interface LineFragment {
  kind: 'line';
  area: Area;
  /** Line box (indents applied). */
  x: number;
  y: number;
  width: number;
  height: number;
  /** Absolute baseline y. */
  baseline: number;
  /** Where content starts after alignment (caret x on an empty line). */
  textX: number;
  /** Glyph runs with absolute x. */
  runs: GlyphRun[];
  /** Source: global block index (or index into the header/footer block list). */
  block: number;
  cell?: CellRef;
  /** Line index within its paragraph. */
  line: number;
  /** Paragraph text offsets [start, end) on this line. */
  start: number;
  end: number;
  last: boolean;
}

export interface CellFragment {
  kind: 'cell';
  area: Area;
  x: number;
  y: number;
  width: number;
  height: number;
  block: number;
  row: number;
  col: number;
}

export interface ImageFragment {
  kind: 'image';
  area: Area;
  x: number;
  y: number;
  width: number;
  height: number;
  block: number;
  cell?: CellRef;
  /** Offset of the image atom in its paragraph. */
  offset: number;
  imageId?: string;
}

export type Fragment = LineFragment | CellFragment | ImageFragment;

export interface Page {
  index: number;
  /** Displayed page number. */
  number: number;
  /** Section whose page setup and header/footer this page uses. */
  section: number;
  width: number;
  height: number;
  /** Body area after headers/footers pushed the margins. */
  body: Rect;
  header: Fragment[];
  footer: Fragment[];
  /** Body fragments in reading order. */
  fragments: Fragment[];
  start: BreakToken;
}

export interface Layout {
  pages: Page[];
}

export interface RelayoutResult {
  layout: Layout;
  /** Indices (in the new layout) of pages that differ from the previous layout. */
  changedPages: number[];
  /** First page that was laid out again. */
  firstRelaidPage: number;
  /** Number of trailing pages taken over from the previous layout. */
  reusedPages: number;
}
