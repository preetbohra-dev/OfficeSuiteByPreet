import type { DocxComment } from './comments';
import type { DocxFootnote } from './footnotes';
import type { DocxHeaderFooter } from './header-footer';
import type { CoreProperties } from '../core-properties';

/** Direct run formatting. Unset means "inherit from the style". */
export interface RunProperties {
  bold?: boolean;
  italic?: boolean;
  /** ST_Underline value such as `single`, `double` or `none`. */
  underline?: string;
  /** Size in points. */
  fontSize?: number;
  font?: string;
  /** Hex RGB such as `FF0000`, or `auto`. */
  color?: string;
  strike?: boolean;
  vertAlign?: 'superscript' | 'subscript';
  /** ST_HighlightColor name such as `yellow` or `darkBlue`. */
  highlight?: string;
  /** Run shading fill as hex RGB (how arbitrary highlight colours are stored). */
  shading?: string;
}

/** An inline picture (`w:drawing/wp:inline`). Sizes are EMUs. */
export interface DocxImage {
  data: Uint8Array;
  /** MIME type, e.g. `image/png`. */
  contentType: string;
  width: number;
  height: number;
  /** Alt text (`wp:docPr/@descr`). */
  description?: string;
}

export type RunContent =
  | { type: 'text'; text: string }
  | { type: 'tab' }
  | { type: 'break'; kind: 'line' | 'page' | 'column' }
  | { type: 'image'; image: DocxImage }
  /** A footnote reference (`w:footnoteReference`); the note is in `DocxDocument.footnotes`. */
  | { type: 'footnote'; id: number }
  /** A mail merge field (`MERGEFIELD name`), filled from a data source when merging. */
  | { type: 'mergeField'; name: string };

export interface DocxRun {
  properties: RunProperties;
  content: RunContent[];
  /** Hyperlink target: an external URL, or `#bookmark` for an internal anchor. */
  link?: string;
  /** Ids of the comments whose range covers this run. */
  comments?: number[];
  /** A tracked insertion (`w:ins`) or deletion (`w:del`) this run belongs to. */
  revision?: DocxRevision;
}

export interface DocxRevision {
  kind: 'insert' | 'delete';
  author: string;
  /** ISO 8601 date-time. */
  date?: string;
}

/**
 * Line spacing: `auto` is a multiple of single spacing (1, 1.15, 2…); `exact` and `atLeast`
 * are points.
 */
export interface DocxLineSpacing {
  rule: 'auto' | 'exact' | 'atLeast';
  value: number;
}

/** Direct paragraph formatting. Lengths are points. */
export interface ParagraphProperties {
  align?: 'left' | 'center' | 'right' | 'justify';
  indentLeft?: number;
  indentRight?: number;
  firstLine?: number;
  hanging?: number;
  spaceBefore?: number;
  spaceAfter?: number;
  lineSpacing?: DocxLineSpacing;
  keepNext?: boolean;
  keepLines?: boolean;
  pageBreakBefore?: boolean;
  /** Custom tab stops; `pos` is in points from the left indent's origin. */
  tabs?: DocxTabStop[];
}

export interface DocxTabStop {
  pos: number;
  align: 'left' | 'center' | 'right';
  leader?: 'dot';
}

/**
 * List membership (`w:numPr`), resolved against numbering.xml. `format` is the level's
 * ST_NumberFormat (`bullet`, `decimal`, `lowerLetter`…) and `start` its start value.
 */
export interface DocxNumbering {
  numId: number;
  level: number;
  format?: string;
  start?: number;
  /** The list is already defined in the package being patched; no definition is written. */
  existing?: boolean;
}

export interface DocxParagraph {
  type: 'paragraph';
  /**
   * Index in `w:body`'s children of the element this was read from: the `w:p` itself, or the
   * content control (`w:sdt`/`w:customXml`) around it, whose blocks all share its index.
   */
  source?: number;
  styleId?: string;
  /** 1-based heading level, from the paragraph style or outline level. */
  headingLevel?: number;
  properties?: ParagraphProperties;
  numbering?: DocxNumbering;
  runs: DocxRun[];
  /** Body blocks only: comments with a range marker or reference in, or a range across, this block. */
  commentIds?: number[];
}

export interface DocxTableCell {
  blocks: DocxBlock[];
  gridSpan?: number;
  vMerge?: 'restart' | 'continue';
}

export interface DocxTableRow {
  cells: DocxTableCell[];
  /** Repeats as a header row on each page (`w:tblHeader`). */
  header?: boolean;
}

export interface DocxTable {
  type: 'table';
  /** Index in `w:body`'s children of the `w:tbl` (or the content control around it). */
  source?: number;
  rows: DocxTableRow[];
  /**
   * Grid column widths in points. Omitted when the grid is the writer's default (equal columns
   * across a Letter page's text width).
   */
  columnWidths?: number[];
  /** As on a paragraph. */
  commentIds?: number[];
}

export type DocxBlock = DocxParagraph | DocxTable;

/** An unchanged body child, written back exactly as it was read (see `patchDocx`). */
export interface DocxRawBlock {
  type: 'raw';
  /** The `source` of the block being kept. */
  source: number;
}

export type DocxPatchBlock = DocxBlock | DocxRawBlock;

/** Page setup of the (last) section, in points. */
export interface DocxSection {
  pageWidth: number;
  pageHeight: number;
  orientation?: 'portrait' | 'landscape';
  margins: { top: number; right: number; bottom: number; left: number };
  headerDistance?: number;
  footerDistance?: number;
}

export interface DocxDocument {
  blocks: DocxBlock[];
  coreProperties: CoreProperties;
  /** The body's final `w:sectPr`, when present. */
  section?: DocxSection;
  /** The final section's default header and footer. */
  header?: DocxHeaderFooter;
  footer?: DocxHeaderFooter;
  comments?: DocxComment[];
  footnotes?: DocxFootnote[];
  /** Track Changes is on (`w:trackRevisions` in settings). */
  trackRevisions?: boolean;
}

/** Builds a run from plain text; `\t` becomes a tab, `\n` a line break and `\f` a page break. */
export function textRun(text: string, properties: RunProperties = {}): DocxRun {
  const content: RunContent[] = [];
  for (const piece of text.split(/([\t\n\f])/)) {
    if (piece === '\t') content.push({ type: 'tab' });
    else if (piece === '\n') content.push({ type: 'break', kind: 'line' });
    else if (piece === '\f') content.push({ type: 'break', kind: 'page' });
    else if (piece) content.push({ type: 'text', text: piece });
  }
  return { properties, content };
}

/** Builds a paragraph from runs or plain text. */
export function paragraph(
  runs: DocxRun[] | string,
  options: { styleId?: string; headingLevel?: number } = {},
): DocxParagraph {
  return { type: 'paragraph', ...options, runs: typeof runs === 'string' ? [textRun(runs)] : runs };
}

/** Plain text of a run, using `\t`, `\n` (line/column break) and `\f` (page break). */
export function runText(run: DocxRun): string {
  let out = '';
  for (const c of run.content) {
    if (c.type === 'text') out += c.text;
    else if (c.type === 'tab') out += '\t';
    else if (c.type === 'image') out += '￼';
    else if (c.type === 'footnote') continue;
    else if (c.type === 'mergeField') out += `«${c.name}»`;
    else out += c.kind === 'page' ? '\f' : '\n';
  }
  return out;
}

/** Plain text of a paragraph. */
export function paragraphText(p: DocxParagraph): string {
  return p.runs.map(runText).join('');
}
