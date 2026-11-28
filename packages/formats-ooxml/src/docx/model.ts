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
}

export type RunContent =
  | { type: 'text'; text: string }
  | { type: 'tab' }
  | { type: 'break'; kind: 'line' | 'page' | 'column' };

export interface DocxRun {
  properties: RunProperties;
  content: RunContent[];
}

export interface DocxParagraph {
  type: 'paragraph';
  styleId?: string;
  /** 1-based heading level, from the paragraph style or outline level. */
  headingLevel?: number;
  runs: DocxRun[];
}

export interface DocxTableCell {
  blocks: DocxBlock[];
  gridSpan?: number;
  vMerge?: 'restart' | 'continue';
}

export interface DocxTableRow {
  cells: DocxTableCell[];
}

export interface DocxTable {
  type: 'table';
  rows: DocxTableRow[];
}

export type DocxBlock = DocxParagraph | DocxTable;

export interface DocxDocument {
  blocks: DocxBlock[];
  coreProperties: CoreProperties;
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
    else out += c.kind === 'page' ? '\f' : '\n';
  }
  return out;
}

/** Plain text of a paragraph. */
export function paragraphText(p: DocxParagraph): string {
  return p.runs.map(runText).join('');
}
