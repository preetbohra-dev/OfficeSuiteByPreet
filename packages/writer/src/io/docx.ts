import {
  HIGHLIGHT_COLORS,
  highlightName,
  readDocx,
  patchDocx,
  writeDocx,
  type CoreProperties,
  type DocxBlock,
  type DocxDocument,
  type DocxFootnote,
  type DocxPatchBlock,
  type DocxParagraph,
  type DocxRevision,
  type DocxRun,
  type DocxSection,
  type DocxTable,
  type DocxTableCell,
  type DocxWriteInput,
  type DocxTableRow,
  type ParagraphProperties,
  type RunContent,
  type RunProperties,
} from '@workdeck/formats-ooxml';
import type { Mark, Node } from 'prosemirror-model';
import { TableMap } from 'prosemirror-tables';
import { isKnownStyle } from '../styles';
import {
  schema,
  type Comment,
  type HeaderFooter,
  type PageAttrs,
  type ParagraphAttrs,
} from '../schema';
import { bytesToDataUrl, dataUrlToBytes } from './dataurl';

/** ProseMirror JSON, the intermediate shape for building documents. */
export interface NodeJSON {
  type: string;
  attrs?: Record<string, unknown>;
  content?: NodeJSON[];
  marks?: { type: string; attrs?: Record<string, unknown> }[];
  text?: string;
}

const EMU_PER_PT = 12700;
const PX_PER_PT = 4 / 3;
const ORDERED_FORMATS = ['decimal', 'lowerLetter', 'lowerRoman'];

/** The opened .docx, kept so saving can write unchanged blocks and unknown parts back as-is. */
export interface DocxOriginal {
  bytes: Uint8Array;
  /**
   * Content of each imported paragraph/table at load time, by body index. Blocks from one
   * content control share an index, so each entry lists them in document order.
   */
  fingerprints: Map<number, string[]>;
  /** The header and footer as loaded (JSON), so an unedited one is left exactly as it was. */
  header: string;
  footer: string;
  /** Body indexes of the blocks each comment's markers or range were in. */
  commentSources: Map<number, number[]>;
}

export interface LoadedDocument {
  doc: Node;
  coreProperties: CoreProperties;
  original?: DocxOriginal;
}

/** Fingerprints of the nodes that came from each body index, in document order. */
function fingerprintsBySource(doc: Node): Map<number, string[]> {
  const out = new Map<number, string[]>();
  doc.descendants((node) => {
    const src = node.attrs.src;
    if (typeof src === 'number') {
      const list = out.get(src);
      if (list) list.push(fingerprint(node));
      else out.set(src, [fingerprint(node)]);
    }
    return node.type.name !== 'table';
  });
  return out;
}

/** A node's content and attributes, ignoring where it came from. */
function fingerprint(node: Node): string {
  return JSON.stringify(node.toJSON(), (key, value: unknown) =>
    key === 'src' ? undefined : value,
  );
}

// ---------------------------------------------------------------------------------------------
// docx → ProseMirror
// ---------------------------------------------------------------------------------------------

function marksFor(run: DocxRun): NodeJSON['marks'] {
  const { properties: props, link } = run;
  const marks: NonNullable<NodeJSON['marks']> = [];
  for (const id of run.comments ?? []) marks.push({ type: 'comment', attrs: { id } });
  if (run.revision) {
    const { kind, author, date } = run.revision;
    marks.push({
      type: kind === 'insert' ? 'insertion' : 'deletion',
      attrs: { author, date: date ?? null },
    });
  }
  if (link !== undefined) marks.push({ type: 'link', attrs: { href: link } });
  if (props.bold) marks.push({ type: 'bold' });
  if (props.italic) marks.push({ type: 'italic' });
  if (props.underline && props.underline !== 'none') {
    marks.push({ type: 'underline', attrs: { style: props.underline } });
  }
  if (props.strike) marks.push({ type: 'strike' });
  if (props.vertAlign) marks.push({ type: props.vertAlign });
  if (props.font) marks.push({ type: 'font_family', attrs: { family: props.font } });
  if (props.fontSize) marks.push({ type: 'font_size', attrs: { size: props.fontSize } });
  if (props.color && /^[0-9a-f]{6}$/i.test(props.color)) {
    marks.push({ type: 'text_color', attrs: { color: `#${props.color.toUpperCase()}` } });
  }
  const highlight = props.highlight ? HIGHLIGHT_COLORS[props.highlight] : props.shading;
  if (highlight) marks.push({ type: 'highlight', attrs: { color: `#${highlight}` } });
  return marks;
}

/** Sorts marks into schema rank so JSON compares equal to what ProseMirror produces. */
function sortMarks(marks: NonNullable<NodeJSON['marks']>): NodeJSON['marks'] {
  let set: readonly Mark[] = [];
  for (const m of marks) set = schema.mark(m.type, m.attrs).addToSet(set);
  return set.map((m) => m.toJSON() as { type: string; attrs?: Record<string, unknown> });
}

/** Splits a paragraph's runs into inline content, cut at page breaks. */
/** Footnote text by id, while converting one document. */
type Notes = Map<number, string>;

function inlineSegments(runs: DocxRun[], notes: Notes): NodeJSON[][] {
  const segments: NodeJSON[][] = [[]];
  const push = (node: NodeJSON) => {
    const current = segments.at(-1)!;
    const last = current.at(-1);
    if (
      node.type === 'text' &&
      last?.type === 'text' &&
      JSON.stringify(last.marks) === JSON.stringify(node.marks)
    ) {
      last.text += node.text!;
    } else current.push(node);
  };
  for (const run of runs) {
    const rawMarks = marksFor(run) ?? [];
    const marks = rawMarks.length ? sortMarks(rawMarks) : undefined;
    const withMarks = (node: NodeJSON): NodeJSON => (marks ? { ...node, marks } : node);
    for (const c of run.content as RunContent[]) {
      if (c.type === 'text') {
        if (c.text) push(withMarks({ type: 'text', text: c.text }));
      } else if (c.type === 'tab') push(withMarks({ type: 'text', text: '\t' }));
      else if (c.type === 'footnote') {
        push({ type: 'footnote', attrs: { id: c.id, text: notes.get(c.id) ?? '' } });
      } else if (c.type === 'mergeField') {
        push(withMarks({ type: 'merge_field', attrs: { name: c.name } }));
      } else if (c.type === 'image') {
        push({
          type: 'image',
          attrs: {
            src: bytesToDataUrl(c.image.data, c.image.contentType),
            width: c.image.width / EMU_PER_PT,
            height: c.image.height / EMU_PER_PT,
            alt: c.image.description ?? '',
          },
        });
      } else if (c.kind === 'page') segments.push([]);
      else push({ type: 'hard_break' });
    }
  }
  return segments;
}

function paragraphAttrs(p: DocxParagraph, inList: boolean): Partial<ParagraphAttrs> {
  const attrs: Partial<ParagraphAttrs> = {};
  let style = p.styleId ?? 'Normal';
  if (!isKnownStyle(style)) {
    if (p.headingLevel !== undefined && p.headingLevel <= 3) style = `Heading${p.headingLevel}`;
    else if (inList && style === 'ListParagraph') style = 'Normal';
  }
  if (style !== 'Normal') attrs.style = style;
  const props: ParagraphProperties = p.properties ?? {};
  if (props.align) attrs.align = props.align;
  // List indentation comes from the list nesting, not from direct indents.
  if (!inList) {
    if (props.indentLeft !== undefined) attrs.indentLeft = props.indentLeft;
    if (props.firstLine) attrs.firstLine = props.firstLine;
    else if (props.hanging) attrs.firstLine = -props.hanging;
  }
  if (props.indentRight !== undefined) attrs.indentRight = props.indentRight;
  if (props.spaceBefore !== undefined) attrs.spaceBefore = props.spaceBefore;
  if (props.spaceAfter !== undefined) attrs.spaceAfter = props.spaceAfter;
  if (props.lineSpacing?.rule === 'auto') attrs.lineSpacing = props.lineSpacing.value;
  return attrs;
}

function paragraphNodes(p: DocxParagraph, inList: boolean, notes: Notes): NodeJSON[] {
  const attrs: Record<string, unknown> = paragraphAttrs(p, inList);
  // Every piece of a paragraph split at page breaks shares its source, so an untouched
  // paragraph is still written back whole.
  if (p.source !== undefined) attrs.src = p.source;
  const pageBreak = (): NodeJSON =>
    p.source === undefined
      ? { type: 'page_break' }
      : { type: 'page_break', attrs: { src: p.source } };
  const para = (content: NodeJSON[]): NodeJSON => {
    const node: NodeJSON = { type: 'paragraph' };
    if (Object.keys(attrs).length) node.attrs = { ...attrs };
    if (content.length) node.content = content;
    return node;
  };
  const segments = inlineSegments(p.runs, notes);
  if (segments.length === 1) return [para(segments[0]!)];
  const out: NodeJSON[] = [];
  const allEmpty = segments.every((s) => s.length === 0);
  segments.forEach((segment, i) => {
    if (i > 0) out.push(pageBreak());
    if (!allEmpty) out.push(para(segment));
  });
  return out;
}

interface OpenList {
  level: number;
  numId: number;
  node: NodeJSON;
}

function listKind(format: string | undefined): 'bullet_list' | 'ordered_list' {
  return format === undefined || format === 'bullet' || format === 'none'
    ? 'bullet_list'
    : 'ordered_list';
}

function tableNode(t: DocxTable, notes: Notes): NodeJSON {
  // Column positions of each cell, so vertical merges can find the cell they continue.
  const grid: (NodeJSON | undefined)[][] = [];
  const rows: NodeJSON[] = [];
  const widths = t.columnWidths?.map((w) => Math.round(w * PX_PER_PT));
  t.rows.forEach((row: DocxTableRow, r) => {
    grid[r] = [];
    const cells: NodeJSON[] = [];
    let col = 0;
    for (const cell of row.cells as DocxTableCell[]) {
      const span = cell.gridSpan ?? 1;
      if (cell.vMerge === 'continue') {
        const above = grid[r - 1]?.[col];
        if (above) {
          above.attrs!.rowspan = (above.attrs!.rowspan as number) + 1;
          for (let c = col; c < col + span; c++) grid[r]![c] = above;
          col += span;
          continue;
        }
      }
      const content = convertBlocks(cell.blocks, notes);
      const attrs: Record<string, unknown> = { colspan: span, rowspan: 1, colwidth: null };
      if (widths) {
        const slice = widths.slice(col, col + span);
        if (slice.length === span) attrs.colwidth = slice;
      }
      const node: NodeJSON = {
        type: row.header ? 'table_header' : 'table_cell',
        attrs,
        content: content.length ? content : [{ type: 'paragraph' }],
      };
      for (let c = col; c < col + span; c++) grid[r]![c] = node;
      cells.push(node);
      col += span;
    }
    if (cells.length) rows.push({ type: 'table_row', content: cells });
  });
  return { type: 'table', content: rows };
}

/** Converts docx blocks to ProseMirror JSON, grouping numbered paragraphs into nested lists. */
export function convertBlocks(blocks: DocxBlock[], notes: Notes = new Map()): NodeJSON[] {
  const out: NodeJSON[] = [];
  const stack: OpenList[] = [];

  // A closed list goes into the last item of its parent list, or into the output.
  const closeTop = () => {
    const closed = stack.pop()!;
    const parent = stack.at(-1);
    if (parent) parent.node.content!.at(-1)!.content!.push(closed.node);
    else out.push(closed.node);
  };
  const closeTo = (level: number) => {
    while (stack.length && stack.at(-1)!.level > level) closeTop();
  };
  const closeAll = () => closeTo(-1);

  for (const block of blocks) {
    if (block.type === 'table') {
      closeAll();
      const table = tableNode(block, notes);
      if (block.source !== undefined) table.attrs = { src: block.source };
      out.push(table);
      continue;
    }
    const numbering = block.numbering;
    if (!numbering) {
      closeAll();
      out.push(...paragraphNodes(block, false, notes));
      continue;
    }
    const { level, numId } = numbering;
    const kind = listKind(numbering.format);
    closeTo(level);
    let top = stack.at(-1);
    const differs = top && (top.node.type !== kind || (level === 0 && top.numId !== numId));
    if (top && top.level === level && differs) {
      closeTop();
      top = stack.at(-1);
    }
    if (!top || top.level < level) {
      const list: NodeJSON = { type: kind, content: [], attrs: { numId } };
      if (kind === 'ordered_list') list.attrs!.order = numbering.start ?? 1;
      stack.push({ level, numId, node: list });
      top = stack.at(-1)!;
    }
    const content = paragraphNodes(block, true, notes);
    if (content[0]?.type !== 'paragraph') content.unshift({ type: 'paragraph' });
    top.node.content!.push({ type: 'list_item', content });
  }
  closeAll();
  return out;
}

function pageAttrs(section: DocxSection | undefined): Partial<PageAttrs> {
  if (!section) return {};
  return {
    pageWidth: section.pageWidth,
    pageHeight: section.pageHeight,
    marginTop: section.margins.top,
    marginRight: section.margins.right,
    marginBottom: section.margins.bottom,
    marginLeft: section.margins.left,
  };
}

/** Parses .docx bytes into a Writer document. */
export function docxToDoc(bytes: Uint8Array): LoadedDocument {
  return docxModelToDoc(readDocx(bytes), bytes);
}

/**
 * Builds a Writer document from the docx model (also what the .odt reader produces). With the
 * .docx `bytes` it came from, saving patches that file instead of writing a new one.
 */
export function docxModelToDoc(docx: DocxDocument, bytes?: Uint8Array): LoadedDocument {
  const content = convertBlocks(
    docx.blocks,
    new Map((docx.footnotes ?? []).map((f) => [f.id, f.text])),
  );
  const commentSources = new Map<number, number[]>();
  for (const block of docx.blocks) {
    for (const id of block.commentIds ?? []) {
      if (block.source === undefined) continue;
      const list = commentSources.get(id);
      if (!list) commentSources.set(id, [block.source]);
      else if (list.at(-1) !== block.source) list.push(block.source);
    }
  }
  const json: NodeJSON = {
    type: 'doc',
    attrs: {
      ...schema.topNodeType.create().attrs,
      ...pageAttrs(docx.section),
      header: docx.header ?? null,
      footer: docx.footer ?? null,
      comments: docx.comments ?? [],
      trackChanges: docx.trackRevisions === true,
    },
    content: content.length ? content : [{ type: 'paragraph' }],
  };
  const doc = schema.nodeFromJSON(json);
  if (!bytes) return { doc, coreProperties: docx.coreProperties };
  const fingerprints = fingerprintsBySource(doc);
  return {
    doc,
    coreProperties: docx.coreProperties,
    original: {
      bytes,
      fingerprints,
      header: JSON.stringify(doc.attrs.header),
      footer: JSON.stringify(doc.attrs.footer),
      commentSources,
    },
  };
}

// ---------------------------------------------------------------------------------------------
// ProseMirror → docx
// ---------------------------------------------------------------------------------------------

function runProperties(marks: readonly Mark[]): {
  props: RunProperties;
  link?: string;
  comments: number[];
  revision?: DocxRevision;
} {
  const props: RunProperties = {};
  let link: string | undefined;
  const comments: number[] = [];
  let revision: DocxRevision | undefined;
  for (const mark of marks) {
    switch (mark.type.name) {
      case 'insertion':
      case 'deletion':
        revision = {
          kind: mark.type.name === 'insertion' ? 'insert' : 'delete',
          author: mark.attrs.author as string,
        };
        if (mark.attrs.date) revision.date = mark.attrs.date as string;
        break;
      case 'comment':
        comments.push(mark.attrs.id as number);
        break;
      case 'link':
        link = mark.attrs.href as string;
        break;
      case 'bold':
        props.bold = true;
        break;
      case 'italic':
        props.italic = true;
        break;
      case 'underline':
        props.underline = mark.attrs.style as string;
        break;
      case 'strike':
        props.strike = true;
        break;
      case 'subscript':
        props.vertAlign = 'subscript';
        break;
      case 'superscript':
        props.vertAlign = 'superscript';
        break;
      case 'font_family':
        props.font = mark.attrs.family as string;
        break;
      case 'font_size':
        props.fontSize = mark.attrs.size as number;
        break;
      case 'text_color': {
        const color = String(mark.attrs.color);
        if (/^#[0-9a-f]{6}$/i.test(color)) props.color = color.slice(1).toUpperCase();
        break;
      }
      case 'highlight': {
        const color = String(mark.attrs.color);
        if (!/^#[0-9a-f]{6}$/i.test(color)) break;
        const rgb = color.slice(1).toUpperCase();
        const name = highlightName(rgb);
        if (name) props.highlight = name;
        else props.shading = rgb;
        break;
      }
    }
  }
  const out: ReturnType<typeof runProperties> = { props, comments };
  if (link !== undefined) out.link = link;
  if (revision) out.revision = revision;
  return out;
}

function runsOf(paragraph: Node, state: ExportState): DocxRun[] {
  const runs: DocxRun[] = [];
  paragraph.forEach((child) => {
    const { props, link, comments, revision } = runProperties(child.marks);
    const run: DocxRun = { properties: props, content: [] };
    if (revision) run.revision = revision;
    if (link !== undefined) run.link = link;
    if (comments.length) run.comments = comments;
    if (child.isText) {
      for (const piece of child.text!.split(/(\t)/)) {
        if (piece === '\t') run.content.push({ type: 'tab' });
        else if (piece) run.content.push({ type: 'text', text: piece });
      }
    } else if (child.type.name === 'hard_break') {
      run.content.push({ type: 'break', kind: 'line' });
    } else if (child.type.name === 'footnote') {
      run.properties = { vertAlign: 'superscript' };
      run.content.push({ type: 'footnote', id: footnoteId(child, state) });
    } else if (child.type.name === 'merge_field') {
      run.content.push({ type: 'mergeField', name: child.attrs.name as string });
    } else if (child.type.name === 'image') {
      const { data, contentType } = dataUrlToBytes(child.attrs.src as string);
      run.content.push({
        type: 'image',
        image: {
          data,
          contentType,
          width: Math.round((child.attrs.width as number) * EMU_PER_PT),
          height: Math.round((child.attrs.height as number) * EMU_PER_PT),
          ...(child.attrs.alt ? { description: child.attrs.alt as string } : {}),
        },
      });
    }
    if (run.content.length) runs.push(run);
  });
  return runs;
}

function paragraphOf(node: Node, state: ExportState): DocxParagraph {
  const a = node.attrs as ParagraphAttrs;
  const p: DocxParagraph = { type: 'paragraph', runs: runsOf(node, state) };
  if (a.style !== 'Normal') p.styleId = a.style;
  const props: ParagraphProperties = {};
  if (a.align !== null) props.align = a.align;
  if (a.indentLeft !== null) props.indentLeft = a.indentLeft;
  if (a.indentRight !== null) props.indentRight = a.indentRight;
  if (a.firstLine !== null) {
    if (a.firstLine >= 0) props.firstLine = a.firstLine;
    else props.hanging = -a.firstLine;
  }
  if (a.spaceBefore !== null) props.spaceBefore = a.spaceBefore;
  if (a.spaceAfter !== null) props.spaceAfter = a.spaceAfter;
  if (a.lineSpacing !== null) props.lineSpacing = { rule: 'auto', value: a.lineSpacing };
  if (Object.keys(props).length) p.properties = props;
  return p;
}

interface ExportState {
  nextNumId: number;
  /** Width of the text column in points (table of contents page numbers align to it). */
  textWidth: number;
  original?: DocxOriginal;
  /** Body indexes whose blocks are all exactly as loaded, so they are written back verbatim. */
  keep?: Set<number>;
  /** Body indexes already written (a content control's later blocks are skipped). */
  written?: Set<number>;
  /** The comments still anchored somewhere, to write to the comments part. */
  comments: Comment[];
  /** Footnotes written so far, and the ids they use (including those in verbatim blocks). */
  footnotes: DocxFootnote[];
  footnoteIds: Set<number>;
}

/**
 * The docx id for a footnote being written: its own, unless that is missing or taken (a
 * pasted copy), then the next free one.
 */
function footnoteId(node: Node, state: ExportState): number {
  let id = node.attrs.id as number | null;
  if (typeof id !== 'number' || id < 1 || state.footnoteIds.has(id)) {
    id = Math.max(0, ...state.footnoteIds) + 1;
  }
  state.footnoteIds.add(id);
  state.footnotes.push({ id, text: node.attrs.text as string });
  return id;
}

/** Records the footnotes inside blocks that are written back verbatim. */
function keepFootnotes(doc: Node, state: ExportState): ExportState {
  doc.descendants((block) => {
    if (typeof block.attrs.src !== 'number') return true;
    if (!state.keep?.has(block.attrs.src)) return false;
    block.descendants((node) => {
      if (node.type.name === 'footnote' && typeof node.attrs.id === 'number') {
        state.footnoteIds.add(node.attrs.id);
        state.footnotes.push({ id: node.attrs.id, text: node.attrs.text as string });
      }
    });
    return false;
  });
  return state;
}

/** For each comment, the body index of every block its marks are in; `null` for new blocks. */
function commentBlocks(doc: Node): Map<number, Set<number | null>> {
  const out = new Map<number, Set<number | null>>();
  doc.descendants((node) => {
    if (node.type.name !== 'paragraph' && node.type.name !== 'table') return true;
    const src = typeof node.attrs.src === 'number' ? node.attrs.src : null;
    node.descendants((child) => {
      for (const mark of child.marks) {
        if (mark.type.name !== 'comment') continue;
        const id = mark.attrs.id as number;
        let set = out.get(id);
        if (!set) out.set(id, (set = new Set()));
        set.add(src);
      }
    });
    return false;
  });
  return out;
}

function exportState(doc: Node, original: DocxOriginal | undefined): ExportState {
  const page = doc.attrs as PageAttrs;
  const textWidth = page.pageWidth - page.marginLeft - page.marginRight;
  const marked = commentBlocks(doc);
  const all = doc.attrs.comments as Comment[];
  const notes = { footnotes: [], footnoteIds: new Set<number>() };
  if (!original) {
    return { nextNumId: 1, textWidth, comments: all.filter((c) => marked.has(c.id)), ...notes };
  }
  const keep = new Set<number>();
  for (const [src, now] of fingerprintsBySource(doc)) {
    const then = original.fingerprints.get(src);
    if (then && then.length === now.length && then.every((f, i) => f === now[i])) keep.add(src);
  }
  // A comment's range markers are all kept verbatim or all regenerated, never a mix, so any
  // edit in its range regenerates every block it touches.
  const groups = [...new Set([...marked.keys(), ...original.commentSources.keys()])].map((id) => [
    ...(marked.get(id) ?? []),
    ...(original.commentSources.get(id) ?? []),
  ]);
  for (let changed = true; changed;) {
    changed = false;
    for (const group of groups) {
      if (group.every((src) => src !== null && keep.has(src))) continue;
      for (const src of group) if (src !== null && keep.delete(src)) changed = true;
    }
  }
  const verbatim = (id: number) => {
    const sources = original.commentSources.get(id);
    return !!sources?.length && sources.every((src) => keep.has(src));
  };
  const comments = all.filter((c) => marked.has(c.id) || verbatim(c.id));
  const state = { nextNumId: 1, textWidth, original, keep, written: new Set<number>(), comments };
  return keepFootnotes(doc, { ...state, ...notes });
}

/**
 * For an unchanged node: its body index to write verbatim, or `'skip'` when that index was
 * already written. Undefined means the node is new or edited and must be generated.
 */
function unchangedSource(node: Node, state: ExportState): number | 'skip' | undefined {
  const src = node.attrs.src;
  if (typeof src !== 'number' || !state.keep?.has(src)) return undefined;
  if (state.written!.has(src)) return 'skip';
  state.written!.add(src);
  return src;
}

/** Cells never hold raw blocks (only body-level blocks have a source). */
function plainBlocks(blocks: DocxPatchBlock[]): DocxBlock[] {
  return blocks.filter((b): b is DocxBlock => b.type !== 'raw');
}

function tableOf(table: Node, state: ExportState): DocxTable {
  const map = TableMap.get(table);
  const rows: DocxTableRow[] = [];
  let widths: (number | undefined)[] | undefined;
  for (let r = 0; r < map.height; r++) {
    const cells: DocxTableCell[] = [];
    let header = true;
    for (let c = 0; c < map.width;) {
      const offset = map.map[r * map.width + c]!;
      const cell = table.nodeAt(offset)!;
      const rect = map.findCell(offset);
      const span = rect.right - rect.left;
      const colwidth = cell.attrs.colwidth as number[] | null;
      if (colwidth) {
        widths ??= [];
        colwidth.forEach((w, i) => (widths![rect.left + i] ??= w / PX_PER_PT));
      }
      if (cell.type.name !== 'table_header') header = false;
      if (rect.top === r) {
        const docxCell: DocxTableCell = { blocks: plainBlocks(blocksOf(cell, state)) };
        if (span > 1) docxCell.gridSpan = span;
        if (rect.bottom - rect.top > 1) docxCell.vMerge = 'restart';
        cells.push(docxCell);
      } else {
        const docxCell: DocxTableCell = {
          blocks: [{ type: 'paragraph', runs: [] }],
          vMerge: 'continue',
        };
        if (span > 1) docxCell.gridSpan = span;
        cells.push(docxCell);
      }
      c = rect.right;
    }
    const row: DocxTableRow = { cells };
    if (header) row.header = true;
    rows.push(row);
  }
  const t: DocxTable = { type: 'table', rows };
  if (widths && widths.length === map.width && widths.every((w) => w !== undefined)) {
    t.columnWidths = widths as number[];
  }
  return t;
}

function listParagraphs(
  list: Node,
  level: number,
  numId: number,
  state: ExportState,
  out: DocxPatchBlock[],
): void {
  const ordered = list.type.name === 'ordered_list';
  const format = ordered ? ORDERED_FORMATS[level % 3]! : 'bullet';
  const start = ordered ? (list.attrs.order as number) : 1;
  // Patching a docx: edited items stay in the list they were read from.
  const existing = state.original && typeof list.attrs.numId === 'number';
  list.forEach((item) => {
    item.forEach((child, _offset, index) => {
      if (child.type.name === 'paragraph') {
        const source = unchangedSource(child, state);
        if (source !== undefined) {
          if (source !== 'skip') out.push({ type: 'raw', source });
          return;
        }
        const p = paragraphOf(child, state);
        if (index === 0) {
          p.numbering = existing
            ? { numId: list.attrs.numId as number, level, format, start, existing: true }
            : { numId, level, format, start };
        }
        out.push(p);
      } else if (child.type.name === 'bullet_list' || child.type.name === 'ordered_list') {
        listParagraphs(child, level + 1, numId, state, out);
      } else out.push(...blocksOf(child, state, true));
    });
  });
}

/** A table of contents entry: title, then a dot-leader tab to the right-aligned page number. */
function tocEntryOf(entry: Node, textWidth: number): DocxParagraph {
  let title = '';
  let page = '';
  entry.forEach((child) => {
    if (child.marks.some((m) => m.type.name === 'toc_page')) page += child.text ?? '';
    else title += child.text ?? '';
  });
  const level = Number(/^TOC(\d)$/.exec(entry.attrs.style as string)?.[1] ?? 0);
  const p: DocxParagraph = {
    type: 'paragraph',
    runs: [{ properties: {}, content: [{ type: 'text', text: title }] }],
  };
  if (!level) return p;
  p.styleId = entry.attrs.style as string;
  p.properties = {
    indentLeft: (level - 1) * 11,
    tabs: [{ pos: textWidth, align: 'right', leader: 'dot' }],
  };
  p.runs[0]!.content.push({ type: 'tab' }, { type: 'text', text: page });
  return p;
}

function blocksOf(parent: Node, state: ExportState, self = false): DocxPatchBlock[] {
  const out: DocxPatchBlock[] = [];
  const visit = (node: Node) => {
    const source = unchangedSource(node, state);
    if (source !== undefined) {
      if (source !== 'skip') out.push({ type: 'raw', source });
      return;
    }
    switch (node.type.name) {
      case 'paragraph':
        out.push(paragraphOf(node, state));
        break;
      case 'page_break':
        out.push({
          type: 'paragraph',
          runs: [{ properties: {}, content: [{ type: 'break', kind: 'page' }] }],
        });
        break;
      case 'bullet_list':
      case 'ordered_list':
        listParagraphs(node, 0, state.nextNumId++, state, out);
        break;
      case 'table':
        out.push(tableOf(node, state));
        break;
      case 'toc':
        node.forEach((entry) => out.push(tocEntryOf(entry, state.textWidth)));
        break;
    }
  };
  if (self) visit(parent);
  else parent.forEach(visit);
  return out;
}

/**
 * Serialises a Writer document as .docx bytes. Given the file it was opened from, saves on top
 * of it: unchanged paragraphs and tables and every part Writer does not model are kept.
 */
/** The document as a fresh docx model, for writers that start from nothing (.docx, .odt). */
export function docToDocxInput(doc: Node, coreProperties: CoreProperties = {}): DocxWriteInput {
  const page = doc.attrs as PageAttrs;
  const state = exportState(doc, undefined);
  return {
    coreProperties,
    comments: state.comments,
    footnotes: state.footnotes,
    trackRevisions: doc.attrs.trackChanges === true,
    section: {
      pageWidth: page.pageWidth,
      pageHeight: page.pageHeight,
      orientation: page.pageWidth > page.pageHeight ? 'landscape' : 'portrait',
      margins: {
        top: page.marginTop,
        right: page.marginRight,
        bottom: page.marginBottom,
        left: page.marginLeft,
      },
    },
    blocks: plainBlocks(blocksOf(doc, state)),
    header: (doc.attrs.header as HeaderFooter | null) ?? undefined,
    footer: (doc.attrs.footer as HeaderFooter | null) ?? undefined,
  };
}

export function docToDocx(
  doc: Node,
  coreProperties: CoreProperties = {},
  original?: DocxOriginal,
): Uint8Array {
  if (!original) return writeDocx(docToDocxInput(doc, coreProperties));
  const page = doc.attrs as PageAttrs;
  const state = exportState(doc, original);
  const blocks = blocksOf(doc, state);
  const input = {
    coreProperties,
    comments: state.comments,
    footnotes: state.footnotes,
    trackRevisions: doc.attrs.trackChanges === true,
    section: {
      pageWidth: page.pageWidth,
      pageHeight: page.pageHeight,
      orientation:
        page.pageWidth > page.pageHeight ? ('landscape' as const) : ('portrait' as const),
      margins: {
        top: page.marginTop,
        right: page.marginRight,
        bottom: page.marginBottom,
        left: page.marginLeft,
      },
    },
  };
  const now = (kind: 'header' | 'footer') => (doc.attrs[kind] as HeaderFooter | null) ?? null;
  // Patching: only an edited header/footer is rewritten (undefined keeps the original part).
  const edited = (kind: 'header' | 'footer') =>
    JSON.stringify(now(kind)) === original![kind] ? undefined : now(kind);
  return original
    ? patchDocx(original.bytes, {
        ...input,
        blocks,
        header: edited('header'),
        footer: edited('footer'),
      })
    : writeDocx({
        ...input,
        blocks: plainBlocks(blocks),
        header: now('header') ?? undefined,
        footer: now('footer') ?? undefined,
      });
}
