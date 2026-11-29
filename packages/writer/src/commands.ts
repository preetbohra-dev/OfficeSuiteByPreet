import { toggleMark } from 'prosemirror-commands';
import type { Attrs, Mark, MarkType, Node, NodeType } from 'prosemirror-model';
import { liftListItem, sinkListItem, wrapInList } from 'prosemirror-schema-list';
import { TextSelection, type Command, type EditorState } from 'prosemirror-state';
import { resolveParagraph, schema, type Alignment, type PageAttrs } from './schema';
import { paragraphStyle } from './styles';

/**
 * Editing commands in ProseMirror's `(state, dispatch) => boolean` form, so they work without a
 * view (tests) and are wired to ribbon buttons and shortcuts through the command registry.
 */

export const FONT_SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];

/** Word's grow/shrink steps. */
const SIZE_STEPS = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];

export const toggleBold = toggleMark(schema.marks.bold!);
export const toggleItalic = toggleMark(schema.marks.italic!);
export const toggleUnderline = toggleMark(schema.marks.underline!);
export const toggleStrike = toggleMark(schema.marks.strike!);
export const toggleSubscript = toggleMark(schema.marks.subscript!);
export const toggleSuperscript = toggleMark(schema.marks.superscript!);

/** Marks in effect at the cursor or across the start of the selection. */
export function activeMarks(state: EditorState): readonly Mark[] {
  const { $from, empty, from, to } = state.selection;
  if (empty) return state.storedMarks ?? $from.marks();
  // Use the marks of the first text in the selection.
  let found: readonly Mark[] | undefined;
  state.doc.nodesBetween(from, to, (node) => {
    if (found) return false;
    if (node.isInline) found = node.marks;
    return true;
  });
  return found ?? $from.marks();
}

export function isMarkActive(state: EditorState, type: MarkType): boolean {
  const { from, to, empty } = state.selection;
  if (empty) return !!type.isInSet(state.storedMarks ?? state.selection.$from.marks());
  let all = true;
  let any = false;
  state.doc.nodesBetween(from, to, (node) => {
    if (!node.isInline || node.type.name === 'hard_break') return true;
    any = true;
    if (!type.isInSet(node.marks)) all = false;
    return true;
  });
  return any && all;
}

export function markAttr(state: EditorState, type: MarkType, attr: string): unknown {
  return type.isInSet(activeMarks(state))?.attrs[attr];
}

/** Applies a mark with attributes (or removes it with `null`) across the selection. */
export function setMark(type: MarkType, attrs: Attrs | null): Command {
  return (state, dispatch) => {
    const { from, to, empty } = state.selection;
    if (dispatch) {
      const tr = state.tr;
      if (empty) {
        const marks = type.removeFromSet(state.storedMarks ?? state.selection.$from.marks());
        tr.setStoredMarks(attrs ? type.create(attrs).addToSet(marks) : marks);
      } else {
        tr.removeMark(from, to, type);
        if (attrs) tr.addMark(from, to, type.create(attrs));
      }
      dispatch(tr.scrollIntoView());
    }
    return true;
  };
}

/** The paragraph the cursor is in. */
export function currentParagraph(state: EditorState): Node | undefined {
  const { $from } = state.selection;
  for (let d = $from.depth; d >= 0; d--) {
    const node = $from.node(d);
    if (node.type === schema.nodes.paragraph) return node;
  }
  if (state.selection.from < state.doc.content.size) {
    const after = state.doc.nodeAt(state.selection.from) ?? undefined;
    if (after?.type === schema.nodes.paragraph) return after;
  }
  return undefined;
}

/** Effective font size at the cursor: the size mark, or the paragraph style's size. */
export function fontSizeAt(state: EditorState): number {
  const size = markAttr(state, schema.marks.font_size!, 'size');
  if (typeof size === 'number') return size;
  const para = currentParagraph(state);
  return para ? paragraphStyle(para.attrs.style as string).fontSize : 11;
}

export function fontFamilyAt(state: EditorState): string {
  const family = markAttr(state, schema.marks.font_family!, 'family');
  if (typeof family === 'string') return family;
  return paragraphStyle(currentParagraph(state)?.attrs.style as string).fontFamily ?? 'Calibri';
}

export function nextFontSize(size: number, direction: 1 | -1): number {
  if (direction > 0) return SIZE_STEPS.find((s) => s > size) ?? Math.min(1638, size + 10);
  return [...SIZE_STEPS].reverse().find((s) => s < size) ?? Math.max(1, size - 1);
}

/** Grow/Shrink Font: steps every text range in the selection from its own size. */
export function stepFontSize(direction: 1 | -1): Command {
  return (state, dispatch) => {
    const type = schema.marks.font_size!;
    const { from, to, empty } = state.selection;
    if (empty)
      return setMark(type, { size: nextFontSize(fontSizeAt(state), direction) })(state, dispatch);
    if (dispatch) {
      const tr = state.tr;
      state.doc.nodesBetween(from, to, (node, pos, parent) => {
        if (!node.isText) return true;
        const own = type.isInSet(node.marks)?.attrs.size as number | undefined;
        const base = own ?? paragraphStyle(parent?.attrs.style as string).fontSize;
        const start = Math.max(from, pos);
        const end = Math.min(to, pos + node.nodeSize);
        tr.addMark(start, end, type.create({ size: nextFontSize(base, direction) }));
        return false;
      });
      dispatch(tr.scrollIntoView());
    }
    return true;
  };
}

/** Clear All Formatting: drops character formatting (except links) and resets paragraphs. */
export const clearFormatting: Command = (state, dispatch) => {
  if (dispatch) {
    const { from, to, empty } = state.selection;
    const tr = state.tr;
    if (!empty) {
      for (const type of Object.values(schema.marks)) {
        if (type !== schema.marks.link) tr.removeMark(from, to, type);
      }
    } else tr.setStoredMarks([]);
    forEachParagraph(state, (node, pos) => {
      tr.setNodeMarkup(pos, undefined, schema.nodes.paragraph!.create().attrs);
    });
    dispatch(tr);
  }
  return true;
};

/** Calls `fn` for every paragraph touched by the selection. */
export function forEachParagraph(state: EditorState, fn: (node: Node, pos: number) => void): void {
  const { from, to } = state.selection;
  let seen = false;
  state.doc.nodesBetween(from, to, (node, pos) => {
    if (node.type === schema.nodes.paragraph) {
      seen = true;
      fn(node, pos);
      return false;
    }
    return true;
  });
  if (!seen) {
    const $from = state.selection.$from;
    for (let d = $from.depth; d > 0; d--) {
      if ($from.node(d).type === schema.nodes.paragraph) {
        fn($from.node(d), $from.before(d));
        break;
      }
    }
  }
}

/** Sets attributes on every paragraph in the selection. */
export function setParagraphAttrs(attrs: Record<string, unknown>): Command {
  return (state, dispatch) => {
    if (dispatch) {
      const tr = state.tr;
      forEachParagraph(state, (node, pos) =>
        tr.setNodeMarkup(pos, undefined, { ...node.attrs, ...attrs }),
      );
      dispatch(tr);
    }
    return true;
  };
}

export const setAlignment = (align: Alignment): Command =>
  setParagraphAttrs({ align: align === 'left' ? null : align });

export function alignmentAt(state: EditorState): Alignment {
  const para = currentParagraph(state);
  return para ? (resolveParagraph(para.attrs).align as Alignment) : 'left';
}

/** Applies a paragraph style. Heading shortcuts on a heading of the same level do nothing. */
export const setParagraphStyle = (style: string): Command => setParagraphAttrs({ style });

export function styleAt(state: EditorState): string {
  return (currentParagraph(state)?.attrs.style as string) ?? 'Normal';
}

export const setLineSpacing = (value: number): Command => setParagraphAttrs({ lineSpacing: value });

export function lineSpacingAt(state: EditorState): number {
  const para = currentParagraph(state);
  return para ? resolveParagraph(para.attrs).lineSpacing : 1.08;
}

function inList(state: EditorState): boolean {
  const { $from } = state.selection;
  for (let d = $from.depth; d > 0; d--) {
    if ($from.node(d).type === schema.nodes.list_item) return true;
  }
  return false;
}

const INDENT_STEP = 36;
/** Narrowest line an indent may leave, like Word (it refuses indents past the margin). */
const MIN_LINE_WIDTH = 72;
/** Word supports nine list levels. */
export const MAX_LIST_DEPTH = 9;

/** The largest left indent that keeps at least MIN_LINE_WIDTH of text on the page. */
export function maxIndentLeft(state: EditorState, attrs: Attrs): number {
  const page = state.doc.attrs as PageAttrs;
  const r = resolveParagraph(attrs);
  const column = page.pageWidth - page.marginLeft - page.marginRight;
  return Math.max(
    0,
    column - Math.max(0, r.indentRight) - Math.max(0, r.firstLine) - MIN_LINE_WIDTH,
  );
}

function listDepth(state: EditorState): number {
  const { $from } = state.selection;
  let depth = 0;
  for (let d = $from.depth; d > 0; d--) {
    if ($from.node(d).type === schema.nodes.list_item) depth++;
  }
  return depth;
}

export const increaseIndent: Command = (state, dispatch) => {
  if (inList(state)) {
    if (listDepth(state) >= MAX_LIST_DEPTH) return false;
    return sinkListItem(schema.nodes.list_item!)(state, dispatch);
  }
  let changed = false;
  const tr = state.tr;
  forEachParagraph(state, (node, pos) => {
    const left = resolveParagraph(node.attrs).indentLeft;
    const next = Math.min(left + INDENT_STEP, maxIndentLeft(state, node.attrs));
    if (next <= left) return;
    changed = true;
    tr.setNodeMarkup(pos, undefined, { ...node.attrs, indentLeft: next });
  });
  if (changed && dispatch) dispatch(tr);
  return changed;
};

export const decreaseIndent: Command = (state, dispatch) => {
  if (inList(state)) return liftListItem(schema.nodes.list_item!)(state, dispatch);
  let changed = false;
  const tr = state.tr;
  forEachParagraph(state, (node, pos) => {
    const left = resolveParagraph(node.attrs).indentLeft;
    if (left <= 0) return;
    changed = true;
    const next = Math.max(0, left - INDENT_STEP);
    tr.setNodeMarkup(pos, undefined, { ...node.attrs, indentLeft: next || null });
  });
  if (changed && dispatch) dispatch(tr);
  return changed;
};

/** The innermost list around the selection, with its position. */
export function listAround(state: EditorState): { node: Node; pos: number } | undefined {
  const { $from } = state.selection;
  for (let d = $from.depth; d > 0; d--) {
    const node = $from.node(d);
    if (node.type === schema.nodes.bullet_list || node.type === schema.nodes.ordered_list) {
      return { node, pos: $from.before(d) };
    }
  }
  return undefined;
}

/** Bullets / Numbering: toggles the list, or switches an existing list's kind. */
export function toggleList(type: NodeType): Command {
  return (state, dispatch) => {
    const around = listAround(state);
    // Same kind: lift the selected items out (one level for nested lists).
    if (around?.node.type === type) return liftListItem(schema.nodes.list_item!)(state, dispatch);
    if (around) {
      if (dispatch) dispatch(state.tr.setNodeMarkup(around.pos, type));
      return true;
    }
    return wrapInList(type)(state, dispatch);
  };
}

/** Position of a node object in a document (inserted nodes keep their identity). */
function positionOf(doc: Node, target: Node): number {
  let found = -1;
  doc.descendants((node, pos) => {
    if (found >= 0) return false;
    if (node === target) found = pos;
    return found < 0 && !node.isTextblock;
  });
  return found;
}

/**
 * Inserts a block node at the selection (splitting the paragraph) and makes sure there is a
 * paragraph after it. Returns the transaction and the block's position.
 */
function insertBlockTr(state: EditorState, node: Node) {
  const tr = state.tr.replaceSelectionWith(node, false);
  const pos = positionOf(tr.doc, node);
  const after = pos + node.nodeSize;
  if (pos >= 0 && !tr.doc.nodeAt(after)?.isTextblock) {
    tr.insert(after, schema.nodes.paragraph!.create());
  }
  return { tr, pos, after };
}

export const insertPageBreak: Command = (state, dispatch) => {
  if (dispatch) {
    const { tr, after } = insertBlockTr(state, schema.nodes.page_break!.create());
    tr.setSelection(TextSelection.near(tr.doc.resolve(Math.min(after + 1, tr.doc.content.size))));
    dispatch(tr.scrollIntoView());
  }
  return true;
};

export function createTable(rows: number, cols: number): Node {
  const cell = () => schema.nodes.table_cell!.create(null, schema.nodes.paragraph!.create());
  return schema.nodes.table!.create(
    null,
    Array.from({ length: rows }, () =>
      schema.nodes.table_row!.create(null, Array.from({ length: cols }, cell)),
    ),
  );
}

/** Inserts a table and puts the cursor in its first cell. */
export const insertTable =
  (rows: number, cols: number): Command =>
  (state, dispatch) => {
    if (dispatch) {
      const { tr, pos } = insertBlockTr(state, createTable(rows, cols));
      // table > row > cell > paragraph
      if (pos >= 0) tr.setSelection(TextSelection.near(tr.doc.resolve(pos + 4)));
      dispatch(tr.scrollIntoView());
    }
    return true;
  };

export const insertImage =
  (attrs: { src: string; width: number; height: number; alt?: string }): Command =>
  (state, dispatch) => {
    if (dispatch) {
      const node = schema.nodes.image!.create({ alt: '', ...attrs });
      dispatch(state.tr.replaceSelectionWith(node).scrollIntoView());
    }
    return true;
  };

export const insertHardBreak: Command = (state, dispatch) => {
  if (dispatch) {
    dispatch(state.tr.replaceSelectionWith(schema.nodes.hard_break!.create()).scrollIntoView());
  }
  return true;
};

/** Adds or removes a link. With an empty selection the URL itself is inserted as linked text. */
export const setLink =
  (href: string | null, text?: string): Command =>
  (state, dispatch) => {
    const type = schema.marks.link!;
    const { from, to, empty } = state.selection;
    if (dispatch) {
      const tr = state.tr;
      if (!href) {
        if (empty) {
          // Remove the whole link around the cursor.
          const $pos = state.selection.$from;
          const mark = type.isInSet($pos.marks());
          if (mark) {
            let start = $pos.pos;
            let end = $pos.pos;
            const parent = $pos.parent;
            const base = $pos.start();
            parent.forEach((child, offset) => {
              if (mark.isInSet(child.marks)) {
                const s = base + offset;
                const e = s + child.nodeSize;
                if (s <= $pos.pos && e >= $pos.pos) {
                  start = Math.min(start, s);
                  end = Math.max(end, e);
                }
              }
            });
            tr.removeMark(start, end, type);
          }
        } else tr.removeMark(from, to, type);
      } else if (empty) {
        const label = text || href;
        tr.insert(from, schema.text(label, [type.create({ href })]));
      } else {
        tr.addMark(from, to, type.create({ href }));
      }
      dispatch(tr.scrollIntoView());
    }
    return true;
  };

/** Changes page size, orientation or margins (undoable). */
export const setPage =
  (attrs: Partial<PageAttrs>): Command =>
  (state, dispatch) => {
    if (dispatch) {
      const tr = state.tr;
      for (const [key, value] of Object.entries(attrs)) tr.setDocAttribute(key, value);
      dispatch(tr);
    }
    return true;
  };

export function setOrientation(orientation: 'portrait' | 'landscape'): Command {
  return (state, dispatch) => {
    const page = state.doc.attrs as PageAttrs;
    const landscape = page.pageWidth > page.pageHeight;
    if (landscape === (orientation === 'landscape')) return true;
    return setPage({
      pageWidth: page.pageHeight,
      pageHeight: page.pageWidth,
      marginTop: page.marginLeft,
      marginRight: page.marginTop,
      marginBottom: page.marginRight,
      marginLeft: page.marginBottom,
    })(state, dispatch);
  };
}

/** Sets the paper size, keeping the current orientation. */
export function setPaperSize(size: { width: number; height: number }): Command {
  return (state, dispatch) => {
    const page = state.doc.attrs as PageAttrs;
    const landscape = page.pageWidth > page.pageHeight;
    const [w, h] = landscape ? [size.height, size.width] : [size.width, size.height];
    return setPage({ pageWidth: w, pageHeight: h })(state, dispatch);
  };
}

// ---------- Table of contents ----------

/** The page a document position is on, from the pagination (1-based). */
export type PageOf = (pos: number) => number;

const HEADING_LEVELS: Record<string, number> = { Heading1: 1, Heading2: 2, Heading3: 3 };

/** A table of contents built from the document's headings (levels 1-3). */
export function tableOfContents(doc: Node, pageOf: PageOf): Node {
  const entries: Node[] = [];
  doc.descendants((node, pos) => {
    if (node.type === schema.nodes.toc) return false;
    const level = node.type === schema.nodes.paragraph ? HEADING_LEVELS[node.attrs.style] : 0;
    if (level && node.textContent.trim()) {
      const page = schema.text(String(pageOf(pos)), [schema.marks.toc_page!.create()]);
      entries.push(
        schema.nodes.paragraph!.create({ style: `TOC${level}` }, [
          schema.text(node.textContent.trim()),
          page,
        ]),
      );
    }
    return true;
  });
  if (!entries.length) {
    entries.push(
      schema.nodes.paragraph!.create(null, schema.text('No table of contents entries found.')),
    );
  }
  return schema.nodes.toc!.create(null, entries);
}

/** Inserts a table of contents at the cursor. */
export const insertTableOfContents =
  (pageOf: PageOf): Command =>
  (state, dispatch) => {
    if (dispatch) dispatch(state.tr.replaceSelectionWith(tableOfContents(state.doc, pageOf)));
    return true;
  };

/** Rebuilds every table of contents from the current headings and pages. */
export const updateTableOfContents =
  (pageOf: PageOf): Command =>
  (state, dispatch) => {
    const found: { pos: number; size: number }[] = [];
    state.doc.descendants((node, pos) => {
      if (node.type === schema.nodes.toc) found.push({ pos, size: node.nodeSize });
      return node.type !== schema.nodes.toc;
    });
    if (!found.length) return false;
    if (dispatch) {
      const tr = state.tr;
      // Last first, so earlier positions stay valid.
      for (const { pos, size } of found.reverse()) {
        tr.replaceWith(pos, pos + size, tableOfContents(state.doc, pageOf));
      }
      dispatch(tr);
    }
    return true;
  };
