import type {
  Block,
  FontSpec,
  Footnote,
  Inline,
  LayoutDocument,
  Paragraph,
  ParagraphStyle,
  Table,
  TableCell,
} from '@workdeck/writer-layout';
import type { Node } from 'prosemirror-model';
import { resolveParagraph, schema, type PageAttrs } from '../schema';
import { cssFontFamily, DEFAULT_FONT_FAMILY } from '../styles';

/** Indent per list level, matching the CSS padding of `ul`/`ol`. */
export const LIST_INDENT = 36;
/** Table cell padding (Word's default 0.075"), matching the CSS. */
export const CELL_PADDING = 5.4;
/** Sub/superscript size factor, matching the CSS. */
export const SCRIPT_SCALE = 0.65;
/** Footnote text size (Word's Footnote Text style), matching the CSS. */
export const FOOTNOTE_SIZE = 10;

/**
 * Where a layout block lives in the ProseMirror document, so page breaks computed by the layout
 * engine can be drawn at the right place in the editor.
 */
export interface BlockAnchor {
  kind: 'paragraph' | 'table' | 'pageBreak';
  /**
   * Position before the outermost node this block starts (a list's first paragraph anchors
   * before the list), where a page gap pushes the block to the next page.
   */
  anchor: number;
  /** Paragraphs: position of the first content character. */
  contentStart: number;
}

export interface AdaptedDocument {
  layout: LayoutDocument;
  /** One entry per layout block, in the engine's global block order. */
  anchors: BlockAnchor[];
}

function inlineFont(marks: Node['marks'], baseSize: number): Partial<FontSpec> | undefined {
  let font: Partial<FontSpec> | undefined;
  const set = (patch: Partial<FontSpec>) => (font = { ...font, ...patch });
  let scale = 1;
  let size: number | undefined;
  for (const mark of marks) {
    switch (mark.type.name) {
      case 'bold':
        set({ bold: true });
        break;
      case 'italic':
        set({ italic: true });
        break;
      case 'font_family':
        set({ family: cssFontFamily(mark.attrs.family as string) });
        break;
      case 'font_size':
        size = mark.attrs.size as number;
        break;
      case 'subscript':
      case 'superscript':
        scale = SCRIPT_SCALE;
        break;
    }
  }
  if (size !== undefined || scale !== 1) set({ size: (size ?? baseSize) * scale });
  return font;
}

/** Converts a paragraph. `extraIndent` is the list nesting indent. */
function convertParagraph(node: Node, extraIndent: number): Paragraph {
  const r = resolveParagraph(node.attrs);
  const baseFont: Partial<FontSpec> = {
    family: cssFontFamily(r.style.fontFamily ?? DEFAULT_FONT_FAMILY),
    size: r.style.fontSize,
    bold: !!r.style.bold,
    italic: !!r.style.italic,
  };
  const content: Inline[] = [];
  const footnotes: Footnote[] = [];
  node.forEach((child, offset) => {
    if (child.isText) {
      const font = inlineFont(child.marks, r.style.fontSize);
      content.push(
        font ? { type: 'text', text: child.text!, font } : { type: 'text', text: child.text! },
      );
    } else if (child.type === schema.nodes.footnote) {
      // One character, like every other inline node, so offsets stay document positions.
      content.push({
        type: 'text',
        text: '0',
        font: { size: r.style.fontSize * SCRIPT_SCALE },
      });
      footnotes.push({ offset, content: footnoteParagraphs(child.attrs.text as string) });
    } else if (child.type === schema.nodes.merge_field) {
      // shortcut: measured as one character (offsets stay document positions), not as «name».
      content.push({ type: 'text', text: 'M' });
    } else if (child.type === schema.nodes.hard_break) {
      content.push({ type: 'text', text: '\n' });
    } else if (child.type === schema.nodes.image) {
      content.push({
        type: 'image',
        width: child.attrs.width as number,
        height: child.attrs.height as number,
      });
    }
  });
  const style: Partial<ParagraphStyle> = {
    align: r.align,
    indentLeft: r.indentLeft + extraIndent,
    indentRight: r.indentRight,
    spaceBefore: r.spaceBefore,
    spaceAfter: r.spaceAfter,
    lineSpacing: { rule: 'multiple', value: r.lineSpacing },
  };
  if (r.firstLine > 0) style.firstLine = r.firstLine;
  else if (r.firstLine < 0) style.hanging = -r.firstLine;
  if (/^Heading/.test(r.style.id)) style.keepWithNext = true;
  const para: Paragraph = { type: 'paragraph', content, style, font: baseFont };
  if (footnotes.length) para.footnotes = footnotes;
  return para;
}

/** A footnote's text as layout paragraphs; the first starts with its number and a space. */
function footnoteParagraphs(text: string): Paragraph[] {
  const font = { family: cssFontFamily(DEFAULT_FONT_FAMILY), size: FOOTNOTE_SIZE };
  return text.split('\n').map((line, i) => ({
    type: 'paragraph' as const,
    content: [{ type: 'text', text: i === 0 ? `00 ${line}` : line }],
    style: { spaceBefore: 0, spaceAfter: 0, lineSpacing: { rule: 'multiple', value: 1 } },
    font,
  }));
}

/** Caches converted blocks per (immutable) ProseMirror node so the engine's caches hit. */
class AdapterCache {
  private paragraphs = new WeakMap<Node, Map<number, Paragraph>>();
  private tables = new WeakMap<Node, Map<string, Table>>();

  paragraph(node: Node, indent: number): Paragraph {
    let byIndent = this.paragraphs.get(node);
    if (!byIndent) this.paragraphs.set(node, (byIndent = new Map()));
    let p = byIndent.get(indent);
    if (!p) byIndent.set(indent, (p = convertParagraph(node, indent)));
    return p;
  }

  table(node: Node, indent: number, width: number): Table {
    const key = `${indent}/${width}`;
    let byKey = this.tables.get(node);
    if (!byKey) this.tables.set(node, (byKey = new Map()));
    let t = byKey.get(key);
    if (!t) byKey.set(key, (t = this.convertTable(node, indent, width)));
    return t;
  }

  private cellParagraphs(node: Node, indent: number, out: Paragraph[]): void {
    node.forEach((child) => {
      if (child.type === schema.nodes.paragraph) out.push(this.paragraph(child, indent));
      else if (
        child.type === schema.nodes.bullet_list ||
        child.type === schema.nodes.ordered_list
      ) {
        child.forEach((item) => this.cellParagraphs(item, indent + LIST_INDENT, out));
      } else if (child.type === schema.nodes.table) {
        // Nested tables are laid out as their paragraphs (no nested table geometry yet).
        child.descendants((n) => {
          if (n.type === schema.nodes.paragraph) {
            out.push(this.paragraph(n, indent));
            return false;
          }
          return true;
        });
      }
    });
  }

  private convertTable(node: Node, indent: number, width: number): Table {
    const firstRow = node.firstChild;
    let colCount = 0;
    const widths: number[] = [];
    firstRow?.forEach((cell) => {
      const span = (cell.attrs.colspan as number) || 1;
      const colwidth = cell.attrs.colwidth as number[] | null;
      for (let i = 0; i < span; i++) widths.push(colwidth?.[i] ? colwidth[i]! * 0.75 : NaN);
      colCount += span;
    });
    const known = widths.filter((w) => !Number.isNaN(w));
    const rest = Math.max(0, width - known.reduce((a, b) => a + b, 0));
    const unknown = widths.length - known.length;
    const columns = widths.map((w) => (Number.isNaN(w) ? rest / Math.max(1, unknown) : w));
    const rows = [] as Table['rows'];
    node.forEach((row) => {
      const cells: TableCell[] = [];
      row.forEach((cell) => {
        const blocks: Paragraph[] = [];
        this.cellParagraphs(cell, 0, blocks);
        const span = (cell.attrs.colspan as number) || 1;
        cells.push(span > 1 ? { blocks, colSpan: span } : { blocks });
      });
      rows.push({ cells });
    });
    return {
      type: 'table',
      columns: colCount ? columns : [width],
      rows,
      indent,
      cellMargins: { left: CELL_PADDING, right: CELL_PADDING, top: 0, bottom: 0 },
    };
  }
}

/** Builds layout input from a document, reusing converted blocks from earlier calls. */
export class DocumentAdapter {
  private cache = new AdapterCache();

  adapt(doc: Node): AdaptedDocument {
    const page = doc.attrs as PageAttrs;
    const contentWidth = Math.max(1, page.pageWidth - page.marginLeft - page.marginRight);
    const blocks: Block[] = [];
    const anchors: BlockAnchor[] = [];

    const walk = (parent: Node, base: number, indent: number, firstAnchor?: number) => {
      parent.forEach((node, offset, index) => {
        const pos = base + offset;
        const anchor = index === 0 && firstAnchor !== undefined ? firstAnchor : pos;
        switch (node.type.name) {
          case 'paragraph':
            blocks.push(this.cache.paragraph(node, indent));
            anchors.push({ kind: 'paragraph', anchor, contentStart: pos + 1 });
            break;
          case 'page_break':
            blocks.push({ type: 'pageBreak' });
            anchors.push({ kind: 'pageBreak', anchor, contentStart: pos });
            break;
          case 'table':
            blocks.push(this.cache.table(node, indent, contentWidth - indent));
            anchors.push({ kind: 'table', anchor, contentStart: pos + 1 });
            break;
          case 'toc':
            // Its entries are ordinary paragraphs.
            walk(node, pos + 1, indent, anchor);
            break;
          case 'bullet_list':
          case 'ordered_list':
            node.forEach((item, itemOffset, itemIndex) => {
              const itemPos = pos + 1 + itemOffset;
              walk(item, itemPos + 1, indent + LIST_INDENT, itemIndex === 0 ? anchor : itemPos);
            });
            break;
        }
      });
    };
    walk(doc, 0, 0);

    return {
      layout: {
        sections: [
          {
            page: {
              width: page.pageWidth,
              height: page.pageHeight,
              orientation: page.pageWidth > page.pageHeight ? 'landscape' : 'portrait',
              margins: {
                top: page.marginTop,
                right: page.marginRight,
                bottom: page.marginBottom,
                left: page.marginLeft,
              },
            },
            blocks,
          },
        ],
        defaultFont: { family: cssFontFamily(DEFAULT_FONT_FAMILY), size: 11 },
      },
      anchors,
    };
  }
}
