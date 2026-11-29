import {
  childElements,
  findChild,
  isElement,
  localName,
  textContent,
  type DocxBlock,
  type DocxComment,
  type DocxDocument,
  type DocxFootnote,
  type DocxHeaderFooter,
  type DocxNumbering,
  type DocxParagraph,
  type DocxRun,
  type DocxSection,
  type DocxTable,
  type DocxTableCell,
  type RunProperties,
  type XmlElement,
  type XmlNode,
} from '@workdeck/formats-ooxml';
import { attr, MIMETYPES, ODF, readMeta, readOdfPackage, toPt, type OdfPackage } from './package';
import { OdfStyles, paragraphProperties, runProperties } from './styles';

/** `isElement` without type narrowing, so failed checks don't narrow a node to never. */
const is = (node: XmlNode, ns: string, local: string): boolean => isElement(node, ns, local);

const EMU_PER_PT = 12700;

const IMAGE_TYPES: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  svg: 'image/svg+xml',
  webp: 'image/webp',
};

/** ODF `style:num-format` to the ST_NumberFormat names the docx model uses. */
const NUM_FORMATS: Record<string, string> = {
  '1': 'decimal',
  a: 'lowerLetter',
  A: 'upperLetter',
  i: 'lowerRoman',
  I: 'upperRoman',
};

/** Common paragraph styles that match a Writer style. */
const NAMED_STYLES: Record<string, string> = {
  Title: 'Title',
  Quotations: 'Quote',
  Subtitle: 'Subtitle',
};

interface Context {
  pkg: OdfPackage;
  styles: OdfStyles;
  footnotes: DocxFootnote[];
  comments: DocxComment[];
  /** Comments whose range is open (annotation seen, its end not yet). */
  open: Map<string, number>;
  /** A comment without a range, attached to the next run. */
  point: number[];
  nextList: number;
  inStyles: boolean;
}

/** Text properties of a style chain; heading styles keep only their automatic overrides. */
function inherited(ctx: Context, family: string, name: string | undefined, heading: boolean) {
  if (!heading) {
    // Body text keeps the document's fonts, including the family default style, except where
    // they are Writer's own defaults (as in files Writer saved), which would only add noise.
    const props = runProperties(
      ctx.styles,
      ctx.styles.properties(family, name, 'text-properties', ctx.inStyles),
    );
    if (props.font === 'Calibri') delete props.font;
    if (props.fontSize === 11) delete props.fontSize;
    return props;
  }
  const chain = ctx.styles.chain(family, name, ctx.inStyles).reverse();
  const props: XmlElement[] = [];
  for (const s of chain) {
    if (heading && s.common) continue;
    const p = findChild(s.element, ODF.style, 'text-properties');
    if (p) props.push(p);
  }
  return runProperties(ctx.styles, props);
}

function pushRun(ctx: Context, out: DocxRun[], run: DocxRun) {
  const ids = [...ctx.open.values(), ...ctx.point.splice(0)];
  if (ids.length) run.comments = ids;
  out.push(run);
}

function readInline(
  ctx: Context,
  parent: XmlElement,
  props: RunProperties,
  out: DocxRun[],
  link?: string,
): void {
  const run = (content: DocxRun['content']) => {
    const r: DocxRun = { properties: { ...props }, content };
    if (link) r.link = link;
    pushRun(ctx, out, r);
  };
  for (const child of parent.children) {
    if (child.type === 'text' || child.type === 'cdata') {
      // ODF collapses white space like HTML; repeated spaces are written as text:s.
      const text = child.value.replace(/[\t\r\n ]+/g, ' ');
      if (text) run([{ type: 'text', text }]);
      continue;
    }
    if (child.type !== 'element') continue;
    const local = localName(child.name);
    if (is(child, ODF.text, 'span')) {
      const name = attr(child, ODF.text, 'style-name');
      const own = runProperties(
        ctx.styles,
        ctx.styles.properties('text', name, 'text-properties', ctx.inStyles),
      );
      readInline(ctx, child, { ...props, ...own }, out, link);
    } else if (is(child, ODF.text, 's')) {
      run([{ type: 'text', text: ' '.repeat(Number(attr(child, ODF.text, 'c') ?? 1) || 1) }]);
    } else if (is(child, ODF.text, 'tab')) {
      run([{ type: 'tab' }]);
    } else if (is(child, ODF.text, 'line-break')) {
      run([{ type: 'break', kind: 'line' }]);
    } else if (is(child, ODF.text, 'a')) {
      readInline(ctx, child, props, out, attr(child, ODF.xlink, 'href') ?? link);
    } else if (is(child, ODF.text, 'note')) {
      const body = findChild(child, ODF.text, 'note-body');
      const id = ctx.footnotes.length + 1;
      ctx.footnotes.push({ id, text: body ? paragraphsText(body) : '' });
      run([{ type: 'footnote', id }]);
    } else if (is(child, ODF.draw, 'frame')) {
      const image = readImage(ctx, child);
      if (image) run([image]);
    } else if (is(child, ODF.office, 'annotation')) {
      const id = ctx.comments.length + 1;
      const creator = findChild(child, ODF.dc, 'creator');
      const date = findChild(child, ODF.dc, 'date');
      const comment: DocxComment = {
        id,
        author: creator ? textContent(creator) : '',
        text: paragraphsText(child),
      };
      if (date) comment.date = textContent(date);
      ctx.comments.push(comment);
      const name = attr(child, ODF.office, 'name');
      if (name) ctx.open.set(name, id);
      else ctx.point.push(id);
    } else if (is(child, ODF.office, 'annotation-end')) {
      ctx.open.delete(attr(child, ODF.office, 'name') ?? '');
    } else if (
      local === 'bookmark' ||
      local === 'bookmark-start' ||
      local === 'bookmark-end' ||
      local === 'soft-page-break' ||
      local === 'tracked-changes' ||
      local === 'change' ||
      local === 'change-start' ||
      local === 'change-end'
    ) {
      // Markers with no text of their own.
    } else {
      // Fields (page numbers, dates, references) and other wrappers: keep their text.
      readInline(ctx, child, props, out, link);
    }
  }
}

/** Text of the `text:p`s under a node, one line each. */
function paragraphsText(node: XmlElement): string {
  const lines: string[] = [];
  const walk = (n: XmlElement) => {
    for (const c of childElements(n)) {
      if (is(c, ODF.text, 'p') || is(c, ODF.text, 'h')) lines.push(inlineText(c));
      else if (!is(c, ODF.dc, 'creator') && !is(c, ODF.dc, 'date')) walk(c);
    }
  };
  walk(node);
  return lines.join('\n');
}

function inlineText(node: XmlNode): string {
  if (node.type === 'text' || node.type === 'cdata') return node.value.replace(/[\t\r\n ]+/g, ' ');
  if (node.type !== 'element') return '';
  if (is(node, ODF.text, 's')) return ' '.repeat(Number(attr(node, ODF.text, 'c') ?? 1) || 1);
  if (is(node, ODF.text, 'tab')) return '\t';
  if (is(node, ODF.text, 'line-break')) return '\n';
  if (is(node, ODF.text, 'note')) return '';
  return node.children.map(inlineText).join('');
}

function readImage(ctx: Context, frame: XmlElement) {
  const image = findChild(frame, ODF.draw, 'image');
  const href = image && attr(image, ODF.xlink, 'href');
  const data = href ? ctx.pkg.file(href) : undefined;
  if (!href || !data) return undefined;
  const ext = /\.([a-z0-9]+)$/i.exec(href)?.[1]?.toLowerCase() ?? '';
  const width = (toPt(attr(frame, ODF.svg, 'width')) ?? 72) * EMU_PER_PT;
  const height = (toPt(attr(frame, ODF.svg, 'height')) ?? 72) * EMU_PER_PT;
  const title = findChild(frame, ODF.svg, 'title') ?? findChild(frame, ODF.svg, 'desc');
  return {
    type: 'image' as const,
    image: {
      data,
      contentType: IMAGE_TYPES[ext] ?? 'image/png',
      width: Math.round(width),
      height: Math.round(height),
      ...(title ? { description: textContent(title) } : {}),
    },
  };
}

function readParagraph(ctx: Context, node: XmlElement, numbering?: DocxNumbering): DocxParagraph {
  const name = attr(node, ODF.text, 'style-name');
  const chain = ctx.styles.chain('paragraph', name, ctx.inStyles);
  const outline =
    attr(node, ODF.text, 'outline-level') ??
    chain.map((s) => attr(s.element, ODF.style, 'default-outline-level')).find(Boolean);
  const heading = is(node, ODF.text, 'h') || !!outline;
  const p: DocxParagraph = { type: 'paragraph', runs: [] };
  if (heading) {
    p.headingLevel = Math.min(9, Math.max(1, Number(outline) || 1));
    p.styleId = `Heading${p.headingLevel}`;
  }
  const named = chain.map((s) => NAMED_STYLES[s.name]).find(Boolean);
  if (named && !heading) p.styleId = named;
  // The family default's spacing is Writer's Normal spacing anyway, and headings take Writer's
  // heading spacing: only the remaining overrides count.
  const props = paragraphProperties(
    chain
      .filter((s) => !(heading && s.common))
      .reverse()
      .flatMap((s) => findChild(s.element, ODF.style, 'paragraph-properties') ?? []),
  );
  if (Object.keys(props).length) p.properties = props;
  if (numbering) p.numbering = numbering;
  readInline(ctx, node, inherited(ctx, 'paragraph', name, heading), p.runs);
  return p;
}

/** Each level's number format of a list style, `bullet` for bullets. */
function listLevel(ctx: Context, style: string | undefined, level: number) {
  const list = style ? ctx.styles.lists.get(style) : undefined;
  const node = list
    ? childElements(list).find((l) => Number(attr(l, ODF.text, 'level')) === level + 1)
    : undefined;
  if (!node || is(node, ODF.text, 'list-level-style-bullet')) return { format: 'bullet' };
  const format = NUM_FORMATS[attr(node, ODF.style, 'num-format') ?? ''] ?? 'bullet';
  const start = Number(attr(node, ODF.text, 'start-value') ?? 1);
  return start > 1 ? { format, start } : { format };
}

function readList(
  ctx: Context,
  list: XmlElement,
  out: DocxBlock[],
  level: number,
  style: string | undefined,
  numId: number,
) {
  const own = attr(list, ODF.text, 'style-name') ?? style;
  for (const item of childElements(list)) {
    const header = is(item, ODF.text, 'list-header');
    if (!header && !is(item, ODF.text, 'list-item')) continue;
    for (const child of childElements(item)) {
      if (is(child, ODF.text, 'list')) {
        readList(ctx, child, out, level + 1, own, numId);
      } else if (is(child, ODF.text, 'p') || is(child, ODF.text, 'h')) {
        const numbering = header ? undefined : { numId, level, ...listLevel(ctx, own, level) };
        out.push(readParagraph(ctx, child, numbering));
      } else {
        readBlocks(ctx, [child], out);
      }
    }
  }
}

function readTable(ctx: Context, table: XmlElement): DocxTable {
  const widths: number[] = [];
  const rows: DocxTable['rows'] = [];
  /** Cells still spanning down: column → rows left. */
  const spanning = new Map<number, number>();
  const readRow = (row: XmlElement, header: boolean) => {
    const cells: DocxTableCell[] = [];
    let col = 0;
    for (const cell of childElements(row)) {
      const repeat = Math.min(1024, Number(attr(cell, ODF.table, 'number-columns-repeated') ?? 1));
      for (let r = 0; r < repeat; r++) {
        if (is(cell, ODF.table, 'covered-table-cell')) {
          const left = spanning.get(col);
          if (left) {
            cells.push({ blocks: [{ type: 'paragraph', runs: [] }], vMerge: 'continue' });
            if (left > 1) spanning.set(col, left - 1);
            else spanning.delete(col);
          }
          col++;
          continue;
        }
        if (!is(cell, ODF.table, 'table-cell')) continue;
        const out: DocxTableCell = { blocks: [] };
        readBlocks(ctx, childElements(cell), out.blocks);
        if (!out.blocks.length) out.blocks.push({ type: 'paragraph', runs: [] });
        const span = Number(attr(cell, ODF.table, 'number-columns-spanned') ?? 1);
        if (span > 1) out.gridSpan = span;
        const down = Number(attr(cell, ODF.table, 'number-rows-spanned') ?? 1);
        if (down > 1) {
          out.vMerge = 'restart';
          spanning.set(col, down - 1);
        }
        cells.push(out);
        col++;
      }
    }
    rows.push(header ? { cells, header: true } : { cells });
  };
  const walk = (node: XmlElement, header: boolean) => {
    for (const child of childElements(node)) {
      if (is(child, ODF.table, 'table-column')) {
        const style = ctx.styles.get('table-column', attr(child, ODF.table, 'style-name'));
        const props = style && findChild(style.element, ODF.style, 'table-column-properties');
        const width = toPt(attr(props, ODF.style, 'column-width'));
        const repeat = Math.min(
          1024,
          Number(attr(child, ODF.table, 'number-columns-repeated') ?? 1),
        );
        for (let i = 0; i < repeat; i++) if (width) widths.push(width);
      } else if (is(child, ODF.table, 'table-row')) {
        readRow(child, header);
      } else if (
        is(child, ODF.table, 'table-header-rows') ||
        is(child, ODF.table, 'table-rows') ||
        is(child, ODF.table, 'table-row-group') ||
        is(child, ODF.table, 'table-columns') ||
        is(child, ODF.table, 'table-header-columns') ||
        is(child, ODF.table, 'table-column-group')
      ) {
        walk(child, header || is(child, ODF.table, 'table-header-rows'));
      }
    }
  };
  walk(table, false);
  const out: DocxTable = { type: 'table', rows };
  if (widths.length) out.columnWidths = widths;
  return out;
}

function readBlocks(ctx: Context, nodes: XmlElement[], out: DocxBlock[]): void {
  for (const node of nodes) {
    if (is(node, ODF.text, 'p') || is(node, ODF.text, 'h')) {
      out.push(readParagraph(ctx, node));
    } else if (is(node, ODF.text, 'list')) {
      readList(ctx, node, out, 0, undefined, ++ctx.nextList);
    } else if (is(node, ODF.table, 'table')) {
      out.push(readTable(ctx, node));
    } else if (
      is(node, ODF.text, 'section') ||
      is(node, ODF.text, 'index-body') ||
      localName(node.name).endsWith('-index') ||
      is(node, ODF.text, 'table-of-content')
    ) {
      // Sections and generated indexes: their paragraphs read like any others.
      const body = findChild(node, ODF.text, 'index-body');
      readBlocks(ctx, childElements(body ?? node), out);
    }
  }
}

function readSection(styles: OdfStyles, master: XmlElement | undefined): DocxSection | undefined {
  const layout = styles.pageLayouts.get(attr(master, ODF.style, 'page-layout-name') ?? '');
  const props = layout && findChild(layout, ODF.style, 'page-layout-properties');
  const width = toPt(attr(props, ODF.fo, 'page-width'));
  const height = toPt(attr(props, ODF.fo, 'page-height'));
  if (!props || !width || !height) return undefined;
  const margin = (side: string) => toPt(attr(props, ODF.fo, `margin-${side}`)) ?? 72;
  return {
    pageWidth: width,
    pageHeight: height,
    orientation: width > height ? 'landscape' : 'portrait',
    margins: {
      top: margin('top'),
      right: margin('right'),
      bottom: margin('bottom'),
      left: margin('left'),
    },
  };
}

/** A master page's header or footer as one line with page-number tokens. */
function readHeaderFooter(
  ctx: Context,
  master: XmlElement | undefined,
  local: 'header' | 'footer',
): DocxHeaderFooter | undefined {
  const node = master && findChild(master, ODF.style, local);
  if (!node || attr(node, ODF.style, 'display') === 'false') return undefined;
  const paragraphs = childElements(node).filter((p) => is(p, ODF.text, 'p'));
  const token = (n: XmlNode): string => {
    if (n.type !== 'element') return inlineText(n);
    if (is(n, ODF.text, 'page-number')) return '{PAGE}';
    if (is(n, ODF.text, 'page-count')) return '{NUMPAGES}';
    return n.children.map(token).join('');
  };
  const text = paragraphs.map((p) => p.children.map(token).join('')).join('\n');
  if (!text.trim()) return undefined;
  const align = paragraphProperties(
    ctx.styles.properties(
      'paragraph',
      attr(paragraphs[0], ODF.text, 'style-name'),
      'paragraph-properties',
      true,
    ),
  ).align;
  const out: DocxHeaderFooter = { text };
  if (align && align !== 'justify') out.align = align;
  if (paragraphs.length > 1) out.complex = true;
  return out;
}

/** Reads an .odt into the same model as a .docx, so Writer opens both the same way. */
export function readOdt(bytes: Uint8Array): DocxDocument {
  const pkg = readOdfPackage(bytes, MIMETYPES.odt);
  const styles = new OdfStyles(pkg);
  const ctx: Context = {
    pkg,
    styles,
    footnotes: [],
    comments: [],
    open: new Map(),
    point: [],
    nextList: 0,
    inStyles: false,
  };
  const body = findChild(pkg.content, ODF.office, 'body');
  const text = body && findChild(body, ODF.office, 'text');
  const blocks: DocxBlock[] = [];
  if (text) readBlocks(ctx, childElements(text), blocks);
  const master =
    styles.masterPages.find((m) => attr(m, ODF.style, 'name') === 'Standard') ??
    styles.masterPages[0];
  const doc: DocxDocument = { blocks, coreProperties: readMeta(pkg.meta) };
  const section = readSection(styles, master);
  if (section) doc.section = section;
  const headerCtx = { ...ctx, inStyles: true };
  const header = readHeaderFooter(headerCtx, master, 'header');
  const footer = readHeaderFooter(headerCtx, master, 'footer');
  if (header) doc.header = header;
  if (footer) doc.footer = footer;
  if (ctx.comments.length) doc.comments = ctx.comments;
  if (ctx.footnotes.length) doc.footnotes = ctx.footnotes;
  return doc;
}
