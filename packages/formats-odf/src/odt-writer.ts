import {
  el,
  type ChildInput,
  type DocxBlock,
  type DocxComment,
  type DocxHeaderFooter,
  type DocxParagraph,
  type DocxRun,
  type DocxTable,
  type DocxWriteInput,
  type ParagraphProperties,
  type RunProperties,
  type XmlElement,
} from '@workdeck/formats-ooxml';
import { metaXml, MIMETYPES, ODF_XMLNS, writeOdfPackage, type OdfExtraFile } from './package';

const pt = (n: number) => `${Math.round(n * 100) / 100}pt`;
const EMU_PER_PT = 12700;

const HEADINGS: { size: number; color: string }[] = [
  { size: 16, color: '2F5496' },
  { size: 13, color: '2F5496' },
  { size: 12, color: '1F3763' },
  { size: 11, color: '2F5496' },
  { size: 11, color: '2F5496' },
  { size: 11, color: '1F3763' },
];

const NAMED: Record<string, string> = { Title: 'Title', Quote: 'Quotations', Subtitle: 'Subtitle' };

const NUM_FORMATS: Record<string, string> = {
  decimal: '1',
  lowerLetter: 'a',
  upperLetter: 'A',
  lowerRoman: 'i',
  upperRoman: 'I',
};

const EXTENSIONS: Record<string, string> = {
  'image/png': 'png',
  'image/jpeg': 'jpg',
  'image/gif': 'gif',
  'image/bmp': 'bmp',
  'image/svg+xml': 'svg',
  'image/webp': 'webp',
};

/** Hands out automatic style names, one per distinct set of properties. */
class AutoStyles {
  readonly elements: XmlElement[] = [];
  private readonly names = new Map<string, string>();
  constructor(private readonly prefix: string) {}

  name(key: unknown, build: (name: string) => XmlElement): string {
    const k = JSON.stringify(key);
    let name = this.names.get(k);
    if (!name) {
      name = `${this.prefix}${this.names.size + 1}`;
      this.names.set(k, name);
      this.elements.push(build(name));
    }
    return name;
  }
}

interface Context {
  paragraphs: AutoStyles;
  texts: AutoStyles;
  tables: AutoStyles;
  lists: AutoStyles;
  fonts: Set<string>;
  files: OdfExtraFile[];
  footnotes: Map<number, string>;
  comments: Map<number, DocxComment>;
  /** Comment id → number of its runs not yet written. */
  remaining: Map<number, number>;
  started: Set<number>;
  tableCount: number;
}

function textProps(p: RunProperties, fonts: Set<string>): XmlElement {
  if (p.font) fonts.add(p.font);
  const position =
    p.vertAlign === 'superscript'
      ? 'super 58%'
      : p.vertAlign === 'subscript'
        ? 'sub 58%'
        : undefined;
  return el('style:text-properties', {
    'fo:font-weight': p.bold ? 'bold' : undefined,
    'style:font-weight-asian': p.bold ? 'bold' : undefined,
    'fo:font-style': p.italic ? 'italic' : undefined,
    'style:text-underline-style': p.underline && p.underline !== 'none' ? 'solid' : undefined,
    'style:text-underline-type': p.underline === 'double' ? 'double' : undefined,
    'style:text-underline-width': p.underline && p.underline !== 'none' ? 'auto' : undefined,
    'style:text-underline-color': p.underline && p.underline !== 'none' ? 'font-color' : undefined,
    'style:text-line-through-style': p.strike ? 'solid' : undefined,
    'fo:font-size': p.fontSize ? pt(p.fontSize) : undefined,
    'style:font-name': p.font,
    'fo:color': p.color && p.color !== 'auto' ? `#${p.color}` : undefined,
    'style:text-position': position,
    'fo:background-color': p.shading ? `#${p.shading}` : undefined,
  });
}

function paragraphProps(p: ParagraphProperties, breakAfter: boolean): XmlElement {
  const spacing = p.lineSpacing;
  return el('style:paragraph-properties', {
    'fo:text-align': p.align === 'left' ? 'start' : p.align === 'right' ? 'end' : p.align,
    'fo:margin-left': p.indentLeft !== undefined ? pt(p.indentLeft) : undefined,
    'fo:margin-right': p.indentRight !== undefined ? pt(p.indentRight) : undefined,
    'fo:text-indent': p.firstLine ? pt(p.firstLine) : p.hanging ? pt(-p.hanging) : undefined,
    'fo:margin-top': p.spaceBefore !== undefined ? pt(p.spaceBefore) : undefined,
    'fo:margin-bottom': p.spaceAfter !== undefined ? pt(p.spaceAfter) : undefined,
    'fo:line-height':
      spacing?.rule === 'auto'
        ? `${Math.round(spacing.value * 100)}%`
        : spacing?.rule === 'exact'
          ? pt(spacing.value)
          : undefined,
    'style:line-height-at-least': spacing?.rule === 'atLeast' ? pt(spacing.value) : undefined,
    'fo:break-before': p.pageBreakBefore ? 'page' : undefined,
    // shortcut: a page break inside a paragraph is written as a break after the whole paragraph.
    'fo:break-after': breakAfter ? 'page' : undefined,
    'fo:keep-with-next': p.keepNext ? 'always' : undefined,
  });
}

/** Text with runs of spaces as `text:s`, as ODF collapses white space. */
function spaced(text: string): ChildInput[] {
  const out: ChildInput[] = [];
  for (const part of text.split(/( {2,})/)) {
    if (!part) continue;
    if (/^ {2,}$/.test(part)) out.push(' ', el('text:s', { 'text:c': part.length - 1 }));
    else out.push(part);
  }
  return out;
}

function runContent(ctx: Context, run: DocxRun): ChildInput[] {
  const out: ChildInput[] = [];
  for (const c of run.content) {
    if (c.type === 'text') out.push(...spaced(c.text));
    else if (c.type === 'tab') out.push(el('text:tab'));
    // shortcut: merge fields are written as «name» text; ODF database fields are not used.
    else if (c.type === 'mergeField') out.push(`«${c.name}»`);
    else if (c.type === 'break') {
      if (c.kind !== 'page') out.push(el('text:line-break'));
    } else if (c.type === 'footnote') {
      const text = ctx.footnotes.get(c.id) ?? '';
      out.push(
        el(
          'text:note',
          { 'text:id': `ftn${c.id}`, 'text:note-class': 'footnote' },
          el('text:note-citation', {}, String(c.id)),
          el(
            'text:note-body',
            {},
            text
              .split('\n')
              .map((line) => el('text:p', { 'text:style-name': 'Footnote' }, spaced(line))),
          ),
        ),
      );
    } else if (c.type === 'image') {
      const ext = EXTENSIONS[c.image.contentType] ?? 'png';
      const path = `Pictures/image${ctx.files.length + 1}.${ext}`;
      ctx.files.push({ path, data: c.image.data, mediaType: c.image.contentType });
      out.push(
        el(
          'draw:frame',
          {
            'draw:name': `Image${ctx.files.length}`,
            'text:anchor-type': 'as-char',
            'svg:width': pt(c.image.width / EMU_PER_PT),
            'svg:height': pt(c.image.height / EMU_PER_PT),
          },
          el('draw:image', {
            'xlink:href': path,
            'xlink:type': 'simple',
            'xlink:show': 'embed',
            'xlink:actuate': 'onLoad',
          }),
          c.image.description && el('svg:desc', {}, c.image.description),
        ),
      );
    }
  }
  return out;
}

function annotation(comment: DocxComment): XmlElement {
  return el(
    'office:annotation',
    { 'office:name': `comment${comment.id}` },
    el('dc:creator', {}, comment.author),
    comment.date && el('dc:date', {}, comment.date.replace(/Z$/, '')),
    comment.text.split('\n').map((line) => el('text:p', {}, spaced(line))),
  );
}

function runsXml(ctx: Context, runs: DocxRun[]): ChildInput[] {
  const out: ChildInput[] = [];
  for (const run of runs) {
    // shortcut: tracked changes are written accepted (deletions left out), not as ODF changes.
    if (run.revision?.kind === 'delete') {
      for (const id of run.comments ?? []) ctx.remaining.set(id, (ctx.remaining.get(id) ?? 1) - 1);
      continue;
    }
    for (const id of run.comments ?? []) {
      const comment = ctx.comments.get(id);
      if (comment && !ctx.started.has(id)) {
        ctx.started.add(id);
        out.push(annotation(comment));
      }
    }
    const content = runContent(ctx, run);
    const props = { ...run.properties };
    let node: ChildInput[] = content;
    if (Object.keys(props).length) {
      const name = ctx.texts.name(props, (n) =>
        el('style:style', { 'style:name': n, 'style:family': 'text' }, textProps(props, ctx.fonts)),
      );
      node = [el('text:span', { 'text:style-name': name }, content)];
    }
    if (run.link) {
      node = [el('text:a', { 'xlink:type': 'simple', 'xlink:href': run.link }, node)];
    }
    out.push(...node);
    for (const id of run.comments ?? []) {
      const left = (ctx.remaining.get(id) ?? 1) - 1;
      ctx.remaining.set(id, left);
      if (left === 0 && ctx.started.has(id))
        out.push(el('office:annotation-end', { 'office:name': `comment${id}` }));
    }
  }
  return out;
}

function paragraphXml(ctx: Context, p: DocxParagraph): XmlElement {
  const heading =
    p.headingLevel ?? (Number(/^Heading(\d)$/.exec(p.styleId ?? '')?.[1]) || undefined);
  const parent = heading
    ? `Heading_20_${Math.min(heading, 6)}`
    : (NAMED[p.styleId ?? ''] ?? 'Standard');
  const breakAfter = p.runs.some((r) =>
    r.content.some((c) => c.type === 'break' && c.kind === 'page'),
  );
  const props = p.properties ?? {};
  const style =
    Object.keys(props).length || breakAfter
      ? ctx.paragraphs.name({ parent, props, breakAfter }, (n) =>
          el(
            'style:style',
            { 'style:name': n, 'style:family': 'paragraph', 'style:parent-style-name': parent },
            paragraphProps(props, breakAfter),
          ),
        )
      : parent;
  const children = runsXml(ctx, p.runs);
  return heading
    ? el('text:h', { 'text:style-name': style, 'text:outline-level': heading }, children)
    : el('text:p', { 'text:style-name': style }, children);
}

/** A list style for a list id, with each level's bullet or number format. */
function listStyle(ctx: Context, levels: Map<number, { format?: string; start?: number }>): string {
  const key = [...levels].sort((a, b) => a[0] - b[0]);
  return ctx.lists.name(key, (name) =>
    el(
      'text:list-style',
      { 'style:name': name },
      Array.from({ length: 9 }, (_, level) => {
        const spec = levels.get(level);
        const indent = pt(36 * (level + 1));
        const position = el(
          'style:list-level-properties',
          { 'text:list-level-position-and-space-mode': 'label-alignment' },
          el('style:list-level-label-alignment', {
            'text:label-followed-by': 'listtab',
            'fo:text-indent': pt(-18),
            'fo:margin-left': indent,
          }),
        );
        const numbered = spec?.format && NUM_FORMATS[spec.format];
        return numbered
          ? el(
              'text:list-level-style-number',
              {
                'text:level': level + 1,
                'style:num-format': numbered,
                'style:num-suffix': '.',
                'text:start-value': spec?.start && spec.start > 1 ? spec.start : undefined,
              },
              position,
            )
          : el(
              'text:list-level-style-bullet',
              {
                'text:level': level + 1,
                'text:bullet-char': level % 3 === 1 ? '◦' : level % 3 === 2 ? '▪' : '•',
              },
              position,
            );
      }),
    ),
  );
}

/** Consecutive numbered paragraphs of one list, nested by level. */
function listXml(ctx: Context, items: DocxParagraph[]): XmlElement {
  const levels = new Map<number, { format?: string; start?: number }>();
  for (const p of items) {
    const n = p.numbering!;
    if (!levels.has(n.level)) levels.set(n.level, { format: n.format, start: n.start });
  }
  const style = listStyle(ctx, levels);
  const build = (i: number, level: number): [XmlElement, number] => {
    const list = el('text:list', level === 0 ? { 'text:style-name': style } : {});
    while (i < items.length && items[i]!.numbering!.level >= level) {
      const item = el('text:list-item');
      if (items[i]!.numbering!.level === level) item.children.push(paragraphXml(ctx, items[i++]!));
      if (i < items.length && items[i]!.numbering!.level > level) {
        const [sub, next] = build(i, level + 1);
        item.children.push(sub);
        i = next;
      }
      list.children.push(item);
    }
    return [list, i];
  };
  return build(0, 0)[0];
}

function tableXml(ctx: Context, table: DocxTable, width: number): XmlElement {
  const columns = Math.max(
    1,
    ...table.rows.map((r) => r.cells.reduce((n, c) => n + (c.gridSpan ?? 1), 0)),
  );
  const widths =
    table.columnWidths?.length === columns
      ? table.columnWidths
      : Array.from({ length: columns }, () => width / columns);
  const name = `Table${++ctx.tableCount}`;
  const tableStyle = ctx.tables.name({ table: widths.reduce((a, b) => a + b, 0) }, (n) =>
    el(
      'style:style',
      { 'style:name': n, 'style:family': 'table' },
      el('style:table-properties', {
        'style:width': pt(widths.reduce((a, b) => a + b, 0)),
        'table:align': 'left',
      }),
    ),
  );
  const cellStyle = ctx.tables.name('cell', (n) =>
    el(
      'style:style',
      { 'style:name': n, 'style:family': 'table-cell' },
      el('style:table-cell-properties', {
        'fo:border': '0.5pt solid #000000',
        'fo:padding': '0.075in',
      }),
    ),
  );
  // Grid position of every cell, so vertical merges can count the rows they cover.
  const grid = table.rows.map((row) => {
    let col = 0;
    return row.cells.map((cell) => {
      const at = col;
      col += cell.gridSpan ?? 1;
      return at;
    });
  });
  const rowsDown = (r: number, col: number) => {
    let n = 1;
    for (let k = r + 1; k < table.rows.length; k++) {
      const i = grid[k]!.indexOf(col);
      if (i < 0 || table.rows[k]!.cells[i]!.vMerge !== 'continue') break;
      n++;
    }
    return n;
  };
  const rowXml = (r: number) =>
    el(
      'table:table-row',
      {},
      table.rows[r]!.cells.flatMap((cell, i) => {
        const span = cell.gridSpan ?? 1;
        const covered = Array.from({ length: span - 1 }, () => el('table:covered-table-cell'));
        if (cell.vMerge === 'continue') {
          return [el('table:covered-table-cell'), ...covered];
        }
        const down = cell.vMerge === 'restart' ? rowsDown(r, grid[r]![i]!) : 1;
        return [
          el(
            'table:table-cell',
            {
              'table:style-name': cellStyle,
              'office:value-type': 'string',
              'table:number-columns-spanned': span > 1 ? span : undefined,
              'table:number-rows-spanned': down > 1 ? down : undefined,
            },
            blocksXml(ctx, cell.blocks, widths[grid[r]![i]!] ?? width),
          ),
          ...covered,
        ];
      }),
    );
  const header = table.rows.findIndex((r) => !r.header);
  const headerCount = header < 0 ? table.rows.length : header;
  return el(
    'table:table',
    { 'table:name': name, 'table:style-name': tableStyle },
    // Without widths in the model, columns share the width (no fixed sizes to read back).
    !table.columnWidths?.length &&
      el('table:table-column', { 'table:number-columns-repeated': columns }),
    !!table.columnWidths?.length &&
      widths.map((w) =>
        el('table:table-column', {
          'table:style-name': ctx.tables.name({ column: w }, (n) =>
            el(
              'style:style',
              { 'style:name': n, 'style:family': 'table-column' },
              el('style:table-column-properties', { 'style:column-width': pt(w) }),
            ),
          ),
        }),
      ),
    headerCount > 0 &&
      el(
        'table:table-header-rows',
        {},
        Array.from({ length: headerCount }, (_, r) => rowXml(r)),
      ),
    Array.from({ length: table.rows.length - headerCount }, (_, k) => rowXml(headerCount + k)),
  );
}

function blocksXml(ctx: Context, blocks: DocxBlock[], width: number): XmlElement[] {
  const out: XmlElement[] = [];
  for (let i = 0; i < blocks.length; i++) {
    const b = blocks[i]!;
    if (b.type === 'table') {
      out.push(tableXml(ctx, b, width));
    } else if (b.numbering) {
      const items: DocxParagraph[] = [];
      while (i < blocks.length) {
        const next = blocks[i]!;
        if (next.type !== 'paragraph' || next.numbering?.numId !== b.numbering.numId) break;
        items.push(next);
        i++;
      }
      i--;
      out.push(listXml(ctx, items));
    } else {
      out.push(paragraphXml(ctx, b));
    }
  }
  return out;
}

/** Counts each comment's runs, so its range end goes after the last one. */
function countCommentRuns(blocks: DocxBlock[], into: Map<number, number>) {
  for (const b of blocks) {
    if (b.type === 'table') {
      for (const row of b.rows) for (const cell of row.cells) countCommentRuns(cell.blocks, into);
      continue;
    }
    for (const run of b.runs)
      for (const id of run.comments ?? []) into.set(id, (into.get(id) ?? 0) + 1);
  }
}

function headerFooterXml(kind: 'header' | 'footer', hf: DocxHeaderFooter | undefined) {
  if (!hf) return undefined;
  const style = hf.align ? `MP_${hf.align}` : 'Standard';
  return el(
    `style:${kind}`,
    {},
    hf.text.split('\n').map((line) =>
      el(
        'text:p',
        { 'text:style-name': style },
        line
          .split(/(\{PAGE\}|\{NUMPAGES\})/)
          .map((part) =>
            part === '{PAGE}'
              ? el('text:page-number', { 'text:select-page': 'current' }, '1')
              : part === '{NUMPAGES}'
                ? el('text:page-count', {}, '1')
                : spaced(part),
          ),
      ),
    ),
  );
}

function fontDecls(fonts: Set<string>): XmlElement {
  return el(
    'office:font-face-decls',
    {},
    [...fonts].map((f) =>
      el('style:font-face', { 'style:name': f, 'svg:font-family': `'${f.replace(/'/g, '')}'` }),
    ),
  );
}

function commonStyles(): XmlElement {
  const text = (size: number, color?: string, bold = false) =>
    el('style:text-properties', {
      'fo:font-size': pt(size),
      'fo:color': color ? `#${color}` : undefined,
      'fo:font-weight': bold ? 'bold' : undefined,
      'style:font-name': 'Calibri Light',
    });
  const style = (name: string, display: string, ...children: ChildInput[]) =>
    el(
      'style:style',
      {
        'style:name': name,
        'style:display-name': display,
        'style:family': 'paragraph',
        'style:parent-style-name': name === 'Standard' ? undefined : 'Standard',
      },
      ...children,
    );
  return el(
    'office:styles',
    {},
    el(
      'style:default-style',
      { 'style:family': 'paragraph' },
      el('style:paragraph-properties', { 'fo:margin-bottom': pt(8), 'fo:line-height': '108%' }),
      el('style:text-properties', { 'style:font-name': 'Calibri', 'fo:font-size': '11pt' }),
    ),
    el('style:style', {
      'style:name': 'Standard',
      'style:family': 'paragraph',
      'style:class': 'text',
    }),
    HEADINGS.map((h, i) =>
      el(
        'style:style',
        {
          'style:name': `Heading_20_${i + 1}`,
          'style:display-name': `Heading ${i + 1}`,
          'style:family': 'paragraph',
          'style:parent-style-name': 'Standard',
          'style:next-style-name': 'Standard',
          'style:default-outline-level': i + 1,
          'style:class': 'text',
        },
        el('style:paragraph-properties', {
          'fo:margin-top': pt(i === 0 ? 12 : 2),
          'fo:margin-bottom': '0pt',
          'fo:keep-with-next': 'always',
        }),
        text(h.size, h.color),
      ),
    ),
    style(
      'Title',
      'Title',
      el('style:paragraph-properties', { 'fo:margin-bottom': '0pt', 'fo:line-height': '100%' }),
      text(28),
    ),
    style('Subtitle', 'Subtitle', text(11, '5A5A5A')),
    style(
      'Quotations',
      'Quotations',
      el('style:text-properties', { 'fo:font-style': 'italic', 'fo:color': '#404040' }),
    ),
    style(
      'Footnote',
      'Footnote',
      el('style:paragraph-properties', { 'fo:margin-bottom': '0pt', 'fo:line-height': '100%' }),
      el('style:text-properties', { 'fo:font-size': '10pt' }),
    ),
    (['left', 'center', 'right'] as const).map((align) =>
      style(
        `MP_${align}`,
        `Header ${align}`,
        el('style:paragraph-properties', {
          'fo:text-align': align === 'left' ? 'start' : align === 'right' ? 'end' : 'center',
          'fo:margin-bottom': '0pt',
        }),
      ),
    ),
  );
}

/** Writes the docx model Writer builds as an OpenDocument text file. */
export function writeOdt(input: DocxWriteInput): Uint8Array {
  const section = input.section ?? {
    pageWidth: 612,
    pageHeight: 792,
    margins: { top: 72, right: 72, bottom: 72, left: 72 },
  };
  const ctx: Context = {
    paragraphs: new AutoStyles('P'),
    texts: new AutoStyles('T'),
    tables: new AutoStyles('Tb'),
    lists: new AutoStyles('L'),
    fonts: new Set(['Calibri', 'Calibri Light']),
    files: [],
    footnotes: new Map((input.footnotes ?? []).map((f) => [f.id, f.text])),
    comments: new Map((input.comments ?? []).map((c) => [c.id, c])),
    remaining: new Map(),
    started: new Set(),
    tableCount: 0,
  };
  countCommentRuns(input.blocks, ctx.remaining);
  const textWidth = section.pageWidth - section.margins.left - section.margins.right;
  const body = blocksXml(ctx, input.blocks, textWidth);
  const content = el(
    'office:document-content',
    { ...ODF_XMLNS, 'office:version': '1.3' },
    fontDecls(ctx.fonts),
    el(
      'office:automatic-styles',
      {},
      ctx.paragraphs.elements,
      ctx.texts.elements,
      ctx.tables.elements,
      ctx.lists.elements,
    ),
    el(
      'office:body',
      {},
      el('office:text', {}, body.length ? body : el('text:p', { 'text:style-name': 'Standard' })),
    ),
  );
  const styles = el(
    'office:document-styles',
    { ...ODF_XMLNS, 'office:version': '1.3' },
    fontDecls(ctx.fonts),
    commonStyles(),
    el(
      'office:automatic-styles',
      {},
      el(
        'style:page-layout',
        { 'style:name': 'pm1' },
        el('style:page-layout-properties', {
          'fo:page-width': pt(section.pageWidth),
          'fo:page-height': pt(section.pageHeight),
          'style:print-orientation':
            section.pageWidth > section.pageHeight ? 'landscape' : 'portrait',
          'fo:margin-top': pt(section.margins.top),
          'fo:margin-right': pt(section.margins.right),
          'fo:margin-bottom': pt(section.margins.bottom),
          'fo:margin-left': pt(section.margins.left),
        }),
      ),
    ),
    el(
      'office:master-styles',
      {},
      el(
        'style:master-page',
        { 'style:name': 'Standard', 'style:page-layout-name': 'pm1' },
        headerFooterXml('header', input.header),
        headerFooterXml('footer', input.footer),
      ),
    ),
  );
  return writeOdfPackage(
    MIMETYPES.odt,
    { content, styles, meta: metaXml(input.coreProperties ?? {}) },
    ctx.files,
  );
}
