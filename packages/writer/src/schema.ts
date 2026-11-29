import {
  Schema,
  type Attrs,
  type DOMOutputSpec,
  type MarkSpec,
  type Node,
  type NodeSpec,
} from 'prosemirror-model';
import { tableNodes } from 'prosemirror-tables';
import { cssFontFamily, LINE_HEIGHT_FACTOR, paragraphStyle } from './styles';

export type Alignment = 'left' | 'center' | 'right' | 'justify';

/** Page setup lives on the doc node so it is undoable and saved with the document. */
export interface PageAttrs {
  pageWidth: number;
  pageHeight: number;
  marginTop: number;
  marginRight: number;
  marginBottom: number;
  marginLeft: number;
}

/**
 * A page header or footer: plain text, one line per paragraph, with `{PAGE}` and `{NUMPAGES}`
 * for page numbers. `complex` means the original had pictures, tables or other fields that
 * this text doesn't hold; it is kept as-is unless edited.
 */
export interface HeaderFooter {
  text: string;
  align?: 'left' | 'center' | 'right';
  complex?: boolean;
}

/** A review comment; the `comment` marks with its id anchor it in the text. */
export interface Comment {
  id: number;
  author: string;
  initials?: string;
  /** ISO 8601 date-time. */
  date?: string;
  text: string;
}

/** Header/footer text for one page, with page-number fields filled in. */
export function fillPageFields(text: string, page: number, pages: number): string {
  return text.replaceAll('{PAGE}', String(page)).replaceAll('{NUMPAGES}', String(pages));
}

export const LETTER = { width: 612, height: 792 };
export const A4 = { width: 595.28, height: 841.89 };

export const DEFAULT_PAGE: PageAttrs = {
  pageWidth: LETTER.width,
  pageHeight: LETTER.height,
  marginTop: 72,
  marginRight: 72,
  marginBottom: 72,
  marginLeft: 72,
};

/**
 * Paragraph attributes. `null` means "use the paragraph style's value", which is what keeps a
 * restyled paragraph consistent and what the docx writer leaves out as direct formatting.
 * `firstLine` is negative for a hanging indent. Lengths are points.
 */
export interface ParagraphAttrs {
  style: string;
  align: Alignment | null;
  indentLeft: number | null;
  indentRight: number | null;
  firstLine: number | null;
  spaceBefore: number | null;
  spaceAfter: number | null;
  lineSpacing: number | null;
}

/** Points to CSS (CSS `pt` is exact: 1pt = 4/3 px). */
const pt = (value: number) => `${Math.round(value * 100) / 100}pt`;

/** Resolved paragraph formatting: style values with direct attributes applied. */
export function resolveParagraph(attrs: Attrs) {
  const a = attrs as ParagraphAttrs;
  const style = paragraphStyle(a.style);
  return {
    style,
    align: a.align ?? style.align ?? 'left',
    indentLeft: a.indentLeft ?? style.indentLeft ?? 0,
    indentRight: a.indentRight ?? style.indentRight ?? 0,
    firstLine: a.firstLine ?? 0,
    spaceBefore: a.spaceBefore ?? style.spaceBefore,
    spaceAfter: a.spaceAfter ?? style.spaceAfter,
    lineSpacing: a.lineSpacing ?? style.lineSpacing,
  };
}

/** Inline CSS for a paragraph. Spacing uses padding, which (like Word) does not collapse. */
export function paragraphCss(attrs: Attrs): string {
  const r = resolveParagraph(attrs);
  const css = [
    `font-size:${pt(r.style.fontSize)}`,
    `line-height:${Math.round(r.lineSpacing * LINE_HEIGHT_FACTOR * 1000) / 1000}`,
    `padding-top:${pt(r.spaceBefore)}`,
    `padding-bottom:${pt(r.spaceAfter)}`,
    `text-align:${r.align}`,
  ];
  if (r.style.fontFamily) css.push(`font-family:${cssFontFamily(r.style.fontFamily)}`);
  if (r.style.bold) css.push('font-weight:bold');
  if (r.style.italic) css.push('font-style:italic');
  if (r.style.color) css.push(`color:${r.style.color}`);
  // Clamped so an indent from another app can never push text off the page.
  if (r.indentLeft) css.push(`margin-left:min(${pt(r.indentLeft)},calc(100% - 72pt))`);
  if (r.indentRight) css.push(`margin-right:min(${pt(r.indentRight)},calc(100% - 72pt))`);
  if (r.firstLine) css.push(`text-indent:${pt(r.firstLine)}`);
  return css.join(';');
}

/** Parses a CSS length into points (pt, px, in, cm, mm, em relative to 11pt). */
export function parseLength(value: string | undefined | null): number | null {
  if (!value) return null;
  const m = /^(-?[\d.]+)(pt|px|in|cm|mm|em)?$/.exec(value.trim());
  if (!m) return null;
  const n = Number(m[1]);
  if (!Number.isFinite(n)) return null;
  switch (m[2]) {
    case 'px':
      return n * 0.75;
    case 'in':
      return n * 72;
    case 'cm':
      return (n / 2.54) * 72;
    case 'mm':
      return (n / 25.4) * 72;
    case 'em':
      return n * 11;
    default:
      return n;
  }
}

/** Normalises `rgb(r, g, b)` and `#abc` colours to `#RRGGBB`; other values pass through. */
export function normalizeColor(value: string): string {
  const v = value.trim();
  const rgb = /^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i.exec(v);
  if (rgb) {
    return (
      '#' +
      [rgb[1], rgb[2], rgb[3]]
        .map((c) => Math.min(255, Number(c)).toString(16).padStart(2, '0'))
        .join('')
        .toUpperCase()
    );
  }
  const short = /^#([0-9a-f])([0-9a-f])([0-9a-f])$/i.exec(v);
  if (short)
    return `#${short[1]}${short[1]}${short[2]}${short[2]}${short[3]}${short[3]}`.toUpperCase();
  return /^#[0-9a-f]{6}$/i.test(v) ? v.toUpperCase() : v;
}

const ALIGNMENTS = new Set(['left', 'center', 'right', 'justify']);

function paragraphAttrsFromDom(dom: HTMLElement, style: string): Partial<ParagraphAttrs> {
  const align = dom.style.textAlign;
  const indent = parseLength(dom.style.textIndent);
  return {
    style,
    align: ALIGNMENTS.has(align) ? (align as Alignment) : null,
    indentLeft: parseLength(dom.style.marginLeft),
    indentRight: parseLength(dom.style.marginRight),
    firstLine: indent ? indent : null,
  };
}

const paragraph: NodeSpec = {
  group: 'block',
  content: 'inline*',
  attrs: {
    style: { default: 'Normal' },
    align: { default: null },
    indentLeft: { default: null },
    indentRight: { default: null },
    firstLine: { default: null },
    spaceBefore: { default: null },
    spaceAfter: { default: null },
    lineSpacing: { default: null },
    /** Index of the docx body paragraph this was read from; lets unchanged ones save verbatim. */
    src: { default: null },
  },
  parseDOM: [
    {
      tag: 'p',
      getAttrs: (dom) => {
        const el = dom as HTMLElement;
        const style = el.getAttribute('data-style') ?? 'Normal';
        return { ...paragraphAttrsFromDom(el, style), ...dataAttrs(el) };
      },
    },
    ...[1, 2, 3, 4, 5, 6].map((level) => ({
      tag: `h${level}`,
      getAttrs: (dom: HTMLElement) =>
        paragraphAttrsFromDom(
          dom,
          level === 1 && dom.classList.contains('title') ? 'Title' : `Heading${Math.min(level, 3)}`,
        ),
    })),
  ],
  toDOM: (node) => {
    const attrs: Record<string, string> = {
      class: `wd-p wd-style-${node.attrs.style}`,
      style: paragraphCss(node.attrs),
    };
    if (node.attrs.style !== 'Normal') attrs['data-style'] = node.attrs.style;
    for (const key of ['spaceBefore', 'spaceAfter', 'lineSpacing'] as const) {
      if (node.attrs[key] !== null) attrs[`data-${key.toLowerCase()}`] = String(node.attrs[key]);
    }
    return ['p', attrs, 0];
  },
};

/** Round-trips spacing attributes through copy/paste inside Workdeck. */
function dataAttrs(el: HTMLElement): Partial<ParagraphAttrs> {
  const out: Partial<ParagraphAttrs> = {};
  const num = (name: string) => {
    const v = el.getAttribute(name);
    return v === null || !Number.isFinite(Number(v)) ? null : Number(v);
  };
  const before = num('data-spacebefore');
  const after = num('data-spaceafter');
  const line = num('data-linespacing');
  if (before !== null) out.spaceBefore = before;
  if (after !== null) out.spaceAfter = after;
  if (line !== null) out.lineSpacing = line;
  return out;
}

const table = tableNodes({ tableGroup: 'block', cellContent: 'block+', cellAttributes: {} });
// Like a paragraph's `src`: where in the docx body the table came from.
table.table = { ...table.table, attrs: { ...table.table!.attrs, src: { default: null } } };

const nodes: Record<string, NodeSpec> = {
  doc: {
    content: 'block+',
    attrs: {
      ...Object.fromEntries(Object.entries(DEFAULT_PAGE).map(([k, v]) => [k, { default: v }])),
      header: { default: null },
      footer: { default: null },
      /** Comment[], in no particular order. Replaced, never mutated. */
      comments: { default: [] },
      /** Track Changes is on: edits are recorded as insertion and deletion marks. */
      trackChanges: { default: false },
    },
  },
  paragraph,
  // Table of contents: generated TOC1-3 paragraphs, replaced as a whole by "Update Table".
  toc: {
    group: 'block',
    content: 'paragraph+',
    isolating: true,
    parseDOM: [{ tag: 'div.wd-toc' }],
    toDOM: () => ['div', { class: 'wd-toc' }, 0],
  },
  bullet_list: {
    group: 'block',
    content: 'list_item+',
    // The docx list (numId) this came from, so edited items keep their original numbering.
    attrs: { numId: { default: null } },
    parseDOM: [{ tag: 'ul' }],
    toDOM: () => ['ul', { class: 'wd-list' }, 0],
  },
  ordered_list: {
    group: 'block',
    content: 'list_item+',
    attrs: { order: { default: 1 }, numId: { default: null } },
    parseDOM: [
      {
        tag: 'ol',
        getAttrs: (dom) => ({
          order: Number((dom as HTMLElement).getAttribute('start') ?? 1) || 1,
        }),
      },
    ],
    toDOM: (node) =>
      node.attrs.order === 1
        ? ['ol', { class: 'wd-list' }, 0]
        : ['ol', { class: 'wd-list', start: node.attrs.order }, 0],
  },
  list_item: {
    content: 'paragraph block*',
    defining: true,
    parseDOM: [{ tag: 'li' }],
    toDOM: () => ['li', 0],
  },
  ...table,
  page_break: {
    group: 'block',
    atom: true,
    // Like a paragraph's `src`: the docx paragraph this break was split from.
    attrs: { src: { default: null } },
    selectable: true,
    parseDOM: [
      { tag: 'div.wd-page-break' },
      {
        tag: 'br',
        getAttrs: (dom) =>
          /page-break-before:\s*always/i.test((dom as HTMLElement).getAttribute('style') ?? '')
            ? null
            : false,
      },
    ],
    toDOM: (): DOMOutputSpec => [
      'div',
      { class: 'wd-page-break', contenteditable: 'false' },
      ['span', 'Page Break'],
    ],
  },
  text: { group: 'inline' },
  /**
   * A footnote reference; the note's text travels with it. Numbers come from document order (a
   * CSS counter on screen). `id` is the docx footnote id, null for new or pasted notes.
   */
  footnote: {
    inline: true,
    group: 'inline',
    atom: true,
    selectable: true,
    attrs: { id: { default: null }, text: { default: '' } },
    parseDOM: [
      {
        tag: 'sup.wd-footnote-ref',
        getAttrs: (dom) => ({ text: (dom as HTMLElement).dataset.text ?? '' }),
      },
    ],
    toDOM: (node) => ['sup', { class: 'wd-footnote-ref', 'data-text': node.attrs.text }],
  },
  /** A mail merge field, shown as «name» and filled from the recipient list when merging. */
  merge_field: {
    inline: true,
    group: 'inline',
    atom: true,
    selectable: true,
    attrs: { name: { default: '' } },
    parseDOM: [
      {
        tag: 'span.wd-merge-field',
        getAttrs: (dom) => ({ name: (dom as HTMLElement).dataset.name ?? '' }),
      },
    ],
    toDOM: (node) => [
      'span',
      { class: 'wd-merge-field', 'data-name': node.attrs.name },
      `«${node.attrs.name as string}»`,
    ],
  },
  image: {
    inline: true,
    group: 'inline',
    atom: true,
    draggable: true,
    attrs: {
      src: {},
      /** Points. */
      width: { default: 72 },
      height: { default: 72 },
      alt: { default: '' },
    },
    parseDOM: [
      {
        tag: 'img[src]',
        getAttrs: (dom) => {
          const el = dom as HTMLImageElement;
          const width =
            parseLength(el.style.width) ?? (Number(el.getAttribute('width')) || 96) * 0.75;
          const height =
            parseLength(el.style.height) ?? (Number(el.getAttribute('height')) || 96) * 0.75;
          return { src: el.getAttribute('src'), alt: el.getAttribute('alt') ?? '', width, height };
        },
      },
    ],
    toDOM: (node) => [
      'img',
      {
        src: node.attrs.src,
        alt: node.attrs.alt,
        class: 'wd-image',
        style: `width:${pt(node.attrs.width)};height:${pt(node.attrs.height)}`,
      },
    ],
  },
  hard_break: {
    inline: true,
    group: 'inline',
    selectable: false,
    parseDOM: [{ tag: 'br' }],
    toDOM: () => ['br'],
  },
};

/** A tracked change's author and date (ISO 8601), shown on hover. */
const changeMark = (tag: 'ins' | 'del'): MarkSpec => ({
  attrs: { author: { default: '' }, date: { default: null } },
  inclusive: false,
  excludes: 'insertion deletion',
  toDOM: (mark) => [
    tag,
    {
      class: `wd-${tag}`,
      title: `${tag === 'ins' ? 'Inserted' : 'Deleted'} by ${mark.attrs.author}`,
    },
    0,
  ],
});

const marks: Record<string, MarkSpec> = {
  /** Tracked insertion. Not parsed from HTML: pasted text is plain new text. */
  insertion: changeMark('ins'),
  /** Tracked deletion: the text stays, struck through, until accepted. */
  deletion: changeMark('del'),
  /**
   * Text a comment is about. Overlapping comments are separate marks. Not parsed from HTML, so
   * pasted text never points at a comment this document doesn't have.
   */
  comment: {
    attrs: { id: {} },
    excludes: '',
    inclusive: false,
    toDOM: (mark) => ['span', { class: 'wd-comment', 'data-comment': String(mark.attrs.id) }, 0],
  },
  /** A table of contents entry's page number, right-aligned after a dotted leader. */
  toc_page: {
    inclusive: false,
    parseDOM: [{ tag: 'span.wd-toc-page' }],
    toDOM: () => ['span', { class: 'wd-toc-page' }, 0],
  },
  link: {
    attrs: { href: {} },
    inclusive: false,
    parseDOM: [
      { tag: 'a[href]', getAttrs: (dom) => ({ href: (dom as HTMLElement).getAttribute('href') }) },
    ],
    toDOM: (mark) => ['a', { href: mark.attrs.href, title: mark.attrs.href, class: 'wd-link' }, 0],
  },
  bold: {
    parseDOM: [
      { tag: 'strong' },
      {
        tag: 'b',
        getAttrs: (dom) => (dom as HTMLElement).style.fontWeight !== 'normal' && null,
      },
      { style: 'font-weight=400', clearMark: (m) => m.type.name === 'bold' },
      {
        style: 'font-weight',
        getAttrs: (value) => /^(bold(er)?|[6-9]\d{2,})$/.test(value as string) && null,
      },
    ],
    toDOM: () => ['strong', 0],
  },
  italic: {
    parseDOM: [
      { tag: 'i' },
      { tag: 'em' },
      { style: 'font-style=italic' },
      { style: 'font-style=normal', clearMark: (m) => m.type.name === 'italic' },
    ],
    toDOM: () => ['em', 0],
  },
  underline: {
    attrs: { style: { default: 'single' } },
    parseDOM: [{ tag: 'u' }, { style: 'text-decoration=underline' }],
    toDOM: () => ['u', 0],
  },
  strike: {
    parseDOM: [
      { tag: 's' },
      { tag: 'del' },
      { tag: 'strike' },
      { style: 'text-decoration=line-through' },
    ],
    toDOM: () => ['s', 0],
  },
  subscript: {
    excludes: 'subscript superscript',
    parseDOM: [{ tag: 'sub' }, { style: 'vertical-align=sub' }],
    toDOM: () => ['sub', 0],
  },
  superscript: {
    excludes: 'subscript superscript',
    parseDOM: [{ tag: 'sup' }, { style: 'vertical-align=super' }],
    toDOM: () => ['sup', 0],
  },
  font_family: {
    attrs: { family: {} },
    parseDOM: [
      {
        style: 'font-family',
        getAttrs: (value) => {
          const first = (value as string)
            .split(',')[0]
            ?.trim()
            .replace(/^["']|["']$/g, '');
          return first ? { family: first } : false;
        },
      },
    ],
    toDOM: (mark) => ['span', { style: `font-family:${cssFontFamily(mark.attrs.family)}` }, 0],
  },
  font_size: {
    attrs: { size: {} },
    parseDOM: [
      {
        style: 'font-size',
        getAttrs: (value) => {
          const size = parseLength(value as string);
          return size && size > 0 ? { size: Math.round(size * 2) / 2 } : false;
        },
      },
    ],
    toDOM: (mark) => ['span', { style: `font-size:${pt(mark.attrs.size)}` }, 0],
  },
  text_color: {
    attrs: { color: {} },
    parseDOM: [
      {
        style: 'color',
        getAttrs: (value) => (value ? { color: normalizeColor(value as string) } : false),
      },
    ],
    toDOM: (mark) => ['span', { style: `color:${mark.attrs.color}` }, 0],
  },
  highlight: {
    attrs: { color: { default: '#FFFF00' } },
    parseDOM: [
      {
        tag: 'mark',
        getAttrs: (dom) => {
          const bg = (dom as HTMLElement).style.backgroundColor;
          return { color: bg ? normalizeColor(bg) : '#FFFF00' };
        },
      },
      {
        style: 'background-color',
        getAttrs: (value) =>
          value && value !== 'transparent' ? { color: normalizeColor(value as string) } : false,
      },
    ],
    toDOM: (mark) => ['mark', { style: `background-color:${mark.attrs.color}` }, 0],
  },
};

export const schema = new Schema({ nodes, marks });

export type NodeName = keyof typeof nodes;

/** Page setup of a document. */
export function pageOf(doc: Node): PageAttrs {
  return doc.attrs as PageAttrs;
}
