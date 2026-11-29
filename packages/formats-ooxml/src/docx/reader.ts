import { readCoreProperties } from '../core-properties';
import { OoxmlError } from '../errors';
import { openDocument } from '../detect';
import { ANY_NS, REL } from '../namespaces';
import type { OpcPackage } from '../opc';
import {
  findChild,
  findChildren,
  getAttributeNS,
  inNamespace,
  isElement,
  localName,
  textContent,
  type XmlElement,
} from '../xml';
import type {
  DocxBlock,
  DocxDocument,
  DocxImage,
  DocxLineSpacing,
  DocxTabStop,
  DocxNumbering,
  DocxParagraph,
  DocxRevision,
  DocxRun,
  DocxSection,
  DocxTable,
  DocxTableCell,
  DocxTableRow,
  ParagraphProperties,
  RunContent,
  RunProperties,
} from './model';
import { readComments } from './comments';
import { readFootnotes } from './footnotes';
import { readHeaderFooter, type DocxHeaderFooter } from './header-footer';
import { DEFAULT_TEXT_WIDTH_TWIPS, HIGHLIGHT_COLORS } from './shared';

const W = ANY_NS.w;
const R = ANY_NS.r;

interface StyleInfo {
  name?: string;
  basedOn?: string;
  outlineLevel?: number;
}

interface NumberingLevel {
  format?: string;
  start?: number;
}

/** numId → level → format/start, with `w:lvlOverride` applied. */
type NumberingMap = Map<number, Map<number, NumberingLevel>>;

interface ReadContext {
  pkg: OpcPackage;
  mainPart: string;
  styles: Map<string, StyleInfo>;
  numbering: NumberingMap;
  /** How many tables deep the reader is. */
  tableDepth?: number;
  /** Comments whose range has started and not yet ended. */
  openComments: Set<number>;
  /** Comments seen in the body block being read (see `DocxParagraph.commentIds`). */
  touchedComments: Set<number>;
  /** A complex field (`w:fldChar`) being read: its instruction, and whether its result follows. */
  field?: { instr: string; result: boolean; merge?: string };
}

/** The field name of a `MERGEFIELD` instruction. */
function mergeFieldName(instr: string): string | undefined {
  const m = /^\s*MERGEFIELD\s+(?:"([^"]+)"|([^\s\\]+))/i.exec(instr);
  return m ? (m[1] ?? m[2]) : undefined;
}

/** Word nests tables at most 63 deep; deeper files are malformed and would overflow the stack. */
const MAX_TABLE_DEPTH = 63;

const val = (el: XmlElement | undefined) => (el ? getAttributeNS(el, W, 'val') : undefined);

/** ST_OnOff: a toggle element is on unless its val says otherwise. */
function onOff(el: XmlElement | undefined): boolean | undefined {
  if (!el) return undefined;
  const v = val(el);
  return v === undefined || !/^(0|false|off)$/i.test(v);
}

/** A twips attribute as points, or undefined when absent or not a number. */
function twips(el: XmlElement | undefined, local: string): number | undefined {
  const raw = el && getAttributeNS(el, W, local);
  if (raw === undefined) return undefined;
  const n = Number(raw);
  return Number.isFinite(n) ? n / 20 : undefined;
}

/** First descendant element with the given local name, in any namespace. */
function findDescendant(parent: XmlElement, local: string): XmlElement | undefined {
  for (const c of parent.children) {
    if (c.type !== 'element') continue;
    if (localName(c.name) === local) return c;
    const found = findDescendant(c, local);
    if (found) return found;
  }
  return undefined;
}

function readStyles(pkg: OpcPackage, mainPart: string): Map<string, StyleInfo> {
  const styles = new Map<string, StyleInfo>();
  const part = pkg.findRelatedPart(mainPart, REL.styles);
  if (!part || !pkg.hasPart(part)) return styles;
  for (const style of pkg.readXml(part).root.children) {
    if (!isElement(style, W, 'style')) continue;
    const id = getAttributeNS(style, W, 'styleId');
    if (id === undefined) continue;
    const info: StyleInfo = {};
    const name = val(findChild(style, W, 'name'));
    const basedOn = val(findChild(style, W, 'basedOn'));
    const pPr = findChild(style, W, 'pPr');
    const outline = pPr && val(findChild(pPr, W, 'outlineLvl'));
    if (name !== undefined) info.name = name;
    if (basedOn !== undefined) info.basedOn = basedOn;
    if (outline !== undefined) info.outlineLevel = Number(outline);
    styles.set(id, info);
  }
  return styles;
}

function readLevels(parent: XmlElement, levels: Map<number, NumberingLevel>): void {
  for (const lvl of parent.children) {
    if (!isElement(lvl, W, 'lvl')) continue;
    const ilvl = Number(getAttributeNS(lvl, W, 'ilvl') ?? 0);
    const level: NumberingLevel = { ...levels.get(ilvl) };
    const format = val(findChild(lvl, W, 'numFmt'));
    const start = val(findChild(lvl, W, 'start'));
    if (format !== undefined) level.format = format;
    if (start !== undefined && Number.isFinite(Number(start))) level.start = Number(start);
    levels.set(ilvl, level);
  }
}

function readNumbering(pkg: OpcPackage, mainPart: string): NumberingMap {
  const out: NumberingMap = new Map();
  const part = pkg.findRelatedPart(mainPart, REL.numbering);
  if (!part || !pkg.hasPart(part)) return out;
  const root = pkg.readXml(part).root;
  const abstracts = new Map<string, XmlElement>();
  for (const c of root.children) {
    if (!isElement(c, W, 'abstractNum')) continue;
    const id = getAttributeNS(c, W, 'abstractNumId');
    if (id !== undefined) abstracts.set(id, c);
  }
  for (const num of root.children) {
    if (!isElement(num, W, 'num')) continue;
    const numId = Number(getAttributeNS(num, W, 'numId'));
    if (!Number.isFinite(numId)) continue;
    const levels = new Map<number, NumberingLevel>();
    const abstract = abstracts.get(val(findChild(num, W, 'abstractNumId')) ?? '');
    if (abstract) readLevels(abstract, levels);
    for (const override of num.children) {
      if (!isElement(override, W, 'lvlOverride')) continue;
      const ilvl = Number(getAttributeNS(override, W, 'ilvl') ?? 0);
      readLevels(override, levels);
      const start = val(findChild(override, W, 'startOverride'));
      if (start !== undefined) levels.set(ilvl, { ...levels.get(ilvl), start: Number(start) });
    }
    out.set(numId, levels);
  }
  return out;
}

function headingLevel(
  styleId: string | undefined,
  directOutline: string | undefined,
  styles: Map<string, StyleInfo>,
): number | undefined {
  if (directOutline !== undefined) {
    const n = Number(directOutline);
    return n >= 0 && n < 9 ? n + 1 : undefined;
  }
  const seen = new Set<string>();
  for (let id = styleId; id !== undefined && !seen.has(id); id = styles.get(id)?.basedOn) {
    seen.add(id);
    const style = styles.get(id);
    const byName = /^heading ([1-9])$/i.exec(style?.name ?? '');
    if (byName) return Number(byName[1]);
    if (!style && /^Heading[1-9]$/.test(id)) return Number(id.slice(7));
    if (style?.outlineLevel !== undefined && style.outlineLevel < 9) return style.outlineLevel + 1;
  }
  return undefined;
}

const HIGHLIGHT_NAMES = new Set(Object.keys(HIGHLIGHT_COLORS));

function readRunProperties(rPr: XmlElement | undefined): RunProperties {
  const props: RunProperties = {};
  if (!rPr) return props;
  const bold = onOff(findChild(rPr, W, 'b'));
  const italic = onOff(findChild(rPr, W, 'i'));
  const strike = onOff(findChild(rPr, W, 'strike'));
  const u = findChild(rPr, W, 'u');
  const sz = val(findChild(rPr, W, 'sz'));
  const fonts = findChild(rPr, W, 'rFonts');
  const font = fonts && (getAttributeNS(fonts, W, 'ascii') ?? getAttributeNS(fonts, W, 'hAnsi'));
  const color = val(findChild(rPr, W, 'color'));
  const vertAlign = val(findChild(rPr, W, 'vertAlign'));
  const highlight = val(findChild(rPr, W, 'highlight'));
  const shd = findChild(rPr, W, 'shd');
  const fill = shd && getAttributeNS(shd, W, 'fill');
  if (bold !== undefined) props.bold = bold;
  if (italic !== undefined) props.italic = italic;
  if (u) props.underline = val(u) ?? 'single';
  if (sz !== undefined && Number.isFinite(Number(sz))) props.fontSize = Number(sz) / 2;
  if (font !== undefined) props.font = font;
  if (color !== undefined) props.color = color;
  if (strike !== undefined) props.strike = strike;
  if (vertAlign === 'superscript' || vertAlign === 'subscript') props.vertAlign = vertAlign;
  if (highlight !== undefined && HIGHLIGHT_NAMES.has(highlight)) props.highlight = highlight;
  if (fill !== undefined && /^[0-9a-f]{6}$/i.test(fill)) props.shading = fill.toUpperCase();
  return props;
}

const EXTENSION_TYPES: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  webp: 'image/webp',
  svg: 'image/svg+xml',
  tif: 'image/tiff',
  tiff: 'image/tiff',
};

/** Reads an inline picture; floating (`wp:anchor`) pictures are read as inline too. */
function readDrawing(drawing: XmlElement, ctx: ReadContext): DocxImage | undefined {
  const blip = findDescendant(drawing, 'blip');
  const embed = blip && getAttributeNS(blip, R, 'embed');
  if (embed === undefined) return undefined;
  const rel = ctx.pkg.getRelationship(ctx.mainPart, embed);
  const part = rel?.targetPart;
  if (!part || !ctx.pkg.hasPart(part)) return undefined;
  const extent = findDescendant(drawing, 'extent');
  const ext = part.split('.').pop()?.toLowerCase() ?? '';
  const image: DocxImage = {
    data: ctx.pkg.readPart(part),
    contentType: ctx.pkg.getContentType(part) ?? EXTENSION_TYPES[ext] ?? 'application/octet-stream',
    width: Number(extent && getAttributeNS(extent, '', 'cx')) || 0,
    height: Number(extent && getAttributeNS(extent, '', 'cy')) || 0,
  };
  const docPr = findDescendant(drawing, 'docPr');
  const description = docPr && getAttributeNS(docPr, '', 'descr');
  if (description) image.description = description;
  return image;
}

function readRun(r: XmlElement, ctx: ReadContext): DocxRun {
  const content: RunContent[] = [];
  const pushText = (text: string) => {
    const last = content.at(-1);
    if (last?.type === 'text') last.text += text;
    else content.push({ type: 'text', text });
  };
  for (const c of r.children) {
    if (!inNamespace(c, W)) continue;
    switch (localName(c.name)) {
      case 't':
      case 'delText':
        pushText(textContent(c));
        break;
      case 'tab':
      case 'ptab':
        content.push({ type: 'tab' });
        break;
      case 'br': {
        const kind = getAttributeNS(c, W, 'type');
        content.push({
          type: 'break',
          kind: kind === 'page' ? 'page' : kind === 'column' ? 'column' : 'line',
        });
        break;
      }
      case 'cr':
        content.push({ type: 'break', kind: 'line' });
        break;
      case 'noBreakHyphen':
        pushText('‑');
        break;
      case 'softHyphen':
        pushText('­');
        break;
      case 'footnoteReference': {
        const id = Number(getAttributeNS(c, W, 'id'));
        if (Number.isInteger(id)) content.push({ type: 'footnote', id });
        break;
      }
      case 'drawing': {
        const image = readDrawing(c, ctx);
        if (image) content.push({ type: 'image', image });
        break;
      }
    }
  }
  return { properties: readRunProperties(findChild(r, W, 'rPr')), content };
}

/** Elements whose children are runs that belong to the surrounding paragraph. */
const RUN_CONTAINERS = new Set(['hyperlink', 'smartTag', 'fldSimple', 'customXml', 'dir', 'bdo']);

function hyperlinkTarget(link: XmlElement, ctx: ReadContext): string | undefined {
  const id = getAttributeNS(link, R, 'id');
  const anchor = getAttributeNS(link, W, 'anchor');
  if (id !== undefined) {
    const target = ctx.pkg.getRelationship(ctx.mainPart, id)?.target;
    if (target !== undefined) return anchor ? `${target}#${anchor}` : target;
  }
  return anchor !== undefined ? `#${anchor}` : undefined;
}

/** Tracks a comment range marker; true if `c` was one. */
function commentMarker(c: XmlElement, ctx: ReadContext): boolean {
  const local = localName(c.name);
  if (local !== 'commentRangeStart' && local !== 'commentRangeEnd') return false;
  const id = Number(getAttributeNS(c, W, 'id'));
  if (Number.isInteger(id)) {
    ctx.touchedComments.add(id);
    if (local === 'commentRangeStart') ctx.openComments.add(id);
    else ctx.openComments.delete(id);
  }
  return true;
}

/** Tracked changes; moves are read as a deletion and an insertion. */
const REVISIONS: Record<string, DocxRevision['kind']> = {
  ins: 'insert',
  moveTo: 'insert',
  del: 'delete',
  moveFrom: 'delete',
};

function collectRuns(
  parent: XmlElement,
  out: DocxRun[],
  ctx: ReadContext,
  link?: string | undefined,
  revision?: DocxRevision,
): void {
  for (const c of parent.children) {
    if (!inNamespace(c, W)) continue;
    const local = localName(c.name);
    if (local === 'r') {
      // Complex fields: a merge field's instruction becomes one field, its shown result is dropped.
      // shortcut: fields nested inside other fields are read as their outer field only.
      for (const part of c.children) {
        if (!inNamespace(part, W)) continue;
        const kind = localName(part.name);
        if (kind === 'fldChar') {
          const type = getAttributeNS(part, W, 'fldCharType');
          if (type === 'begin') ctx.field = { instr: '', result: false };
          else if (type === 'separate' && ctx.field) {
            ctx.field.result = true;
            ctx.field.merge = mergeFieldName(ctx.field.instr);
            if (ctx.field.merge) {
              out.push({
                properties: readRun(c, ctx).properties,
                content: [{ type: 'mergeField', name: ctx.field.merge }],
              });
            }
          } else if (type === 'end' && ctx.field) {
            const name = ctx.field.result ? undefined : mergeFieldName(ctx.field.instr);
            if (name)
              out.push({
                properties: readRun(c, ctx).properties,
                content: [{ type: 'mergeField', name }],
              });
            ctx.field = undefined;
          }
        } else if (kind === 'instrText' && ctx.field) {
          ctx.field.instr += textContent(part);
        }
      }
      if (ctx.field?.merge && ctx.field.result) continue;
      const run = readRun(c, ctx);
      if (link !== undefined) run.link = link;
      if (revision) run.revision = revision;
      if (ctx.openComments.size) run.comments = [...ctx.openComments];
      const reference = findChild(c, W, 'commentReference');
      const id = reference && Number(getAttributeNS(reference, W, 'id'));
      if (Number.isInteger(id)) ctx.touchedComments.add(id!);
      out.push(run);
    } else if (commentMarker(c, ctx)) continue;
    else if (local === 'hyperlink') {
      collectRuns(c, out, ctx, hyperlinkTarget(c, ctx) ?? link, revision);
    } else if (REVISIONS[local]) {
      const change: DocxRevision = {
        kind: REVISIONS[local],
        author: getAttributeNS(c, W, 'author') ?? '',
      };
      const date = getAttributeNS(c, W, 'date');
      if (date) change.date = date;
      collectRuns(c, out, ctx, link, change);
    } else if (local === 'fldSimple' && mergeFieldName(getAttributeNS(c, W, 'instr') ?? '')) {
      const inner = findChild(c, W, 'r');
      out.push({
        properties: inner ? readRun(inner, ctx).properties : {},
        content: [{ type: 'mergeField', name: mergeFieldName(getAttributeNS(c, W, 'instr')!)! }],
      });
    } else if (RUN_CONTAINERS.has(local)) collectRuns(c, out, ctx, link, revision);
    else if (local === 'sdt') {
      const content = findChild(c, W, 'sdtContent');
      if (content) collectRuns(content, out, ctx, link, revision);
    }
  }
}

const JC: Record<string, ParagraphProperties['align']> = {
  left: 'left',
  start: 'left',
  center: 'center',
  right: 'right',
  end: 'right',
  both: 'justify',
  distribute: 'justify',
};

function readParagraphProperties(pPr: XmlElement): ParagraphProperties | undefined {
  const props: ParagraphProperties = {};
  const jc = val(findChild(pPr, W, 'jc'));
  const align = jc && JC[jc];
  if (align) props.align = align;
  const ind = findChild(pPr, W, 'ind');
  if (ind) {
    const left = twips(ind, 'left') ?? twips(ind, 'start');
    const right = twips(ind, 'right') ?? twips(ind, 'end');
    const firstLine = twips(ind, 'firstLine');
    const hanging = twips(ind, 'hanging');
    if (left !== undefined) props.indentLeft = left;
    if (right !== undefined) props.indentRight = right;
    if (firstLine !== undefined) props.firstLine = firstLine;
    if (hanging !== undefined) props.hanging = hanging;
  }
  const spacing = findChild(pPr, W, 'spacing');
  if (spacing) {
    const before = twips(spacing, 'before');
    const after = twips(spacing, 'after');
    const line = getAttributeNS(spacing, W, 'line');
    if (before !== undefined) props.spaceBefore = before;
    if (after !== undefined) props.spaceAfter = after;
    if (line !== undefined && Number.isFinite(Number(line))) {
      const rule = getAttributeNS(spacing, W, 'lineRule');
      const lineSpacing: DocxLineSpacing =
        rule === 'exact' || rule === 'atLeast'
          ? { rule, value: Number(line) / 20 }
          : { rule: 'auto', value: Number(line) / 240 };
      props.lineSpacing = lineSpacing;
    }
  }
  const keepNext = onOff(findChild(pPr, W, 'keepNext'));
  const keepLines = onOff(findChild(pPr, W, 'keepLines'));
  const pageBreakBefore = onOff(findChild(pPr, W, 'pageBreakBefore'));
  if (keepNext !== undefined) props.keepNext = keepNext;
  if (keepLines !== undefined) props.keepLines = keepLines;
  if (pageBreakBefore !== undefined) props.pageBreakBefore = pageBreakBefore;
  const tabs = findChild(pPr, W, 'tabs');
  if (tabs) {
    const stops = findChildren(tabs, W, 'tab').flatMap((t): DocxTabStop[] => {
      const align = val(t);
      const pos = twips(t, 'pos');
      if ((align !== 'left' && align !== 'center' && align !== 'right') || pos === undefined)
        return [];
      return [
        getAttributeNS(t, W, 'leader') === 'dot' ? { pos, align, leader: 'dot' } : { pos, align },
      ];
    });
    if (stops.length) props.tabs = stops;
  }
  return Object.keys(props).length ? props : undefined;
}

function readNumPr(pPr: XmlElement, ctx: ReadContext): DocxNumbering | undefined {
  const numPr = findChild(pPr, W, 'numPr');
  if (!numPr) return undefined;
  const numId = Number(val(findChild(numPr, W, 'numId')));
  // numId 0 removes numbering inherited from the style.
  if (!Number.isFinite(numId) || numId === 0) return undefined;
  const level = Number(val(findChild(numPr, W, 'ilvl')) ?? 0) || 0;
  const numbering: DocxNumbering = { numId, level };
  const def = ctx.numbering.get(numId)?.get(level);
  if (def?.format !== undefined) numbering.format = def.format;
  if (def?.start !== undefined) numbering.start = def.start;
  return numbering;
}

function readParagraph(p: XmlElement, ctx: ReadContext): DocxParagraph {
  const pPr = findChild(p, W, 'pPr');
  const styleId = pPr && val(findChild(pPr, W, 'pStyle'));
  const outline = pPr && val(findChild(pPr, W, 'outlineLvl'));
  const runs: DocxRun[] = [];
  collectRuns(p, runs, ctx);
  const para: DocxParagraph = { type: 'paragraph', runs };
  if (styleId !== undefined) para.styleId = styleId;
  const level = headingLevel(styleId, outline, ctx.styles);
  if (level !== undefined) para.headingLevel = level;
  if (pPr) {
    const properties = readParagraphProperties(pPr);
    if (properties) para.properties = properties;
    const numbering = readNumPr(pPr, ctx);
    if (numbering) para.numbering = numbering;
  }
  return para;
}

function readTable(tbl: XmlElement, parent: ReadContext): DocxTable {
  const ctx = { ...parent, tableDepth: (parent.tableDepth ?? 0) + 1 };
  if (ctx.tableDepth > MAX_TABLE_DEPTH) {
    throw new OoxmlError('invalid-package', `Tables are nested more than ${MAX_TABLE_DEPTH} deep`);
  }
  const table: DocxTable = { type: 'table', rows: [] };
  const grid = findChild(tbl, W, 'tblGrid');
  if (grid) {
    const widths = grid.children
      .filter((c): c is XmlElement => isElement(c, W, 'gridCol'))
      .map((c) => Number(getAttributeNS(c, W, 'w')));
    const fallback = Math.floor(DEFAULT_TEXT_WIDTH_TWIPS / Math.max(1, widths.length));
    if (widths.length && widths.every((w) => Number.isFinite(w) && w > 0)) {
      if (!widths.every((w) => w === fallback)) table.columnWidths = widths.map((w) => w / 20);
    }
  }
  for (const tr of tbl.children) {
    if (!isElement(tr, W, 'tr')) continue;
    const cells: DocxTableCell[] = [];
    for (const tc of tr.children) {
      if (!isElement(tc, W, 'tc')) continue;
      const cell: DocxTableCell = { blocks: readBlocks(tc, ctx) };
      const tcPr = findChild(tc, W, 'tcPr');
      const span = tcPr && val(findChild(tcPr, W, 'gridSpan'));
      const vMerge = tcPr && findChild(tcPr, W, 'vMerge');
      if (span !== undefined && Number(span) > 1) cell.gridSpan = Number(span);
      if (vMerge) cell.vMerge = val(vMerge) === 'restart' ? 'restart' : 'continue';
      cells.push(cell);
    }
    const row: DocxTableRow = { cells };
    const trPr = findChild(tr, W, 'trPr');
    if (trPr && onOff(findChild(trPr, W, 'tblHeader'))) row.header = true;
    table.rows.push(row);
  }
  return table;
}

function readBlocks(parent: XmlElement, ctx: ReadContext, isBody = false): DocxBlock[] {
  const blocks: DocxBlock[] = [];
  parent.children.forEach((c, index) => {
    if (!inNamespace(c, W)) return;
    const local = localName(c.name);
    if (isBody) ctx.touchedComments = new Set(ctx.openComments);
    const start = blocks.length;
    if (local === 'p' || local === 'tbl') {
      const block = local === 'p' ? readParagraph(c, ctx) : readTable(c, ctx);
      if (isBody) block.source = index;
      blocks.push(block);
    } else if (local === 'sdt' || local === 'customXml') {
      const content = local === 'sdt' ? findChild(c, W, 'sdtContent') : c;
      const inner = content ? readBlocks(content, ctx) : [];
      // A content control is kept or rewritten as a whole, so its blocks share its index.
      if (isBody) for (const block of inner) block.source = index;
      blocks.push(...inner);
    } else commentMarker(c, ctx);
    if (isBody && ctx.touchedComments.size) {
      for (const block of blocks.slice(start)) block.commentIds = [...ctx.touchedComments];
    }
  });
  return blocks;
}

function readSection(sectPr: XmlElement): DocxSection | undefined {
  const pgSz = findChild(sectPr, W, 'pgSz');
  const pgMar = findChild(sectPr, W, 'pgMar');
  const width = twips(pgSz, 'w');
  const height = twips(pgSz, 'h');
  if (width === undefined || height === undefined) return undefined;
  const section: DocxSection = {
    pageWidth: width,
    pageHeight: height,
    margins: {
      top: twips(pgMar, 'top') ?? 72,
      right: twips(pgMar, 'right') ?? 72,
      bottom: twips(pgMar, 'bottom') ?? 72,
      left: twips(pgMar, 'left') ?? 72,
    },
  };
  const orient = pgSz && getAttributeNS(pgSz, W, 'orient');
  if (orient === 'landscape' || orient === 'portrait') section.orientation = orient;
  const header = twips(pgMar, 'header');
  const footer = twips(pgMar, 'footer');
  if (header !== undefined) section.headerDistance = header;
  if (footer !== undefined) section.footerDistance = footer;
  return section;
}

/** Reads the body of a .docx (or .docm/.dotx/.dotm) into paragraphs and tables. */
export function readDocx(input: Uint8Array | OpcPackage): DocxDocument {
  const { pkg, info } = openDocument(input, 'wordprocessing');
  const ctx: ReadContext = {
    pkg,
    mainPart: info.mainPart,
    styles: readStyles(pkg, info.mainPart),
    numbering: readNumbering(pkg, info.mainPart),
    openComments: new Set(),
    touchedComments: new Set(),
  };
  const body = findChild(pkg.readXml(info.mainPart).root, W, 'body');
  const doc: DocxDocument = {
    blocks: body ? readBlocks(body, ctx, true) : [],
    coreProperties: readCoreProperties(pkg),
  };
  const commentsPart = pkg.findRelatedPart(info.mainPart, REL.comments);
  if (commentsPart && pkg.hasPart(commentsPart)) {
    doc.comments = readComments(pkg.readXml(commentsPart).root);
  }
  const settingsPart = pkg.findRelatedPart(info.mainPart, REL.settings);
  const settings = settingsPart && pkg.hasPart(settingsPart) && pkg.readXml(settingsPart).root;
  if (settings && onOff(findChild(settings, W, 'trackRevisions'))) doc.trackRevisions = true;
  const footnotesPart = pkg.findRelatedPart(info.mainPart, REL.footnotes);
  if (footnotesPart && pkg.hasPart(footnotesPart)) {
    doc.footnotes = readFootnotes(pkg.readXml(footnotesPart).root);
  }
  const sectPr = body && findChild(body, W, 'sectPr');
  const section = sectPr && readSection(sectPr);
  if (section) doc.section = section;
  if (sectPr) {
    const header = readDefaultPart(sectPr, 'headerReference', ctx);
    const footer = readDefaultPart(sectPr, 'footerReference', ctx);
    if (header) doc.header = header;
    if (footer) doc.footer = footer;
  }
  return doc;
}

/** The section's default header or footer (first-page and even-page ones are kept, not read). */
function readDefaultPart(
  sectPr: XmlElement,
  reference: 'headerReference' | 'footerReference',
  ctx: ReadContext,
): DocxHeaderFooter | undefined {
  const ref = findChildren(sectPr, W, reference).find(
    (r) => (getAttributeNS(r, W, 'type') ?? 'default') === 'default',
  );
  const id = ref && getAttributeNS(ref, R, 'id');
  const rel = id === undefined ? undefined : ctx.pkg.getRelationship(ctx.mainPart, id);
  if (!rel) return undefined;
  const part = ctx.pkg.resolveTarget(ctx.mainPart, rel.target);
  return ctx.pkg.hasPart(part) ? readHeaderFooter(ctx.pkg.readXml(part).root) : undefined;
}
