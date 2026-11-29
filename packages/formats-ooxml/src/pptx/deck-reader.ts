import { readCoreProperties } from '../core-properties';
import { openDocument } from '../detect';
import { ANY_NS, PKG_NS, REL } from '../namespaces';
import type { OpcPackage } from '../opc';
import {
  childElements,
  findChild,
  getAttribute,
  getAttributeNS,
  isElement,
  localName,
  serializeXml,
  textContent,
  type XmlElement,
  type XmlNode,
} from '../xml';
import {
  THEME_COLOR_SLOTS,
  type PptxAnimation,
  type PptxBullet,
  type PptxCarriedRelationship,
  type PptxColor,
  type PptxDeck,
  type PptxDeckSlide,
  type PptxDesign,
  type PptxDesignLayout,
  type PptxDrawing,
  type PptxFill,
  type PptxLayoutDefinition,
  type PptxLine,
  type PptxParagraph,
  type PptxRun,
  type PptxTextBody,
  type PptxTheme,
  type PptxThemeColors,
  type PptxTransform,
  type PptxTransition,
} from './deck-model';
import { FLY_SUBTYPE, PPTX_REL } from './deck-writer';

const P = ANY_NS.p;
const A = ANY_NS.a;
const MC = PKG_NS.markupCompatibility;
const TABLE_URI = 'http://schemas.openxmlformats.org/drawingml/2006/table';

/** Relationship types that point at other presentation parts and must never be carried. */
const STRUCTURAL_RELS = ['slide', 'slideLayout', 'slideMaster', 'notesSlide', 'notesMaster'];

const DEFAULT_THEME: PptxTheme = {
  name: 'Default',
  colors: {
    dk1: '000000',
    lt1: 'FFFFFF',
    dk2: '1F2A44',
    lt2: 'E8E8E8',
    accent1: '3B6EA5',
    accent2: 'D9822B',
    accent3: '8C8C8C',
    accent4: 'E3B505',
    accent5: '4F98C9',
    accent6: '5E9E4A',
    hlink: '1F5FBF',
    folHlink: '7A4F9C',
  },
  majorFont: 'Calibri Light',
  minorFont: 'Calibri',
};

const num = (v: string | undefined) => (v === undefined ? undefined : Number(v));
const bool = (v: string | undefined) => (v === undefined ? undefined : v === '1' || v === 'true');

function readColor(parent: XmlElement | undefined): PptxColor | undefined {
  if (!parent) return undefined;
  for (const c of childElements(parent)) {
    const local = localName(c.name);
    if (local === 'srgbClr') return { srgb: (getAttribute(c, 'val') ?? '000000').toUpperCase() };
    if (local === 'schemeClr') return { scheme: getAttribute(c, 'val') ?? 'tx1' };
    if (local === 'sysClr') {
      return { srgb: (getAttribute(c, 'lastClr') ?? '000000').toUpperCase() };
    }
    if (local === 'prstClr') {
      const named: Record<string, string> = { black: '000000', white: 'FFFFFF', red: 'FF0000' };
      return { srgb: named[getAttribute(c, 'val') ?? ''] ?? '000000' };
    }
  }
  return undefined;
}

function readGradient(grad: XmlElement): PptxFill | undefined {
  const list = findChild(grad, A, 'gsLst');
  const stops = (list ? childElements(list) : [])
    .filter((gs) => isElement(gs, A, 'gs'))
    .flatMap((gs) => {
      const color = readColor(gs);
      return color ? [{ pos: Number(getAttribute(gs, 'pos') ?? 0) / 100000, color }] : [];
    })
    .sort((a, b) => a.pos - b.pos);
  if (!stops.length) return undefined;
  const fill: Extract<PptxFill, { type: 'gradient' }> = { type: 'gradient', stops };
  const lin = findChild(grad, A, 'lin');
  const path = findChild(grad, A, 'path');
  const kind = path && getAttribute(path, 'path');
  if (kind === 'circle' || kind === 'rect' || kind === 'shape') fill.path = kind;
  else fill.angle = Number((lin && getAttribute(lin, 'ang')) ?? 0) / 60000;
  return fill;
}

/** First fill child of an element (noFill, solidFill, gradFill). */
function readFill(parent: XmlElement | undefined): PptxFill | undefined {
  if (!parent) return undefined;
  for (const c of childElements(parent)) {
    if (isElement(c, A, 'noFill')) return { type: 'none' };
    if (isElement(c, A, 'solidFill')) {
      const color = readColor(c);
      return color ? { type: 'solid', color } : { type: 'none' };
    }
    if (isElement(c, A, 'gradFill')) {
      const fill = readGradient(c);
      if (fill) return fill;
    }
  }
  return undefined;
}

function readLine(ln: XmlElement | undefined): PptxLine | undefined {
  if (!ln) return undefined;
  const line: PptxLine = {};
  const fill = readFill(ln);
  if (fill) line.fill = fill;
  const w = num(getAttribute(ln, 'w'));
  if (w !== undefined) line.width = w;
  const end = (name: string) => {
    const node = findChild(ln, A, name);
    const type = node && getAttribute(node, 'type');
    return type && type !== 'none' ? type : undefined;
  };
  const head = end('headEnd');
  const tail = end('tailEnd');
  if (head) line.headEnd = head;
  if (tail) line.tailEnd = tail;
  const dash = findChild(ln, A, 'prstDash');
  const dashVal = dash && getAttribute(dash, 'val');
  if (dashVal && dashVal !== 'solid') line.dash = dashVal;
  return line;
}

function readXfrm(xfrm: XmlElement | undefined): PptxTransform | undefined {
  if (!xfrm) return undefined;
  const off = findChild(xfrm, A, 'off');
  const ext = findChild(xfrm, A, 'ext');
  if (!off || !ext) return undefined;
  const out: PptxTransform = {
    x: Number(getAttribute(off, 'x') ?? 0),
    y: Number(getAttribute(off, 'y') ?? 0),
    cx: Number(getAttribute(ext, 'cx') ?? 0),
    cy: Number(getAttribute(ext, 'cy') ?? 0),
  };
  const rot = num(getAttribute(xfrm, 'rot'));
  if (rot) out.rot = rot / 60000;
  if (bool(getAttribute(xfrm, 'flipH'))) out.flipH = true;
  if (bool(getAttribute(xfrm, 'flipV'))) out.flipV = true;
  return out;
}

function readRunProps(rPr: XmlElement | undefined, run: PptxRun, defaultColor?: PptxColor) {
  if (rPr) {
    const b = bool(getAttribute(rPr, 'b'));
    const i = bool(getAttribute(rPr, 'i'));
    const u = getAttribute(rPr, 'u');
    const strike = getAttribute(rPr, 'strike');
    const sz = num(getAttribute(rPr, 'sz'));
    if (b !== undefined) run.bold = b;
    if (i !== undefined) run.italic = i;
    if (u !== undefined) run.underline = u !== 'none';
    if (strike !== undefined) run.strike = strike !== 'noStrike';
    if (sz !== undefined) run.size = sz / 100;
    const fill = readFill(rPr);
    if (fill?.type === 'solid') run.color = fill.color;
    const latin = findChild(rPr, A, 'latin');
    const face = latin && getAttribute(latin, 'typeface');
    if (face) run.font = face;
  }
  if (!run.color && defaultColor) run.color = defaultColor;
}

function readParagraph(p: XmlElement, defaultColor?: PptxColor): PptxParagraph {
  const para: PptxParagraph = { runs: [] };
  const pPr = findChild(p, A, 'pPr');
  if (pPr) {
    const algn = getAttribute(pPr, 'algn');
    if (algn === 'l' || algn === 'ctr' || algn === 'r' || algn === 'just') para.align = algn;
    const lvl = num(getAttribute(pPr, 'lvl'));
    if (lvl) para.level = lvl;
    let bullet: PptxBullet | undefined;
    for (const c of childElements(pPr)) {
      const local = localName(c.name);
      if (local === 'buNone') bullet = { type: 'none' };
      else if (local === 'buChar') bullet = { type: 'char', char: getAttribute(c, 'char') ?? '•' };
      else if (local === 'buAutoNum') bullet = { type: 'autoNum' };
    }
    if (bullet) para.bullet = bullet;
  }
  for (const c of p.children) {
    if (isElement(c, A, 'r') || isElement(c, A, 'fld')) {
      const t = findChild(c, A, 't');
      const run: PptxRun = { text: t ? textContent(t) : '' };
      readRunProps(findChild(c, A, 'rPr'), run, defaultColor);
      para.runs.push(run);
    } else if (isElement(c, A, 'br')) {
      const run: PptxRun = { text: '\n' };
      readRunProps(findChild(c, A, 'rPr'), run, defaultColor);
      para.runs.push(run);
    }
  }
  return para;
}

function readTextBody(txBody: XmlElement | undefined, defaultColor?: PptxColor) {
  if (!txBody) return undefined;
  const body: PptxTextBody = { paragraphs: [] };
  const bodyPr = findChild(txBody, A, 'bodyPr');
  const anchor = bodyPr && getAttribute(bodyPr, 'anchor');
  if (anchor === 't' || anchor === 'ctr' || anchor === 'b') body.anchor = anchor;
  for (const p of txBody.children) {
    if (isElement(p, A, 'p')) body.paragraphs.push(readParagraph(p, defaultColor));
  }
  return body;
}

interface PlaceholderGeometry {
  byIdx: Map<number, PptxTransform>;
  byType: Map<string, PptxTransform>;
}

function placeholderGeometry(tree: XmlElement | undefined): PlaceholderGeometry {
  const geometry: PlaceholderGeometry = { byIdx: new Map(), byType: new Map() };
  if (!tree) return geometry;
  for (const sp of childElements(tree)) {
    if (!isElement(sp, P, 'sp')) continue;
    const ph = placeholderOf(sp);
    const spPr = findChild(sp, P, 'spPr');
    const xfrm = readXfrm(spPr && findChild(spPr, A, 'xfrm'));
    if (!ph || !xfrm) continue;
    if (ph.idx !== undefined && !geometry.byIdx.has(ph.idx)) geometry.byIdx.set(ph.idx, xfrm);
    if (!geometry.byType.has(ph.type)) geometry.byType.set(ph.type, xfrm);
  }
  return geometry;
}

function placeholderOf(sp: XmlElement): { type: string; idx?: number } | undefined {
  const nv = findChild(sp, P, 'nvSpPr');
  const nvPr = nv && findChild(nv, P, 'nvPr');
  const ph = nvPr && findChild(nvPr, P, 'ph');
  if (!ph) return undefined;
  const out: { type: string; idx?: number } = { type: getAttribute(ph, 'type') ?? 'obj' };
  const idx = num(getAttribute(ph, 'idx'));
  if (idx !== undefined) out.idx = idx;
  return out;
}

const MASTER_TYPE: Record<string, string> = {
  ctrTitle: 'title',
  subTitle: 'body',
  obj: 'body',
};

function inheritedXfrm(
  ph: { type: string; idx?: number },
  layout: PlaceholderGeometry,
  master: PlaceholderGeometry,
): PptxTransform | undefined {
  if (ph.idx !== undefined && layout.byIdx.has(ph.idx)) return layout.byIdx.get(ph.idx);
  const fromLayout = layout.byType.get(ph.type);
  if (fromLayout) return fromLayout;
  return master.byType.get(ph.type) ?? master.byType.get(MASTER_TYPE[ph.type] ?? ph.type);
}

interface SlideReadContext {
  pkg: OpcPackage;
  part: string;
  layout: PlaceholderGeometry;
  master: PlaceholderGeometry;
  /** Namespace declarations of the slide root, copied onto preserved markup. */
  namespaces: { name: string; value: string }[];
}

/**
 * Copies the parts behind relationships (and theirs, recursively). `structural` also follows
 * layout and master links, for carrying a whole design; links back up the tree become `back`.
 */
function carryRelationships(
  pkg: OpcPackage,
  source: string,
  ids: Iterable<string>,
  chain: Set<string>,
  structural = false,
): PptxCarriedRelationship[] {
  const out: PptxCarriedRelationship[] = [];
  const rels = pkg.getRelationships(source);
  for (const id of ids) {
    const rel = rels.find((r) => r.id === id);
    if (!rel) continue;
    if (!structural && STRUCTURAL_RELS.some((t) => rel.type.endsWith('/' + t))) continue;
    if (rel.targetMode === 'External') {
      out.push({ id, type: rel.type, external: rel.target });
      continue;
    }
    const target = rel.targetPart;
    if (structural && target && chain.has(target)) {
      out.push({ id, type: rel.type, back: target });
      continue;
    }
    if (!target || !pkg.hasPart(target) || chain.has(target)) continue;
    const nested = new Set(chain).add(target);
    out.push({
      id,
      type: rel.type,
      part: {
        name: target,
        contentType: pkg.getContentType(target) ?? 'application/octet-stream',
        data: pkg.readPart(target),
        relationships: carryRelationships(
          pkg,
          target,
          pkg.getRelationships(target).map((r) => r.id),
          nested,
          structural,
        ),
      },
    });
  }
  return out;
}

function referencedRelIds(node: XmlNode, out = new Set<string>()): Set<string> {
  if (node.type !== 'element') return out;
  for (const a of node.attributes) {
    if (a.namespace && (ANY_NS.r as readonly string[]).includes(a.namespace)) out.add(a.value);
  }
  for (const c of node.children) referencedRelIds(c, out);
  return out;
}

function unknownDrawing(ctx: SlideReadContext, node: XmlElement, xfrm?: PptxTransform) {
  const copy: XmlElement = { ...node, attributes: [...node.attributes] };
  for (const ns of ctx.namespaces) {
    if (!copy.attributes.some((a) => a.name === ns.name)) copy.attributes.push({ ...ns });
  }
  const { id, name } = nonVisual(node);
  const drawing: PptxDrawing = {
    kind: 'unknown',
    id,
    name,
    xml: serializeXml(copy),
    relationships: carryRelationships(ctx.pkg, ctx.part, referencedRelIds(node), new Set()),
  };
  if (xfrm) drawing.xfrm = xfrm;
  return drawing;
}

/** id/name from whichever non-visual properties element the drawing has. */
function nonVisual(node: XmlElement): { id: number; name: string } {
  for (const nv of childElements(node)) {
    if (!localName(nv.name).startsWith('nv')) continue;
    const cNvPr = findChild(nv, P, 'cNvPr');
    if (cNvPr) {
      return {
        id: Number(getAttribute(cNvPr, 'id') ?? 0),
        name: getAttribute(cNvPr, 'name') ?? '',
      };
    }
  }
  return { id: 0, name: '' };
}

function readStyleColors(sp: XmlElement) {
  const style = findChild(sp, P, 'style');
  if (!style) return {};
  const ref = (name: string) => {
    const node = findChild(style, A, name);
    if (!node || getAttribute(node, 'idx') === '0') return undefined;
    return readColor(node);
  };
  return { fill: ref('fillRef'), line: ref('lnRef'), font: ref('fontRef') };
}

function readSp(ctx: SlideReadContext, sp: XmlElement, connector: boolean): PptxDrawing {
  const spPr = findChild(sp, P, 'spPr');
  if (spPr && findChild(spPr, A, 'custGeom')) {
    return unknownDrawing(ctx, sp, readXfrm(findChild(spPr, A, 'xfrm')));
  }
  const { id, name } = nonVisual(sp);
  const drawing: PptxDrawing = { kind: 'sp', id, name };
  if (connector) drawing.connector = true;
  const ph = connector ? undefined : placeholderOf(sp);
  if (ph) drawing.placeholder = ph;
  const nv = findChild(sp, P, 'nvSpPr');
  const cNvSpPr = nv && findChild(nv, P, 'cNvSpPr');
  if (cNvSpPr && bool(getAttribute(cNvSpPr, 'txBox'))) drawing.textBox = true;
  const xfrm =
    readXfrm(spPr && findChild(spPr, A, 'xfrm')) ??
    (ph ? inheritedXfrm(ph, ctx.layout, ctx.master) : undefined);
  if (xfrm) drawing.xfrm = xfrm;
  const style = readStyleColors(sp);
  if (spPr) {
    const prst = findChild(spPr, A, 'prstGeom');
    if (prst) {
      drawing.geometry = getAttribute(prst, 'prst') ?? 'rect';
      const av = findChild(prst, A, 'avLst');
      for (const gd of av ? childElements(av) : []) {
        const fmla = /^val\s+(-?\d+)/.exec(getAttribute(gd, 'fmla') ?? '');
        const gdName = getAttribute(gd, 'name');
        if (fmla && gdName) (drawing.adjust ??= {})[gdName] = Number(fmla[1]);
      }
    }
    const fill = readFill(spPr);
    if (fill) drawing.fill = fill;
    const line = readLine(findChild(spPr, A, 'ln'));
    if (line) drawing.line = line;
  }
  if (!drawing.fill && style.fill) drawing.fill = { type: 'solid', color: style.fill };
  if (style.line && !drawing.line?.fill) {
    drawing.line = { ...drawing.line, fill: { type: 'solid', color: style.line } };
    drawing.line.width ??= 12700;
  }
  const text = readTextBody(findChild(sp, P, 'txBody'), style.font);
  if (text) drawing.text = text;
  return drawing;
}

function readPic(ctx: SlideReadContext, pic: XmlElement): PptxDrawing | undefined {
  const blipFill = findChild(pic, P, 'blipFill');
  const blip = blipFill && findChild(blipFill, A, 'blip');
  const embed = blip && getAttributeNS(blip, ANY_NS.r, 'embed');
  const rel = embed === undefined ? undefined : ctx.pkg.getRelationship(ctx.part, embed);
  const spPr = findChild(pic, P, 'spPr');
  const xfrm = readXfrm(spPr && findChild(spPr, A, 'xfrm'));
  if (!rel?.targetPart || !ctx.pkg.hasPart(rel.targetPart)) return unknownDrawing(ctx, pic, xfrm);
  const nv = findChild(pic, P, 'nvPicPr');
  const cNvPr = nv && findChild(nv, P, 'cNvPr');
  const { id, name } = nonVisual(pic);
  const drawing: PptxDrawing = {
    kind: 'pic',
    id,
    name,
    image: {
      data: ctx.pkg.readPart(rel.targetPart),
      contentType: ctx.pkg.getContentType(rel.targetPart) ?? 'image/png',
    },
  };
  const descr = cNvPr && getAttribute(cNvPr, 'descr');
  if (descr) drawing.description = descr;
  if (xfrm) drawing.xfrm = xfrm;
  return drawing;
}

function readGraphicFrame(ctx: SlideReadContext, frame: XmlElement): PptxDrawing {
  const xfrmNode = findChild(frame, P, 'xfrm');
  const xfrm = readXfrm(xfrmNode);
  const graphic = findChild(frame, A, 'graphic');
  const data = graphic && findChild(graphic, A, 'graphicData');
  const tbl = data && getAttribute(data, 'uri') === TABLE_URI && findChild(data, A, 'tbl');
  if (!tbl) return unknownDrawing(ctx, frame, xfrm);
  const { id, name } = nonVisual(frame);
  const grid = findChild(tbl, A, 'tblGrid');
  const columns = grid
    ? childElements(grid)
        .filter((c) => isElement(c, A, 'gridCol'))
        .map((c) => Number(getAttribute(c, 'w') ?? 0))
    : [];
  const rows = childElements(tbl)
    .filter((c) => isElement(c, A, 'tr'))
    .map((tr) => ({
      height: Number(getAttribute(tr, 'h') ?? 0),
      cells: childElements(tr)
        .filter((c) => isElement(c, A, 'tc'))
        .map((tc) => {
          const cell: { text: PptxTextBody; fill?: PptxFill } = {
            text: readTextBody(findChild(tc, A, 'txBody')) ?? { paragraphs: [] },
          };
          const fill = readFill(findChild(tc, A, 'tcPr'));
          if (fill) cell.fill = fill;
          return cell;
        }),
    }));
  const drawing: PptxDrawing = { kind: 'table', id, name, columns, rows };
  if (xfrm) drawing.xfrm = xfrm;
  return drawing;
}

/** Maps child coordinates through a group's chOff/chExt → off/ext transform. */
function mapThroughGroup(d: PptxDrawing, group: XmlElement | undefined): void {
  const xfrm = group && findChild(group, A, 'xfrm');
  if (!xfrm) return;
  const off = findChild(xfrm, A, 'off');
  const ext = findChild(xfrm, A, 'ext');
  const chOff = findChild(xfrm, A, 'chOff');
  const chExt = findChild(xfrm, A, 'chExt');
  if (!off || !ext || !chOff || !chExt) return;
  const g = (n: XmlElement, k: string) => Number(getAttribute(n, k) ?? 0);
  const sx = g(chExt, 'cx') ? g(ext, 'cx') / g(chExt, 'cx') : 1;
  const sy = g(chExt, 'cy') ? g(ext, 'cy') / g(chExt, 'cy') : 1;
  const apply = (item: PptxDrawing) => {
    if (item.xfrm) {
      item.xfrm = {
        ...item.xfrm,
        x: Math.round(g(off, 'x') + (item.xfrm.x - g(chOff, 'x')) * sx),
        y: Math.round(g(off, 'y') + (item.xfrm.y - g(chOff, 'y')) * sy),
        cx: Math.round(item.xfrm.cx * sx),
        cy: Math.round(item.xfrm.cy * sy),
      };
    }
    if (item.kind === 'group') item.children.forEach(apply);
  };
  apply(d);
}

function readDrawings(ctx: SlideReadContext, tree: XmlElement): PptxDrawing[] {
  const out: PptxDrawing[] = [];
  for (const c of childElements(tree)) {
    if (isElement(c, P, 'nvGrpSpPr') || isElement(c, P, 'grpSpPr')) continue;
    if (isElement(c, P, 'sp')) out.push(readSp(ctx, c, false));
    else if (isElement(c, P, 'cxnSp')) out.push(readSp(ctx, c, true));
    else if (isElement(c, P, 'pic')) {
      const pic = readPic(ctx, c);
      if (pic) out.push(pic);
    } else if (isElement(c, P, 'graphicFrame')) out.push(readGraphicFrame(ctx, c));
    else if (isElement(c, P, 'grpSp')) {
      const { id, name } = nonVisual(c);
      const grpSpPr = findChild(c, P, 'grpSpPr');
      const children = readDrawings(ctx, c);
      for (const child of children) mapThroughGroup(child, grpSpPr);
      const group: PptxDrawing = { kind: 'group', id, name, children };
      const xfrm = readXfrm(grpSpPr && findChild(grpSpPr, A, 'xfrm'));
      if (xfrm) group.xfrm = xfrm;
      out.push(group);
    } else if (isElement(c, MC, 'AlternateContent')) {
      const fallback = findChild(c, MC, 'Fallback');
      const choice = findChild(c, MC, 'Choice');
      // Keep the whole AlternateContent when the fallback is empty (e.g. ink, 3D models).
      if (fallback && childElements(fallback).length) out.push(...readDrawings(ctx, fallback));
      else if (choice) out.push(unknownDrawing(ctx, c));
    } else if (localName((c as XmlElement).name) !== 'extLst') {
      out.push(unknownDrawing(ctx, c as XmlElement));
    }
  }
  return out;
}

function readTheme(pkg: OpcPackage, part: string | undefined): PptxTheme {
  if (!part || !pkg.hasPart(part)) return structuredCloneTheme(DEFAULT_THEME);
  const root = pkg.readXml(part).root;
  const theme = structuredCloneTheme(DEFAULT_THEME);
  theme.name = getAttribute(root, 'name') ?? theme.name;
  const elements = findChild(root, A, 'themeElements');
  const scheme = elements && findChild(elements, A, 'clrScheme');
  if (scheme) {
    for (const slot of THEME_COLOR_SLOTS) {
      const color = readColor(findChild(scheme, A, slot));
      if (color && 'srgb' in color) theme.colors[slot as keyof PptxThemeColors] = color.srgb;
    }
  }
  const fonts = elements && findChild(elements, A, 'fontScheme');
  const face = (kind: string) => {
    const f = fonts && findChild(fonts, A, kind);
    const latin = f && findChild(f, A, 'latin');
    return latin && getAttribute(latin, 'typeface');
  };
  theme.majorFont = face('majorFont') || theme.majorFont;
  theme.minorFont = face('minorFont') || theme.minorFont;
  return theme;
}

function structuredCloneTheme(theme: PptxTheme): PptxTheme {
  return { ...theme, colors: { ...theme.colors } };
}

const SPEED_MS: Record<string, number> = { fast: 500, med: 750, slow: 1000 };

function readTransition(root: XmlElement): PptxTransition | undefined {
  let node = findChild(root, P, 'transition');
  if (!node) {
    for (const alt of childElements(root)) {
      if (!isElement(alt, MC, 'AlternateContent')) continue;
      for (const branch of childElements(alt)) {
        const t = findChild(branch, P, 'transition');
        if (t) {
          node = t;
          break;
        }
      }
      if (node) break;
    }
  }
  if (!node) return undefined;
  const effect = childElements(node).find((c) => !['sndAc', 'extLst'].includes(localName(c.name)));
  const local = effect ? localName(effect.name) : 'cut';
  const known = ['fade', 'push', 'wipe', 'split', 'cut'];
  const t: PptxTransition = {
    type: known.includes(local) ? (local as PptxTransition['type']) : 'other',
  };
  const dur = node.attributes.find((a) => localName(a.name) === 'dur')?.value;
  const spd = getAttribute(node, 'spd');
  t.duration = dur !== undefined ? Number(dur) : SPEED_MS[spd ?? 'fast'];
  if (effect && (local === 'push' || local === 'wipe')) {
    t.direction = getAttribute(effect, 'dir') ?? (local === 'push' ? 'l' : 'l');
  } else if (effect && local === 'split') {
    t.direction = `${getAttribute(effect, 'orient') ?? 'horz'}-${getAttribute(effect, 'dir') ?? 'out'}`;
  }
  return t;
}

function readAnimations(root: XmlElement): PptxAnimation[] {
  const timing = findChild(root, P, 'timing');
  if (!timing) return [];
  const out: PptxAnimation[] = [];
  const visit = (node: XmlElement) => {
    if (isElement(node, P, 'cTn')) {
      const presetClass = getAttribute(node, 'presetClass');
      if (presetClass === 'entr' || presetClass === 'exit') {
        const spTgt = findDeep(node, 'spTgt');
        const nodeType = getAttribute(node, 'nodeType');
        const presetId = Number(getAttribute(node, 'presetID') ?? 1);
        const anim: PptxAnimation = {
          shapeId: Number((spTgt && getAttribute(spTgt, 'spid')) ?? 0),
          presetClass,
          presetId,
          trigger:
            nodeType === 'withEffect'
              ? 'withPrevious'
              : nodeType === 'afterEffect'
                ? 'afterPrevious'
                : 'onClick',
        };
        let duration = 0;
        walk(node, (n) => {
          if (n !== node && isElement(n, P, 'cTn')) {
            const d = Number(getAttribute(n, 'dur'));
            if (Number.isFinite(d) && d > 1) duration = Math.max(duration, d);
          }
        });
        if (duration) anim.duration = duration;
        const subtype = Number(getAttribute(node, 'presetSubtype') ?? 0);
        if (presetId === 2) {
          const dir = Object.entries(FLY_SUBTYPE).find(([, v]) => v === subtype)?.[0];
          if (dir) anim.direction = dir;
        }
        out.push(anim);
        return;
      }
    }
    for (const c of childElements(node)) visit(c);
  };
  visit(timing);
  return out;
}

function walk(node: XmlElement, fn: (n: XmlElement) => void): void {
  fn(node);
  for (const c of childElements(node)) walk(c, fn);
}

function findDeep(node: XmlElement, local: string): XmlElement | undefined {
  for (const c of childElements(node)) {
    if (localName(c.name) === local) return c;
    const found = findDeep(c, local);
    if (found) return found;
  }
  return undefined;
}

function readNotes(pkg: OpcPackage, slidePart: string): string | undefined {
  const part = pkg.findRelatedPart(slidePart, PPTX_REL.notesSlide);
  if (!part || !pkg.hasPart(part)) return undefined;
  const root = pkg.readXml(part).root;
  const cSld = findChild(root, P, 'cSld');
  const tree = cSld && findChild(cSld, P, 'spTree');
  for (const sp of tree ? childElements(tree) : []) {
    if (!isElement(sp, P, 'sp')) continue;
    const ph = placeholderOf(sp);
    if (ph?.type !== 'body') continue;
    const body = readTextBody(findChild(sp, P, 'txBody'));
    const text = body?.paragraphs.map((p) => p.runs.map((r) => r.text).join('')).join('\n');
    return text || undefined;
  }
  return undefined;
}

/** A background: its fill, or a picture drawing covering the slide for picture fills. */
function readBackground(
  pkg: OpcPackage,
  part: string,
  root: XmlElement,
  size: { cx: number; cy: number },
): { fill?: PptxFill; picture?: PptxDrawing } | undefined {
  const cSld = findChild(root, P, 'cSld');
  const bg = cSld && findChild(cSld, P, 'bg');
  if (!bg) return undefined;
  const bgPr = findChild(bg, P, 'bgPr');
  const blip = bgPr && findChild(findChild(bgPr, A, 'blipFill') ?? bgPr, A, 'blip');
  const embed = blip && getAttributeNS(blip, ANY_NS.r, 'embed');
  const target = embed === undefined ? undefined : pkg.getRelationship(part, embed)?.targetPart;
  if (target && pkg.hasPart(target)) {
    return {
      picture: {
        kind: 'pic',
        id: 0,
        name: 'Background',
        xfrm: { x: 0, y: 0, cx: size.cx, cy: size.cy },
        image: {
          data: pkg.readPart(target),
          contentType: pkg.getContentType(target) ?? 'image/png',
        },
      },
    };
  }
  // shortcut: a theme background reference (bgRef) is drawn as its colour, not the theme's fill style.
  const fill = readFill(bgPr) ?? readColor(findChild(bg, P, 'bgRef'));
  if (!fill) return undefined;
  return { fill: 'type' in fill ? fill : { type: 'solid', color: fill } };
}

/**
 * The design of the first slide master: every layout with its decorations, background and
 * placeholder boxes, and the master's parts carried for saving.
 */
function readDesign(
  pkg: OpcPackage,
  masterPart: string,
  size: { cx: number; cy: number },
): PptxDesign | undefined {
  if (!pkg.hasPart(masterPart)) return undefined;
  const contextOf = (part: string, root: XmlElement): SlideReadContext => ({
    pkg,
    part,
    layout: placeholderGeometry(undefined),
    master: placeholderGeometry(undefined),
    namespaces: root.attributes
      .filter((a) => a.name.startsWith('xmlns:'))
      .map((a) => ({ name: a.name, value: a.value })),
  });
  const decorations = (part: string, root: XmlElement) => {
    const cSld = findChild(root, P, 'cSld');
    const tree = cSld && findChild(cSld, P, 'spTree');
    return tree
      ? readDrawings(contextOf(part, root), tree).filter((d) => !(d.kind === 'sp' && d.placeholder))
      : [];
  };
  const masterRoot = pkg.readXml(masterPart).root;
  const masterDrawings = decorations(masterPart, masterRoot);
  const masterBackground = readBackground(pkg, masterPart, masterRoot, size);
  const masterGeometry = placeholderGeometry(treeOf(pkg, masterPart));
  const layouts: PptxDesignLayout[] = [];
  for (const rel of pkg.getRelationshipsByType(masterPart, REL.slideLayout)) {
    const part = rel.targetPart;
    if (!part || !pkg.hasPart(part)) continue;
    const root = pkg.readXml(part).root;
    const cSld = findChild(root, P, 'cSld');
    const type = getAttribute(root, 'type') ?? 'cust';
    const background = readBackground(pkg, part, root, size) ?? masterBackground;
    const showMaster = !['0', 'false'].includes(getAttribute(root, 'showMasterSp') ?? '1');
    const layout: PptxDesignLayout = {
      part,
      type,
      name: (cSld && getAttribute(cSld, 'name')) ?? type,
      drawings: [
        ...(background?.picture ? [background.picture] : []),
        ...(showMaster ? masterDrawings : []),
        ...decorations(part, root),
      ],
      placeholders: [],
    };
    if (background?.fill) layout.background = background.fill;
    const tree = cSld && findChild(cSld, P, 'spTree');
    for (const sp of tree ? childElements(tree) : []) {
      const ph = isElement(sp, P, 'sp') ? placeholderOf(sp) : undefined;
      if (!ph) continue;
      const spPr = findChild(sp, P, 'spPr');
      const xfrm =
        readXfrm(spPr && findChild(spPr, A, 'xfrm')) ??
        inheritedXfrm(ph, placeholderGeometry(undefined), masterGeometry);
      if (xfrm) layout.placeholders.push({ ...ph, xfrm });
    }
    layouts.push(layout);
  }
  if (!layouts.length) return undefined;
  const masterRels = pkg.getRelationships(masterPart).map((r) => r.id);
  return {
    master: {
      name: masterPart,
      contentType: pkg.getContentType(masterPart) ?? 'application/xml',
      data: pkg.readPart(masterPart),
      relationships: carryRelationships(pkg, masterPart, masterRels, new Set([masterPart]), true),
    },
    layouts,
  };
}

function treeOf(pkg: OpcPackage, part: string | undefined): XmlElement | undefined {
  if (!part || !pkg.hasPart(part)) return undefined;
  const cSld = findChild(pkg.readXml(part).root, P, 'cSld');
  return cSld && findChild(cSld, P, 'spTree');
}

/**
 * Reads a .pptx into the full deck model: theme, layouts, slides with their drawings,
 * backgrounds, notes, transitions and entrance/exit animations.
 */
export function readPptxDeck(input: Uint8Array | OpcPackage): PptxDeck {
  const { pkg, info } = openDocument(input, 'presentation');
  const presPart = info.mainPart;
  const presentation = pkg.readXml(presPart).root;
  const size = findChild(presentation, P, 'sldSz');
  const slideSize = {
    cx: Number((size && getAttribute(size, 'cx')) ?? 12192000),
    cy: Number((size && getAttribute(size, 'cy')) ?? 6858000),
  };
  const masterPart = pkg.findRelatedPart(presPart, REL.slideMaster);
  const theme = readTheme(
    pkg,
    (masterPart && pkg.findRelatedPart(masterPart, REL.theme)) ??
      pkg.findRelatedPart(presPart, REL.theme),
  );

  const layouts = new Map<string, PptxLayoutDefinition>();
  const masterGeometry = new Map<string, PlaceholderGeometry>();
  const geometryOf = (part: string | undefined) => {
    if (!part) return placeholderGeometry(undefined);
    let g = masterGeometry.get(part);
    if (!g) {
      g = placeholderGeometry(treeOf(pkg, part));
      masterGeometry.set(part, g);
    }
    return g;
  };

  const slides: PptxDeckSlide[] = [];
  const list = findChild(presentation, P, 'sldIdLst');
  for (const sldId of list ? childElements(list) : []) {
    if (!isElement(sldId, P, 'sldId')) continue;
    const relId = getAttributeNS(sldId, ANY_NS.r, 'id');
    const rel = relId === undefined ? undefined : pkg.getRelationship(presPart, relId);
    const part = rel?.targetPart;
    if (!part || !pkg.hasPart(part)) continue;
    const root = pkg.readXml(part).root;
    const layoutPart = pkg.findRelatedPart(part, REL.slideLayout);
    const layoutMaster = layoutPart && pkg.findRelatedPart(layoutPart, REL.slideMaster);
    const slide: PptxDeckSlide = { drawings: [] };
    // shortcut: only the first master's design is kept; slides on other masters match by layout type.
    if (layoutPart && layoutMaster === masterPart) slide.layoutPart = layoutPart;
    if (layoutPart && pkg.hasPart(layoutPart)) {
      const layoutRoot = pkg.readXml(layoutPart).root;
      const cSld = findChild(layoutRoot, P, 'cSld');
      slide.layoutType = getAttribute(layoutRoot, 'type') ?? 'cust';
      const layoutName = cSld && getAttribute(cSld, 'name');
      if (layoutName) slide.layoutName = layoutName;
      if (!layouts.has(layoutPart)) {
        const geometry = geometryOf(layoutPart);
        layouts.set(layoutPart, {
          type: slide.layoutType,
          name: layoutName ?? slide.layoutType,
          placeholders: [...geometry.byType].map(([type, xfrm]) => ({ type, xfrm })),
        });
      }
    }
    const show = getAttribute(root, 'show');
    if (show === '0' || show === 'false') slide.hidden = true;
    const cSld = findChild(root, P, 'cSld');
    const bg = cSld && findChild(cSld, P, 'bg');
    const bgPr = bg && findChild(bg, P, 'bgPr');
    const background = readFill(bgPr);
    if (background) slide.background = background;
    const tree = cSld && findChild(cSld, P, 'spTree');
    if (tree) {
      slide.drawings = readDrawings(
        {
          pkg,
          part,
          layout: geometryOf(layoutPart),
          master: geometryOf(layoutMaster ?? masterPart),
          namespaces: root.attributes
            .filter((a) => a.name.startsWith('xmlns:'))
            .map((a) => ({ name: a.name, value: a.value })),
        },
        tree,
      );
    }
    const notes = readNotes(pkg, part);
    if (notes) slide.notes = notes;
    const transition = readTransition(root);
    if (transition) slide.transition = transition;
    const animations = readAnimations(root);
    if (animations.length) slide.animations = animations;
    slides.push(slide);
  }
  const deck: PptxDeck = {
    slideSize,
    theme,
    slides,
    layouts: [...layouts.values()],
    coreProperties: readCoreProperties(pkg),
  };
  const design = masterPart && readDesign(pkg, masterPart, slideSize);
  if (design) deck.design = design;
  return deck;
}
