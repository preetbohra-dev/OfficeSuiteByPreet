import {
  childElements,
  el,
  findChild,
  isElement,
  localName,
  type ChildInput,
  type PptxColor,
  type PptxDeck,
  type PptxDeckSlide,
  type PptxDrawing,
  type PptxFill,
  type PptxLine,
  type PptxParagraph,
  type PptxRun,
  type PptxShapeDrawing,
  type PptxTextBody,
  type PptxTheme,
  type PptxTransform,
  type XmlElement,
  type XmlNode,
} from '@workdeck/formats-ooxml';
import {
  attr,
  hexColor,
  metaXml,
  MIMETYPES,
  ODF,
  ODF_XMLNS,
  readMeta,
  readOdfPackage,
  toPt,
  writeOdfPackage,
  type OdfExtraFile,
  type OdfPackage,
} from './package';
import { OdfStyles, paragraphProperties, runProperties } from './styles';

const EMU = 12700;
const emu = (pt: number) => Math.round(pt * EMU);
const ptOf = (value: number) => `${Math.round((value / EMU) * 100) / 100}pt`;
const is = (node: XmlNode, ns: string, local: string): boolean => isElement(node, ns, local);

/** ODP has no theme; slides read from it get Office's default colours and fonts. */
export const ODP_THEME: PptxTheme = {
  name: 'Office',
  colors: {
    dk1: '000000',
    lt1: 'FFFFFF',
    dk2: '44546A',
    lt2: 'E7E6E6',
    accent1: '4472C4',
    accent2: 'ED7D31',
    accent3: 'A5A5A5',
    accent4: 'FFC000',
    accent5: '5B9BD5',
    accent6: '70AD47',
    hlink: '0563C1',
    folHlink: '954F72',
  },
  majorFont: 'Calibri Light',
  minorFont: 'Calibri',
};

/** ODF `draw:type` of custom shapes ↔ DrawingML preset names. */
const SHAPES: [string, string][] = [
  ['rectangle', 'rect'],
  ['round-rectangle', 'roundRect'],
  ['ellipse', 'ellipse'],
  ['isosceles-triangle', 'triangle'],
  ['right-arrow', 'rightArrow'],
  ['star5', 'star5'],
  ['rectangular-callout', 'wedgeRectCallout'],
];
const TO_PRESET = new Map(SHAPES);
const TO_ODF = new Map(SHAPES.map(([odf, preset]) => [preset, odf]));

const CLASS_TO_PLACEHOLDER: Record<string, string> = {
  title: 'title',
  subtitle: 'subTitle',
  outline: 'body',
  object: 'obj',
  text: 'body',
};

// ---------------------------------------------------------------------------------------------
// Reading

interface ReadContext {
  pkg: OdfPackage;
  styles: OdfStyles;
  nextId: number;
}

const color = (value: string | undefined): PptxColor | undefined => {
  const hex = hexColor(value);
  return hex ? { srgb: hex } : undefined;
};

/** Fill and outline of a graphic or presentation style chain. */
function graphic(ctx: ReadContext, name: string | undefined, family: string) {
  let fill: PptxFill | undefined;
  const line: PptxLine = {};
  let anchor: PptxTextBody['anchor'];
  for (const p of ctx.styles.properties(family, name, 'graphic-properties')) {
    const kind = attr(p, ODF.draw, 'fill');
    if (kind === 'none') fill = { type: 'none' };
    else if (kind === 'solid' || (kind === undefined && attr(p, ODF.draw, 'fill-color'))) {
      const c = color(attr(p, ODF.draw, 'fill-color'));
      if (c) fill = { type: 'solid', color: c };
    } else if (kind === 'gradient') {
      fill = gradient(ctx, attr(p, ODF.draw, 'fill-gradient-name')) ?? fill;
    }
    const stroke = attr(p, ODF.draw, 'stroke');
    if (stroke === 'none') line.fill = { type: 'none' };
    const strokeColor = color(attr(p, ODF.svg, 'stroke-color'));
    if (strokeColor && stroke !== 'none') line.fill = { type: 'solid', color: strokeColor };
    if (stroke === 'dash') line.dash = 'dash';
    const width = toPt(attr(p, ODF.svg, 'stroke-width'));
    if (width) line.width = emu(width);
    if (attr(p, ODF.draw, 'marker-end')) line.tailEnd = 'triangle';
    if (attr(p, ODF.draw, 'marker-start')) line.headEnd = 'triangle';
    const v = attr(p, ODF.draw, 'textarea-vertical-align');
    if (v === 'top') anchor = 't';
    else if (v === 'middle') anchor = 'ctr';
    else if (v === 'bottom') anchor = 'b';
  }
  return { fill, line: Object.keys(line).length ? line : undefined, anchor };
}

/** A `draw:gradient` (in styles.xml) as a two-stop gradient fill. */
function gradient(ctx: ReadContext, name: string | undefined): PptxFill | undefined {
  const node = name ? ctx.styles.gradients.get(name) : undefined;
  const start = color(attr(node, ODF.draw, 'start-color'));
  const end = color(attr(node, ODF.draw, 'end-color'));
  if (!start || !end) return undefined;
  const style = attr(node, ODF.draw, 'style');
  // ODF angles are counter-clockwise tenths of a degree from "top to bottom".
  const odfAngle =
    parseFloat(attr(node, ODF.draw, 'angle') ?? '0') /
    (attr(node, ODF.draw, 'angle')?.endsWith('deg') ? 1 : 10);
  const stops = [
    { pos: 0, color: start },
    { pos: 1, color: end },
  ];
  if (
    style === 'radial' ||
    style === 'ellipsoid' ||
    style === 'square' ||
    style === 'rectangular'
  ) {
    return { type: 'gradient', stops, path: 'circle' };
  }
  return { type: 'gradient', stops, angle: (((90 - odfAngle) % 360) + 360) % 360 };
}

/** Position, size and rotation from svg:x/y/width/height and draw:transform. */
function transformOf(node: XmlElement): PptxTransform {
  const w = toPt(attr(node, ODF.svg, 'width')) ?? 0;
  const h = toPt(attr(node, ODF.svg, 'height')) ?? 0;
  let x = toPt(attr(node, ODF.svg, 'x')) ?? 0;
  let y = toPt(attr(node, ODF.svg, 'y')) ?? 0;
  let rot = 0;
  const transform = attr(node, ODF.draw, 'transform');
  if (transform) {
    const rotate = /rotate\s*\(\s*(-?[\d.eE+-]+)\s*\)/.exec(transform);
    const translate = /translate\s*\(\s*([^\s,)]+)[\s,]+([^\s,)]+)\s*\)/.exec(transform);
    const a = rotate ? Number(rotate[1]) : 0;
    const tx = translate ? (toPt(translate[1]) ?? 0) : 0;
    const ty = translate ? (toPt(translate[2]) ?? 0) : 0;
    // rotate(a) turns counter-clockwise about the shape's origin, then translate places it.
    const cx = (w / 2) * Math.cos(a) + (h / 2) * Math.sin(a) + tx;
    const cy = -(w / 2) * Math.sin(a) + (h / 2) * Math.cos(a) + ty;
    x = cx - w / 2;
    y = cy - h / 2;
    rot = ((((-a * 180) / Math.PI) % 360) + 360) % 360;
  }
  const out: PptxTransform = { x: emu(x), y: emu(y), cx: emu(w), cy: emu(h) };
  if (Math.round(rot * 100) / 100) out.rot = Math.round(rot * 100) / 100;
  return out;
}

function runsOf(ctx: ReadContext, node: XmlElement, base: PptxRun): PptxRun[] {
  const out: PptxRun[] = [];
  for (const c of node.children) {
    if (c.type === 'text') {
      const text = c.value.replace(/[\t\r\n ]+/g, ' ');
      if (text) out.push({ ...base, text });
    } else if (c.type !== 'element') continue;
    else if (is(c, ODF.text, 'span')) {
      out.push(
        ...runsOf(ctx, c, { ...base, ...pptxRun(ctx, attr(c, ODF.text, 'style-name'), 'text') }),
      );
    } else if (is(c, ODF.text, 's')) {
      out.push({ ...base, text: ' '.repeat(Number(attr(c, ODF.text, 'c') ?? 1) || 1) });
    } else if (is(c, ODF.text, 'tab')) out.push({ ...base, text: '\t' });
    else if (is(c, ODF.text, 'line-break')) out.push({ ...base, text: '\v' });
    else out.push(...runsOf(ctx, c, base));
  }
  return out;
}

function pptxRun(
  ctx: ReadContext,
  style: string | undefined,
  family: string,
): Omit<PptxRun, 'text'> {
  const p = runProperties(
    ctx.styles,
    ctx.styles.properties(family, style, 'text-properties', false, false),
  );
  const run: Omit<PptxRun, 'text'> = {};
  if (p.bold) run.bold = true;
  if (p.italic) run.italic = true;
  if (p.underline) run.underline = true;
  if (p.strike) run.strike = true;
  if (p.fontSize) run.size = p.fontSize;
  if (p.font) run.font = p.font;
  if (p.color) run.color = { srgb: p.color };
  return run;
}

const ALIGN: Record<string, PptxParagraph['align']> = {
  left: 'l',
  center: 'ctr',
  right: 'r',
  justify: 'just',
};

function paragraphsOf(
  ctx: ReadContext,
  parent: XmlElement,
  level = 0,
  list?: 'char' | 'autoNum',
): PptxParagraph[] {
  const out: PptxParagraph[] = [];
  for (const c of childElements(parent)) {
    if (is(c, ODF.text, 'p') || is(c, ODF.text, 'h')) {
      const style = attr(c, ODF.text, 'style-name');
      const runs = runsOf(ctx, c, { text: '', ...pptxRun(ctx, style, 'paragraph') }).filter(
        (r) => r.text,
      );
      const p: PptxParagraph = { runs };
      const align =
        ALIGN[
          paragraphProperties(ctx.styles.properties('paragraph', style, 'paragraph-properties'))
            .align ?? ''
        ];
      if (align) p.align = align;
      if (level) p.level = level;
      if (list) p.bullet = list === 'char' ? { type: 'char', char: '•' } : { type: 'autoNum' };
      out.push(p);
    } else if (is(c, ODF.text, 'list')) {
      const styleName = attr(c, ODF.text, 'style-name');
      const listStyle = styleName ? ctx.styles.lists.get(styleName) : undefined;
      const first = listStyle && childElements(listStyle)[0];
      const kind = first && is(first, ODF.text, 'list-level-style-number') ? 'autoNum' : 'char';
      for (const item of childElements(c)) {
        out.push(...paragraphsOf(ctx, item, list ? level + 1 : level, list ?? kind));
      }
    } else if (is(c, ODF.text, 'list-item') || is(c, ODF.text, 'list-header')) {
      out.push(...paragraphsOf(ctx, c, level, list));
    }
  }
  return out;
}

function textBody(
  ctx: ReadContext,
  parent: XmlElement,
  anchor: PptxTextBody['anchor'],
): PptxTextBody | undefined {
  const paragraphs = paragraphsOf(ctx, parent);
  if (!paragraphs.length) return undefined;
  return anchor ? { paragraphs, anchor } : { paragraphs };
}

const IMAGE_TYPES: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  svg: 'image/svg+xml',
  bmp: 'image/bmp',
  webp: 'image/webp',
};

function readFrame(ctx: ReadContext, frame: XmlElement): PptxDrawing | undefined {
  const id = ++ctx.nextId;
  const name = attr(frame, ODF.draw, 'name') ?? `Shape ${id}`;
  const xfrm = transformOf(frame);
  const image = findChild(frame, ODF.draw, 'image');
  const href = image && attr(image, ODF.xlink, 'href');
  const data = href ? ctx.pkg.file(href) : undefined;
  if (data) {
    const ext = /\.([a-z0-9]+)$/i.exec(href!)?.[1]?.toLowerCase() ?? 'png';
    return {
      kind: 'pic',
      id,
      name,
      xfrm,
      image: { data, contentType: IMAGE_TYPES[ext] ?? 'image/png' },
    };
  }
  const table = findChild(frame, ODF.table, 'table');
  if (table) return readTable(ctx, table, id, name, xfrm);
  const box = findChild(frame, ODF.draw, 'text-box');
  const cls = attr(frame, ODF.presentation, 'class');
  const style = attr(frame, ODF.presentation, 'style-name') ?? attr(frame, ODF.draw, 'style-name');
  const family = attr(frame, ODF.presentation, 'style-name') ? 'presentation' : 'graphic';
  const g = graphic(ctx, style, family);
  const shape: PptxShapeDrawing = { kind: 'sp', id, name, xfrm };
  const placeholder = cls ? CLASS_TO_PLACEHOLDER[cls] : undefined;
  if (placeholder) shape.placeholder = { type: placeholder };
  else shape.textBox = true;
  if (g.fill) shape.fill = g.fill;
  if (g.line) shape.line = g.line;
  const text = box && textBody(ctx, box, g.anchor);
  if (text) shape.text = text;
  return shape;
}

function readTable(
  ctx: ReadContext,
  table: XmlElement,
  id: number,
  name: string,
  xfrm: PptxTransform,
): PptxDrawing {
  const columns: number[] = [];
  const rows: { height: number; cells: { text: PptxTextBody; fill?: PptxFill }[] }[] = [];
  for (const c of childElements(table)) {
    if (is(c, ODF.table, 'table-column')) {
      const style = ctx.styles.get('table-column', attr(c, ODF.table, 'style-name'));
      const props = style && findChild(style.element, ODF.style, 'table-column-properties');
      const repeat = Math.min(64, Number(attr(c, ODF.table, 'number-columns-repeated') ?? 1));
      for (let i = 0; i < repeat; i++)
        columns.push(emu(toPt(attr(props, ODF.style, 'column-width')) ?? 72));
    } else if (is(c, ODF.table, 'table-row')) {
      const style = ctx.styles.get('table-row', attr(c, ODF.table, 'style-name'));
      const props = style && findChild(style.element, ODF.style, 'table-row-properties');
      const height = emu(toPt(attr(props, ODF.style, 'row-height')) ?? 28.8);
      const cells = childElements(c)
        .filter(
          (cell) => is(cell, ODF.table, 'table-cell') || is(cell, ODF.table, 'covered-table-cell'),
        )
        .map((cell) => {
          const out: { text: PptxTextBody; fill?: PptxFill } = {
            text: textBody(ctx, cell, undefined) ?? { paragraphs: [{ runs: [] }] },
          };
          const fill = graphic(ctx, attr(cell, ODF.table, 'style-name'), 'table-cell').fill;
          const cellStyle = ctx.styles.properties(
            'table-cell',
            attr(cell, ODF.table, 'style-name'),
            'table-cell-properties',
          );
          const bg = color(
            cellStyle
              .map((p) => attr(p, ODF.fo, 'background-color'))
              .filter(Boolean)
              .at(-1),
          );
          if (bg) out.fill = { type: 'solid', color: bg };
          else if (fill) out.fill = fill;
          return out;
        });
      rows.push({ height, cells });
    }
  }
  const width = Math.max(...rows.map((r) => r.cells.length), columns.length, 1);
  while (columns.length < width) columns.push(Math.round(xfrm.cx / width));
  return { kind: 'table', id, name, xfrm, columns: columns.slice(0, width), rows };
}

function readShape(ctx: ReadContext, node: XmlElement): PptxDrawing | undefined {
  if (is(node, ODF.draw, 'frame')) return readFrame(ctx, node);
  const id = ++ctx.nextId;
  const name = attr(node, ODF.draw, 'name') ?? `Shape ${id}`;
  const style = attr(node, ODF.draw, 'style-name') ?? attr(node, ODF.presentation, 'style-name');
  const g = graphic(ctx, style, 'graphic');
  if (is(node, ODF.draw, 'g')) {
    const children = childElements(node)
      .map((c) => readShape(ctx, c))
      .filter((d): d is PptxDrawing => !!d);
    return children.length ? { kind: 'group', id, name, children } : undefined;
  }
  if (is(node, ODF.draw, 'line') || is(node, ODF.draw, 'connector')) {
    const x1 = toPt(attr(node, ODF.svg, 'x1')) ?? 0;
    const y1 = toPt(attr(node, ODF.svg, 'y1')) ?? 0;
    const x2 = toPt(attr(node, ODF.svg, 'x2')) ?? 0;
    const y2 = toPt(attr(node, ODF.svg, 'y2')) ?? 0;
    const xfrm: PptxTransform = {
      x: emu(Math.min(x1, x2)),
      y: emu(Math.min(y1, y2)),
      cx: emu(Math.abs(x2 - x1)),
      cy: emu(Math.abs(y2 - y1)),
    };
    if (x2 < x1) xfrm.flipH = true;
    if (y2 < y1) xfrm.flipV = true;
    const line: PptxShapeDrawing = {
      kind: 'sp',
      id,
      name,
      xfrm,
      geometry: 'line',
      connector: true,
    };
    line.line = g.line ?? { fill: { type: 'solid', color: { srgb: '000000' } } };
    return line;
  }
  let geometry: string | undefined;
  if (is(node, ODF.draw, 'rect')) geometry = 'rect';
  else if (is(node, ODF.draw, 'ellipse') || is(node, ODF.draw, 'circle')) geometry = 'ellipse';
  else if (is(node, ODF.draw, 'custom-shape')) {
    const type =
      attr(findChild(node, ODF.draw, 'enhanced-geometry'), ODF.draw, 'type') ?? 'rectangle';
    // shortcut: custom shapes without a matching preset are drawn as rectangles.
    geometry = TO_PRESET.get(type) ?? (type.includes('ellipse') ? 'ellipse' : 'rect');
  } else return undefined;
  const shape: PptxShapeDrawing = { kind: 'sp', id, name, xfrm: transformOf(node), geometry };
  shape.fill = g.fill ?? { type: 'solid', color: { srgb: '729FCF' } };
  if (g.line) shape.line = g.line;
  const text = textBody(ctx, node, g.anchor ?? 'ctr');
  if (text) shape.text = text;
  return shape;
}

function layoutType(drawings: PptxDrawing[]): string {
  const types = new Set(
    drawings.flatMap((d) => (d.kind === 'sp' && d.placeholder ? [d.placeholder.type] : [])),
  );
  if (types.has('title') && types.has('subTitle')) return 'title';
  if (types.has('title') && (types.has('body') || types.has('obj'))) return 'obj';
  if (types.has('title')) return 'titleOnly';
  return 'blank';
}

/** Reads an .odp into the same model as a .pptx, so Slides opens both the same way. */
export function readOdp(bytes: Uint8Array): PptxDeck {
  const pkg = readOdfPackage(bytes, MIMETYPES.odp);
  const styles = new OdfStyles(pkg);
  const ctx: ReadContext = { pkg, styles, nextId: 1 };
  const master = styles.masterPages[0];
  const layout = styles.pageLayouts.get(attr(master, ODF.style, 'page-layout-name') ?? '');
  const props = layout && findChild(layout, ODF.style, 'page-layout-properties');
  const width = toPt(attr(props, ODF.fo, 'page-width')) ?? 720;
  const height = toPt(attr(props, ODF.fo, 'page-height')) ?? 405;
  const body = findChild(pkg.content, ODF.office, 'body');
  const presentation = body && findChild(body, ODF.office, 'presentation');
  const slides: PptxDeckSlide[] = [];
  for (const page of presentation ? childElements(presentation) : []) {
    if (!is(page, ODF.draw, 'page')) continue;
    const drawings: PptxDrawing[] = [];
    let notes: string | undefined;
    for (const c of childElements(page)) {
      if (is(c, ODF.presentation, 'notes')) {
        const frame = childElements(c).find((f) => attr(f, ODF.presentation, 'class') === 'notes');
        const box = frame && findChild(frame, ODF.draw, 'text-box');
        const text = box
          ? paragraphsOf(ctx, box)
              .map((p) => p.runs.map((r) => r.text).join(''))
              .join('\n')
          : '';
        if (text.trim()) notes = text;
        continue;
      }
      if (localName(c.name) === 'forms' || is(c, ODF.office, 'forms')) continue;
      const d = readShape(ctx, c);
      if (d) drawings.push(d);
    }
    const slide: PptxDeckSlide = { drawings, layoutType: layoutType(drawings) };
    const pageStyle = attr(page, ODF.draw, 'style-name');
    for (const p of styles.properties('drawing-page', pageStyle, 'drawing-page-properties')) {
      if (attr(p, ODF.presentation, 'visibility') === 'hidden') slide.hidden = true;
    }
    const background = graphicFromDrawingPage(ctx, pageStyle);
    if (background) slide.background = background;
    if (notes) slide.notes = notes;
    slides.push(slide);
  }
  return {
    slideSize: { cx: emu(width), cy: emu(height) },
    theme: structuredClone(ODP_THEME),
    slides,
    coreProperties: readMeta(pkg.meta),
  };
}

function graphicFromDrawingPage(ctx: ReadContext, style: string | undefined): PptxFill | undefined {
  let fill: PptxFill | undefined;
  for (const p of ctx.styles.properties('drawing-page', style, 'drawing-page-properties')) {
    const kind = attr(p, ODF.draw, 'fill');
    if (kind === 'solid') {
      const c = color(attr(p, ODF.draw, 'fill-color'));
      if (c) fill = { type: 'solid', color: c };
    } else if (kind === 'gradient') {
      fill = gradient(ctx, attr(p, ODF.draw, 'fill-gradient-name')) ?? fill;
    }
  }
  return fill;
}

// ---------------------------------------------------------------------------------------------
// Writing

interface WriteContext {
  theme: PptxTheme;
  graphics: Map<string, string>;
  graphicStyles: XmlElement[];
  texts: Map<string, string>;
  textStyles: XmlElement[];
  gradients: XmlElement[];
  files: OdfExtraFile[];
  pages: XmlElement[];
}

const hex = (theme: PptxTheme, c: PptxColor | undefined): string | undefined => {
  if (!c) return undefined;
  if ('srgb' in c) return `#${c.srgb}`;
  const slot =
    { tx1: 'dk1', bg1: 'lt1', tx2: 'dk2', bg2: 'lt2', phClr: 'dk1' }[c.scheme] ?? c.scheme;
  const value = theme.colors[slot as keyof PptxTheme['colors']];
  return value ? `#${value}` : '#000000';
};

function fillAttrs(
  ctx: WriteContext,
  fill: PptxFill | undefined,
): Record<string, string | undefined> {
  if (!fill) return {};
  if (fill.type === 'none') return { 'draw:fill': 'none' };
  if (fill.type === 'solid')
    return { 'draw:fill': 'solid', 'draw:fill-color': hex(ctx.theme, fill.color) };
  const name = `Gradient_${ctx.gradients.length + 1}`;
  const first = fill.stops[0]?.color;
  const last = fill.stops.at(-1)?.color;
  // shortcut: ODF gradients have two colours; middle stops are dropped.
  ctx.gradients.push(
    el('draw:gradient', {
      'draw:name': name,
      'draw:style': fill.path ? 'radial' : 'linear',
      'draw:cx': fill.path ? '50%' : undefined,
      'draw:cy': fill.path ? '50%' : undefined,
      'draw:start-color': hex(ctx.theme, first),
      'draw:end-color': hex(ctx.theme, last),
      'draw:start-intensity': '100%',
      'draw:end-intensity': '100%',
      'draw:angle': fill.path
        ? undefined
        : `${Math.round((((90 - (fill.angle ?? 0)) % 360) + 360) % 360)}deg`,
      'draw:border': '0%',
    }),
  );
  return { 'draw:fill': 'gradient', 'draw:fill-gradient-name': name };
}

function graphicStyle(ctx: WriteContext, d: PptxShapeDrawing, text: boolean): string {
  const line = d.line;
  const lineFill = line?.fill;
  const attrs: Record<string, string | undefined> = {
    ...fillAttrs(ctx, d.fill ?? (text && !d.geometry ? { type: 'none' } : undefined)),
    'draw:stroke':
      lineFill?.type === 'none' || (!lineFill && text && !d.geometry)
        ? 'none'
        : line?.dash
          ? 'dash'
          : lineFill
            ? 'solid'
            : undefined,
    'svg:stroke-color': lineFill?.type === 'solid' ? hex(ctx.theme, lineFill.color) : undefined,
    'svg:stroke-width': line?.width ? ptOf(line.width) : undefined,
    'draw:textarea-vertical-align':
      d.text?.anchor === 't'
        ? 'top'
        : d.text?.anchor === 'b'
          ? 'bottom'
          : d.text?.anchor === 'ctr'
            ? 'middle'
            : undefined,
  };
  const key = JSON.stringify(attrs);
  let name = ctx.graphics.get(key);
  if (!name) {
    name = `gr${ctx.graphics.size + 1}`;
    ctx.graphics.set(key, name);
    ctx.graphicStyles.push(
      el(
        'style:style',
        { 'style:name': name, 'style:family': 'graphic' },
        el('style:graphic-properties', attrs),
      ),
    );
  }
  return name;
}

const PREFIX: Record<string, string> = {
  text: 'T',
  paragraph: 'P',
  'table-column': 'co',
  'table-cell': 'ce',
};

function textStyle(
  ctx: WriteContext,
  family: string,
  key: Record<string, unknown>,
  build: () => XmlElement,
): string {
  const k = family + JSON.stringify(key);
  let name = ctx.texts.get(k);
  if (!name) {
    name = `${PREFIX[family] ?? 'S'}${ctx.texts.size + 1}`;
    ctx.texts.set(k, name);
    const node = build();
    node.attributes.unshift(
      { name: 'style:name', value: name },
      { name: 'style:family', value: family },
    );
    ctx.textStyles.push(node);
  }
  return name;
}

const P_ALIGN: Record<string, string> = { l: 'start', ctr: 'center', r: 'end', just: 'justify' };

function paragraphsXml(ctx: WriteContext, body: PptxTextBody | undefined): ChildInput[] {
  if (!body) return [];
  const out: ChildInput[] = [];
  for (const p of body.paragraphs) {
    const runs = p.runs.map((r) => {
      const content = r.text
        .split('\v')
        .flatMap((part, i) => [i ? el('text:line-break') : undefined, part]);
      const props = {
        'fo:font-weight': r.bold ? 'bold' : undefined,
        'fo:font-style': r.italic ? 'italic' : undefined,
        'style:text-underline-style': r.underline ? 'solid' : undefined,
        'style:text-line-through-style': r.strike ? 'solid' : undefined,
        'fo:font-size': r.size ? `${r.size}pt` : undefined,
        'fo:font-family': r.font && !r.font.startsWith('+') ? r.font : undefined,
        'fo:color': hex(ctx.theme, r.color),
      };
      if (Object.values(props).every((v) => v === undefined)) return content;
      const name = textStyle(ctx, 'text', props, () =>
        el('style:style', {}, el('style:text-properties', props)),
      );
      return el('text:span', { 'text:style-name': name }, content);
    });
    const align = p.align && P_ALIGN[p.align];
    const style = align
      ? textStyle(ctx, 'paragraph', { align }, () =>
          el('style:style', {}, el('style:paragraph-properties', { 'fo:text-align': align })),
        )
      : undefined;
    const para = el('text:p', { 'text:style-name': style }, runs);
    if (p.bullet && p.bullet.type !== 'none') {
      let node: XmlElement = el('text:list-item', {}, para);
      for (let i = 0; i < (p.level ?? 0); i++)
        node = el('text:list-item', {}, el('text:list', {}, node));
      out.push(
        el(
          'text:list',
          { 'text:style-name': p.bullet.type === 'autoNum' ? 'L_number' : 'L_bullet' },
          node,
        ),
      );
    } else {
      out.push(para);
    }
  }
  return out;
}

function frameAttrs(x: PptxTransform | undefined): Record<string, string | undefined> {
  if (!x) return {};
  const w = x.cx / EMU;
  const h = x.cy / EMU;
  if (!x.rot)
    return {
      'svg:x': ptOf(x.x),
      'svg:y': ptOf(x.y),
      'svg:width': ptOf(x.cx),
      'svg:height': ptOf(x.cy),
    };
  const a = (-x.rot * Math.PI) / 180;
  const cx = x.x / EMU + w / 2;
  const cy = x.y / EMU + h / 2;
  const tx = cx - ((w / 2) * Math.cos(a) + (h / 2) * Math.sin(a));
  const ty = cy - (-(w / 2) * Math.sin(a) + (h / 2) * Math.cos(a));
  const r = (n: number) => Math.round(n * 100) / 100;
  return {
    'svg:width': ptOf(x.cx),
    'svg:height': ptOf(x.cy),
    'draw:transform': `rotate (${Math.round(a * 1e6) / 1e6}) translate (${r(tx)}pt ${r(ty)}pt)`,
  };
}

const EXT: Record<string, string> = {
  'image/png': 'png',
  'image/jpeg': 'jpg',
  'image/gif': 'gif',
  'image/svg+xml': 'svg',
  'image/bmp': 'bmp',
  'image/webp': 'webp',
};

function drawingXml(ctx: WriteContext, d: PptxDrawing): XmlElement | undefined {
  const common = { 'draw:name': d.name };
  switch (d.kind) {
    case 'pic': {
      const path = `Pictures/image${ctx.files.length + 1}.${EXT[d.image.contentType] ?? 'png'}`;
      ctx.files.push({ path, data: d.image.data, mediaType: d.image.contentType });
      return el(
        'draw:frame',
        { ...common, ...frameAttrs(d.xfrm) },
        el('draw:image', {
          'xlink:href': path,
          'xlink:type': 'simple',
          'xlink:show': 'embed',
          'xlink:actuate': 'onLoad',
        }),
        d.description && el('svg:desc', {}, d.description),
      );
    }
    case 'table':
      return el(
        'draw:frame',
        { ...common, ...frameAttrs(d.xfrm) },
        el(
          'table:table',
          {},
          d.columns.map((w) =>
            el('table:table-column', {
              'table:style-name': textStyle(ctx, 'table-column', { column: w }, () => {
                const node = el(
                  'style:style',
                  {},
                  el('style:table-column-properties', { 'style:column-width': ptOf(w) }),
                );
                return node;
              }),
            }),
          ),
          d.rows.map((row) =>
            el(
              'table:table-row',
              {},
              row.cells.map((cell) =>
                el(
                  'table:table-cell',
                  {
                    'table:style-name':
                      cell.fill?.type === 'solid'
                        ? textStyle(
                            ctx,
                            'table-cell',
                            { cell: hex(ctx.theme, cell.fill.color) },
                            () =>
                              el(
                                'style:style',
                                {},
                                el('style:graphic-properties', {
                                  'draw:fill': 'solid',
                                  'draw:fill-color': hex(
                                    ctx.theme,
                                    cell.fill!.type === 'solid' ? cell.fill!.color : undefined,
                                  ),
                                }),
                                el('style:table-cell-properties', {
                                  'fo:background-color': hex(
                                    ctx.theme,
                                    cell.fill!.type === 'solid' ? cell.fill!.color : undefined,
                                  ),
                                }),
                              ),
                          )
                        : undefined,
                  },
                  paragraphsXml(ctx, cell.text),
                ),
              ),
            ),
          ),
        ),
      );
    case 'group':
      return el(
        'draw:g',
        {},
        d.children.map((c) => drawingXml(ctx, c)),
      );
    case 'unknown':
      // shortcut: charts, SmartArt and other kept-from-file content are not written to .odp.
      return undefined;
    case 'sp': {
      if (d.connector || d.geometry === 'line') {
        const x = d.xfrm ?? { x: 0, y: 0, cx: 0, cy: 0 };
        const [x1, x2] = x.flipH ? [x.x + x.cx, x.x] : [x.x, x.x + x.cx];
        const [y1, y2] = x.flipV ? [x.y + x.cy, x.y] : [x.y, x.y + x.cy];
        return el('draw:line', {
          ...common,
          'draw:style-name': graphicStyle(ctx, d, false),
          'svg:x1': ptOf(x1),
          'svg:y1': ptOf(y1),
          'svg:x2': ptOf(x2),
          'svg:y2': ptOf(y2),
        });
      }
      const cls = d.placeholder
        ? {
            title: 'title',
            ctrTitle: 'title',
            subTitle: 'subtitle',
            body: 'outline',
            obj: 'outline',
          }[d.placeholder.type]
        : undefined;
      if (cls || d.textBox || !d.geometry) {
        return el(
          'draw:frame',
          {
            ...common,
            'presentation:class': cls,
            'draw:style-name': graphicStyle(ctx, d, true),
            ...frameAttrs(d.xfrm),
          },
          el('draw:text-box', {}, paragraphsXml(ctx, d.text)),
        );
      }
      const type = TO_ODF.get(d.geometry) ?? 'rectangle';
      return el(
        'draw:custom-shape',
        { ...common, 'draw:style-name': graphicStyle(ctx, d, false), ...frameAttrs(d.xfrm) },
        paragraphsXml(ctx, d.text),
        el('draw:enhanced-geometry', { 'svg:viewBox': '0 0 21600 21600', 'draw:type': type }),
      );
    }
  }
}

/** Writes the deck model Slides builds as an OpenDocument presentation. */
export function writeOdp(deck: PptxDeck): Uint8Array {
  const ctx: WriteContext = {
    theme: deck.theme,
    graphics: new Map(),
    graphicStyles: [],
    texts: new Map(),
    textStyles: [],
    gradients: [],
    files: [],
    pages: [],
  };
  const pageStyles: XmlElement[] = [];
  const pages = deck.slides.map((slide, i) => {
    const style = `dp${i + 1}`;
    pageStyles.push(
      el(
        'style:style',
        { 'style:name': style, 'style:family': 'drawing-page' },
        el('style:drawing-page-properties', {
          'presentation:visibility': slide.hidden ? 'hidden' : undefined,
          ...fillAttrs(ctx, slide.background ?? { type: 'solid', color: { scheme: 'bg1' } }),
        }),
      ),
    );
    return el(
      'draw:page',
      { 'draw:name': `page${i + 1}`, 'draw:style-name': style, 'draw:master-page-name': 'Default' },
      slide.drawings.map((d) => drawingXml(ctx, d)),
      slide.notes &&
        el(
          'presentation:notes',
          {},
          el(
            'draw:frame',
            {
              'presentation:class': 'notes',
              'svg:x': '2cm',
              'svg:y': '14cm',
              'svg:width': '17cm',
              'svg:height': '12cm',
            },
            el(
              'draw:text-box',
              {},
              slide.notes.split('\n').map((line) => el('text:p', {}, line)),
            ),
          ),
        ),
    );
  });
  const listStyle = (name: string, numbered: boolean) =>
    el(
      'text:list-style',
      { 'style:name': name },
      Array.from({ length: 9 }, (_, level) =>
        numbered
          ? el('text:list-level-style-number', {
              'text:level': level + 1,
              'style:num-format': '1',
              'style:num-suffix': '.',
            })
          : el('text:list-level-style-bullet', {
              'text:level': level + 1,
              'text:bullet-char': '•',
            }),
      ),
    );
  const content = el(
    'office:document-content',
    { ...ODF_XMLNS, 'office:version': '1.3' },
    el(
      'office:automatic-styles',
      {},
      pageStyles,
      ctx.graphicStyles,
      ctx.textStyles,
      listStyle('L_bullet', false),
      listStyle('L_number', true),
    ),
    el('office:body', {}, el('office:presentation', {}, pages)),
  );
  const styles = el(
    'office:document-styles',
    { ...ODF_XMLNS, 'office:version': '1.3' },
    el(
      'office:styles',
      {},
      ctx.gradients,
      el(
        'style:default-style',
        { 'style:family': 'graphic' },
        el('style:text-properties', {
          'fo:font-family': deck.theme.minorFont,
          'fo:font-size': '18pt',
        }),
      ),
    ),
    el(
      'office:automatic-styles',
      {},
      el(
        'style:page-layout',
        { 'style:name': 'PM1' },
        el('style:page-layout-properties', {
          'fo:page-width': ptOf(deck.slideSize.cx),
          'fo:page-height': ptOf(deck.slideSize.cy),
          'style:print-orientation':
            deck.slideSize.cx >= deck.slideSize.cy ? 'landscape' : 'portrait',
          'fo:margin-top': '0pt',
          'fo:margin-bottom': '0pt',
          'fo:margin-left': '0pt',
          'fo:margin-right': '0pt',
        }),
      ),
    ),
    el(
      'office:master-styles',
      {},
      el('style:master-page', { 'style:name': 'Default', 'style:page-layout-name': 'PM1' }),
    ),
  );
  return writeOdfPackage(
    MIMETYPES.odp,
    { content, styles, meta: metaXml(deck.coreProperties ?? {}) },
    ctx.files,
  );
}
