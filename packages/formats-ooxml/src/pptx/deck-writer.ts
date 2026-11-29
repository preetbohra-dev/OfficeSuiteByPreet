import { addDocProps } from '../core-properties';
import { CT, NS, REL } from '../namespaces';
import { OpcPackage } from '../opc';
import {
  createDocument,
  el,
  localName,
  parseXml,
  type ChildInput,
  type XmlElement,
  type XmlNode,
} from '../xml';
import {
  THEME_COLOR_SLOTS,
  type PptxAnimation,
  type PptxCarriedRelationship,
  type PptxColor,
  type PptxDeck,
  type PptxDeckSlide,
  type PptxDrawing,
  type PptxFill,
  type PptxLayoutDefinition,
  type PptxLine,
  type PptxParagraph,
  type PptxRun,
  type PptxTextBody,
  type PptxTheme,
  type PptxTransform,
  type PptxTransition,
} from './deck-model';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const PML = 'application/vnd.openxmlformats-officedocument.presentationml.';
const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const P14_NS = 'http://schemas.microsoft.com/office/powerpoint/2010/main';
const TABLE_URI = 'http://schemas.openxmlformats.org/drawingml/2006/table';
const NSATTRS = { 'xmlns:a': NS.a, 'xmlns:r': NS.r, 'xmlns:p': NS.p };

export const PPTX_REL = {
  notesSlide: R + 'notesSlide',
  notesMaster: R + 'notesMaster',
  presProps: R + 'presProps',
  viewProps: R + 'viewProps',
  tableStyles: R + 'tableStyles',
} as const;

export const PPTX_CT = {
  notesSlide: PML + 'notesSlide+xml',
  notesMaster: PML + 'notesMaster+xml',
  presProps: PML + 'presProps+xml',
  viewProps: PML + 'viewProps+xml',
  tableStyles: PML + 'tableStyles+xml',
} as const;

const EMU_PER_PT = 12700;

/** The layouts written when a deck does not supply its own, scaled to the slide size. */
export function standardPptxLayouts(size: { cx: number; cy: number }): PptxLayoutDefinition[] {
  const { cx, cy } = size;
  const m = Math.round(cx * 0.0667);
  const w = cx - 2 * m;
  const box = (x: number, y: number, bw: number, bh: number): PptxTransform => ({
    x: Math.round(x),
    y: Math.round(y),
    cx: Math.round(bw),
    cy: Math.round(bh),
  });
  const title = box(m, cy * 0.06, w, cy * 0.18);
  const bodyY = cy * 0.27;
  const bodyH = cy * 0.66;
  const half = (w - m * 0.5) / 2;
  return [
    {
      type: 'title',
      name: 'Title Slide',
      placeholders: [
        { type: 'ctrTitle', xfrm: box(m * 1.5, cy * 0.24, cx - 3 * m, cy * 0.3) },
        { type: 'subTitle', idx: 1, xfrm: box(m * 1.5, cy * 0.56, cx - 3 * m, cy * 0.18) },
      ],
    },
    {
      type: 'obj',
      name: 'Title and Content',
      placeholders: [
        { type: 'title', xfrm: title },
        { type: 'obj', idx: 1, xfrm: box(m, bodyY, w, bodyH) },
      ],
    },
    {
      type: 'secHead',
      name: 'Section Header',
      placeholders: [
        { type: 'title', xfrm: box(m, cy * 0.3, w, cy * 0.3) },
        { type: 'body', idx: 1, xfrm: box(m, cy * 0.62, w, cy * 0.14) },
      ],
    },
    {
      type: 'twoObj',
      name: 'Two Content',
      placeholders: [
        { type: 'title', xfrm: title },
        { type: 'obj', idx: 1, xfrm: box(m, bodyY, half, bodyH) },
        { type: 'obj', idx: 2, xfrm: box(m + half + m * 0.5, bodyY, half, bodyH) },
      ],
    },
    {
      type: 'twoTxTwoObj',
      name: 'Comparison',
      placeholders: [
        { type: 'title', xfrm: title },
        { type: 'body', idx: 1, xfrm: box(m, bodyY, half, cy * 0.1) },
        { type: 'obj', idx: 2, xfrm: box(m, bodyY + cy * 0.12, half, bodyH - cy * 0.12) },
        { type: 'body', idx: 3, xfrm: box(m + half + m * 0.5, bodyY, half, cy * 0.1) },
        {
          type: 'obj',
          idx: 4,
          xfrm: box(m + half + m * 0.5, bodyY + cy * 0.12, half, bodyH - cy * 0.12),
        },
      ],
    },
    { type: 'titleOnly', name: 'Title Only', placeholders: [{ type: 'title', xfrm: title }] },
    { type: 'blank', name: 'Blank', placeholders: [] },
  ];
}

// ---------------------------------------------------------------------------------------------
// DrawingML building blocks

const emu = (n: number) => Math.round(n);

function colorEl(color: PptxColor): XmlElement {
  return 'srgb' in color
    ? el('a:srgbClr', { val: color.srgb.toUpperCase() })
    : el('a:schemeClr', { val: color.scheme });
}

function fillEl(fill: PptxFill | undefined): XmlElement | undefined {
  if (!fill) return undefined;
  if (fill.type === 'none') return el('a:noFill');
  if (fill.type === 'solid') return el('a:solidFill', {}, colorEl(fill.color));
  return el(
    'a:gradFill',
    { rotWithShape: 1 },
    el(
      'a:gsLst',
      {},
      fill.stops.map((s) => el('a:gs', { pos: Math.round(s.pos * 100000) }, colorEl(s.color))),
    ),
    fill.path
      ? el(
          'a:path',
          { path: fill.path },
          el('a:fillToRect', { l: 50000, t: 50000, r: 50000, b: 50000 }),
        )
      : el('a:lin', { ang: Math.round((fill.angle ?? 0) * 60000), scaled: 0 }),
  );
}

function lineEl(line: PptxLine | undefined): XmlElement | undefined {
  if (!line) return undefined;
  return el(
    'a:ln',
    { w: line.width === undefined ? undefined : emu(line.width) },
    fillEl(line.fill),
    line.dash && el('a:prstDash', { val: line.dash }),
    line.headEnd && el('a:headEnd', { type: line.headEnd }),
    line.tailEnd && el('a:tailEnd', { type: line.tailEnd }),
  );
}

function xfrmEl(name: string, x: PptxTransform, group = false): XmlElement {
  return el(
    name,
    {
      rot: x.rot ? Math.round(x.rot * 60000) : undefined,
      flipH: x.flipH ? 1 : undefined,
      flipV: x.flipV ? 1 : undefined,
    },
    el('a:off', { x: emu(x.x), y: emu(x.y) }),
    el('a:ext', { cx: emu(x.cx), cy: emu(x.cy) }),
    group && el('a:chOff', { x: emu(x.x), y: emu(x.y) }),
    group && el('a:chExt', { cx: emu(x.cx), cy: emu(x.cy) }),
  );
}

function runProps(run: PptxRun | undefined, name = 'a:rPr'): XmlElement {
  return el(
    name,
    {
      lang: 'en-US',
      sz: run?.size === undefined ? undefined : Math.round(run.size * 100),
      b: run?.bold === undefined ? undefined : run.bold ? 1 : 0,
      i: run?.italic === undefined ? undefined : run.italic ? 1 : 0,
      u: run?.underline === undefined ? undefined : run.underline ? 'sng' : 'none',
      strike: run?.strike === undefined ? undefined : run.strike ? 'sngStrike' : 'noStrike',
      dirty: 0,
    },
    run?.color && el('a:solidFill', {}, colorEl(run.color)),
    run?.font && el('a:latin', { typeface: run.font }),
  );
}

function paragraphEl(p: PptxParagraph, explicitIndent: boolean): XmlElement {
  const level = p.level ?? 0;
  const bulleted = p.bullet !== undefined && p.bullet.type !== 'none';
  const indentAttrs =
    explicitIndent && p.bullet !== undefined
      ? bulleted
        ? { marL: 285750 + level * 457200, indent: -285750 }
        : { marL: level * 457200, indent: 0 }
      : {};
  const hasPPr = p.align !== undefined || level > 0 || p.bullet !== undefined;
  const runs: XmlElement[] = [];
  for (const run of p.runs) {
    const pieces = run.text.split('\n');
    pieces.forEach((piece, i) => {
      if (i > 0) runs.push(el('a:br', {}, runProps(run)));
      if (piece) runs.push(el('a:r', {}, runProps(run), el('a:t', {}, piece)));
    });
  }
  return el(
    'a:p',
    {},
    hasPPr &&
      el(
        'a:pPr',
        { ...indentAttrs, lvl: level > 0 ? level : undefined, algn: p.align },
        p.bullet?.type === 'none' && el('a:buNone'),
        p.bullet?.type === 'char' && [
          el('a:buFont', { typeface: 'Arial' }),
          el('a:buChar', { char: p.bullet.char }),
        ],
        p.bullet?.type === 'autoNum' && el('a:buAutoNum', { type: 'arabicPeriod' }),
      ),
    runs,
    el('a:endParaRPr', {
      lang: 'en-US',
      sz: p.runs.at(-1)?.size === undefined ? undefined : Math.round(p.runs.at(-1)!.size! * 100),
      dirty: 0,
    }),
  );
}

function textBodyEl(
  name: string,
  body: PptxTextBody | undefined,
  explicitIndent: boolean,
  bodyAttrs: Record<string, string | number | undefined> = {},
): XmlElement {
  const paragraphs = body?.paragraphs.length ? body.paragraphs : [{ runs: [] }];
  return el(
    name,
    {},
    el('a:bodyPr', { ...bodyAttrs, anchor: body?.anchor }),
    el('a:lstStyle'),
    paragraphs.map((p) => paragraphEl(p, explicitIndent)),
  );
}

function phEl(ph: { type: string; idx?: number }): XmlElement {
  return el('p:ph', { type: ph.type === 'obj' ? undefined : ph.type, idx: ph.idx });
}

// ---------------------------------------------------------------------------------------------

interface SlideContext {
  pkg: OpcPackage;
  part: string;
  media: { next: number };
  carried: Map<string, string>;
}

const IMAGE_EXT: Record<string, string> = {
  'image/png': 'png',
  'image/jpeg': 'jpeg',
  'image/gif': 'gif',
  'image/bmp': 'bmp',
  'image/svg+xml': 'svg',
  'image/webp': 'webp',
  'image/tiff': 'tiff',
};

/** Copies a carried part (once per package) and returns its new part name. */
function copyCarriedPart(
  ctx: SlideContext,
  part: NonNullable<PptxCarriedRelationship['part']>,
): string {
  const existing = ctx.carried.get(part.name);
  if (existing) return existing;
  let name = part.name;
  if (ctx.pkg.hasPart(name)) {
    const dot = name.lastIndexOf('.');
    let n = 2;
    while (ctx.pkg.hasPart(`${name.slice(0, dot)}_${n}${name.slice(dot)}`)) n++;
    name = `${name.slice(0, dot)}_${n}${name.slice(dot)}`;
  }
  ctx.carried.set(part.name, name);
  ctx.pkg.writePart(name, part.data, part.contentType);
  for (const rel of part.relationships) {
    if (rel.external !== undefined) {
      ctx.pkg.addRelationship(name, rel.type, rel.external, { external: true, id: rel.id });
    } else if (rel.part) {
      ctx.pkg.addRelationship(name, rel.type, copyCarriedPart(ctx, rel.part), { id: rel.id });
    } else if (rel.back && ctx.carried.has(rel.back)) {
      ctx.pkg.addRelationship(name, rel.type, ctx.carried.get(rel.back)!, { id: rel.id });
    }
  }
  return name;
}

function remapRelIds(node: XmlNode, ids: Map<string, string>): void {
  if (node.type !== 'element') return;
  for (const a of node.attributes) {
    if (a.namespace === NS.r || (a.name.startsWith('r:') && !a.namespace)) {
      const mapped = ids.get(a.value);
      if (mapped) a.value = mapped;
    }
  }
  for (const c of node.children) remapRelIds(c, ids);
}

function patchTransform(root: XmlElement, xfrm: PptxTransform): void {
  // The first a:off/a:ext pair under the drawing's own transform holds its box.
  const visit = (node: XmlElement): boolean => {
    const local = localName(node.name);
    if (local === 'xfrm') {
      for (const c of node.children) {
        if (c.type !== 'element') continue;
        const name = localName(c.name);
        const set = (k: string, v: number) => {
          const attr = c.attributes.find((a) => a.name === k);
          if (attr) attr.value = String(emu(v));
        };
        if (name === 'off') {
          set('x', xfrm.x);
          set('y', xfrm.y);
        } else if (name === 'ext') {
          set('cx', xfrm.cx);
          set('cy', xfrm.cy);
        }
      }
      return true;
    }
    for (const c of node.children) if (c.type === 'element' && visit(c)) return true;
    return false;
  };
  visit(root);
}

function unknownEl(ctx: SlideContext, drawing: Extract<PptxDrawing, { kind: 'unknown' }>) {
  const doc = parseXml(
    `<w:root xmlns:w="urn:workdeck" xmlns:a="${NS.a}" xmlns:r="${NS.r}" xmlns:p="${NS.p}">${drawing.xml}</w:root>`,
  );
  const element = doc.root.children.find((c): c is XmlElement => c.type === 'element');
  if (!element) return undefined;
  const ids = new Map<string, string>();
  for (const rel of drawing.relationships) {
    if (rel.external !== undefined) {
      ids.set(
        rel.id,
        ctx.pkg.addRelationship(ctx.part, rel.type, rel.external, { external: true }).id,
      );
    } else if (rel.part) {
      ids.set(
        rel.id,
        ctx.pkg.addRelationship(ctx.part, rel.type, copyCarriedPart(ctx, rel.part)).id,
      );
    }
  }
  remapRelIds(element, ids);
  if (drawing.xfrm) patchTransform(element, drawing.xfrm);
  return element;
}

function drawingEl(ctx: SlideContext, d: PptxDrawing): XmlElement | undefined {
  const cNvPr = (extra: Record<string, string | undefined> = {}) =>
    el('p:cNvPr', { id: d.id, name: d.name, ...extra });
  switch (d.kind) {
    case 'sp': {
      const spPr = el(
        'p:spPr',
        {},
        d.xfrm && xfrmEl('a:xfrm', d.xfrm),
        d.geometry &&
          el(
            'a:prstGeom',
            { prst: d.geometry },
            el(
              'a:avLst',
              {},
              Object.entries(d.adjust ?? {}).map(([name, v]) =>
                el('a:gd', { name, fmla: `val ${Math.round(v)}` }),
              ),
            ),
          ),
        fillEl(d.fill),
        lineEl(d.line),
      );
      if (d.connector) {
        return el(
          'p:cxnSp',
          {},
          el('p:nvCxnSpPr', {}, cNvPr(), el('p:cNvCxnSpPr'), el('p:nvPr')),
          spPr,
        );
      }
      return el(
        'p:sp',
        {},
        el(
          'p:nvSpPr',
          {},
          cNvPr(),
          d.placeholder
            ? el('p:cNvSpPr', {}, el('a:spLocks', { noGrp: 1 }))
            : el('p:cNvSpPr', { txBox: d.textBox ? 1 : undefined }),
          el('p:nvPr', {}, d.placeholder && phEl(d.placeholder)),
        ),
        spPr,
        (d.text || d.placeholder || d.textBox) &&
          textBodyEl('p:txBody', d.text, !d.placeholder, d.textBox ? { wrap: 'square' } : {}),
      );
    }
    case 'pic': {
      const ext = IMAGE_EXT[d.image.contentType] ?? 'bin';
      let name = `/ppt/media/image${ctx.media.next++}.${ext}`;
      // A carried design may already use the name.
      while (ctx.pkg.hasPart(name)) name = `/ppt/media/image${ctx.media.next++}.${ext}`;
      ctx.pkg.writePart(name, d.image.data, d.image.contentType);
      const rel = ctx.pkg.addRelationship(ctx.part, REL.image, name);
      return el(
        'p:pic',
        {},
        el(
          'p:nvPicPr',
          {},
          cNvPr({ descr: d.description }),
          el('p:cNvPicPr', {}, el('a:picLocks', { noChangeAspect: 1 })),
          el('p:nvPr'),
        ),
        el(
          'p:blipFill',
          {},
          el('a:blip', { 'r:embed': rel.id }),
          el('a:stretch', {}, el('a:fillRect')),
        ),
        el(
          'p:spPr',
          {},
          d.xfrm && xfrmEl('a:xfrm', d.xfrm),
          el('a:prstGeom', { prst: 'rect' }, el('a:avLst')),
        ),
      );
    }
    case 'table': {
      const x = d.xfrm ?? { x: 0, y: 0, cx: 0, cy: 0 };
      return el(
        'p:graphicFrame',
        {},
        el(
          'p:nvGraphicFramePr',
          {},
          cNvPr(),
          el('p:cNvGraphicFramePr', {}, el('a:graphicFrameLocks', { noGrp: 1 })),
          el('p:nvPr'),
        ),
        el(
          'p:xfrm',
          {},
          el('a:off', { x: emu(x.x), y: emu(x.y) }),
          el('a:ext', { cx: emu(x.cx), cy: emu(x.cy) }),
        ),
        el(
          'a:graphic',
          {},
          el(
            'a:graphicData',
            { uri: TABLE_URI },
            el(
              'a:tbl',
              {},
              el('a:tblPr', { firstRow: 1, bandRow: 1 }),
              el(
                'a:tblGrid',
                {},
                d.columns.map((w) => el('a:gridCol', { w: emu(w) })),
              ),
              d.rows.map((row) =>
                el(
                  'a:tr',
                  { h: emu(row.height) },
                  row.cells.map((cell) =>
                    el(
                      'a:tc',
                      {},
                      textBodyEl('a:txBody', cell.text, true),
                      el('a:tcPr', {}, fillEl(cell.fill)),
                    ),
                  ),
                ),
              ),
            ),
          ),
        ),
      );
    }
    case 'group': {
      const box = d.xfrm ?? { x: 0, y: 0, cx: 0, cy: 0 };
      return el(
        'p:grpSp',
        {},
        el('p:nvGrpSpPr', {}, cNvPr(), el('p:cNvGrpSpPr'), el('p:nvPr')),
        el('p:grpSpPr', {}, xfrmEl('a:xfrm', box, true)),
        d.children.map((c) => drawingEl(ctx, c)),
      );
    }
    case 'unknown':
      return unknownEl(ctx, d);
  }
}

function groupProps(): XmlElement[] {
  return [
    el('p:nvGrpSpPr', {}, el('p:cNvPr', { id: 1, name: '' }), el('p:cNvGrpSpPr'), el('p:nvPr')),
    el(
      'p:grpSpPr',
      {},
      el(
        'a:xfrm',
        {},
        el('a:off', { x: 0, y: 0 }),
        el('a:ext', { cx: 0, cy: 0 }),
        el('a:chOff', { x: 0, y: 0 }),
        el('a:chExt', { cx: 0, cy: 0 }),
      ),
    ),
  ];
}

function backgroundEl(fill: PptxFill | undefined): XmlElement | undefined {
  if (!fill) return undefined;
  return el('p:bg', {}, el('p:bgPr', {}, fillEl(fill), el('a:effectLst')));
}

const TRANSITION_SPEED = (ms: number) => (ms <= 500 ? 'fast' : ms <= 750 ? 'med' : 'slow');

function transitionEl(t: PptxTransition | undefined): XmlElement | undefined {
  if (!t || t.type === 'other') return undefined;
  const dir = t.direction;
  let child: XmlElement | undefined;
  switch (t.type) {
    case 'fade':
      child = el('p:fade');
      break;
    case 'push':
      child = el('p:push', { dir: dir ?? 'u' });
      break;
    case 'wipe':
      child = el('p:wipe', { dir: dir ?? 'd' });
      break;
    case 'split': {
      const [orient, inOut] = (dir ?? 'horz-out').split('-');
      child = el('p:split', { orient: orient ?? 'horz', dir: inOut ?? 'out' });
      break;
    }
    case 'cut':
      child = el('p:cut');
      break;
  }
  const duration = t.duration ?? 700;
  return el(
    'p:transition',
    { spd: TRANSITION_SPEED(duration), 'p14:dur': Math.round(duration) },
    child,
  );
}

/** Fly In/Out direction (the side the shape enters from) to start offset and preset subtype. */
const FLY_OFFSET: Record<string, string> = {
  l: '0-#ppt_w/2',
  r: '1+#ppt_w/2',
  u: '0-#ppt_h/2',
  d: '1+#ppt_h/2',
};
export const FLY_SUBTYPE: Record<string, number> = { u: 1, r: 2, d: 4, l: 8 };

/**
 * A main-sequence timing tree PowerPoint understands: one click group per on-click
 * animation, effects as `p:set` (visibility) plus `p:animEffect` / `p:anim` for fades,
 * zooms and fly-ins.
 */
function timingEl(animations: PptxAnimation[] | undefined): XmlElement | undefined {
  if (!animations?.length) return undefined;
  let nextId = 3;
  const id = () => nextId++;
  const clicks: PptxAnimation[][] = [];
  for (const a of animations) {
    if (a.trigger === 'onClick' || clicks.length === 0) clicks.push([a]);
    else clicks.at(-1)!.push(a);
  }
  const effectNode = (a: PptxAnimation, delay: number) => {
    const dur = Math.round(a.duration ?? 500);
    const entr = a.presetClass === 'entr';
    const target = el('p:tgtEl', {}, el('p:spTgt', { spid: a.shapeId }));
    const behaviours: XmlElement[] = [];
    const visibility = el(
      'p:set',
      {},
      el(
        'p:cBhvr',
        {},
        el('p:cTn', { id: id(), dur: 1, fill: 'hold' }),
        target,
        el('p:attrNameLst', {}, el('p:attrName', {}, 'style.visibility')),
      ),
      el('p:to', {}, el('p:strVal', { val: entr ? 'visible' : 'hidden' })),
    );
    if (!entr) {
      // Hide at the end of the effect.
      const cTn = (visibility.children[0] as XmlElement).children[0] as XmlElement;
      cTn.children.push(el('p:stCondLst', {}, el('p:cond', { delay: dur - 1 })));
    }
    if (a.presetId === 10 || a.presetId === 53) {
      behaviours.push(
        el(
          'p:animEffect',
          { transition: entr ? 'in' : 'out', filter: 'fade' },
          el('p:cBhvr', {}, el('p:cTn', { id: id(), dur }), target),
        ),
      );
    }
    if (a.presetId === 2 || a.presetId === 53) {
      const axis = (attr: string, from: string, to: string) =>
        el(
          'p:anim',
          { calcmode: 'lin', valueType: 'num' },
          el(
            'p:cBhvr',
            { additive: 'base' },
            el('p:cTn', { id: id(), dur, fill: 'hold' }),
            target,
            el('p:attrNameLst', {}, el('p:attrName', {}, attr)),
          ),
          el(
            'p:tavLst',
            {},
            el('p:tav', { tm: 0 }, el('p:val', {}, el('p:strVal', { val: entr ? from : to }))),
            el('p:tav', { tm: 100000 }, el('p:val', {}, el('p:strVal', { val: entr ? to : from }))),
          ),
        );
      if (a.presetId === 53) {
        behaviours.push(axis('ppt_w', '0', '#ppt_w'), axis('ppt_h', '0', '#ppt_h'));
      } else {
        const d = a.direction ?? 'd';
        const off = FLY_OFFSET[d] ?? FLY_OFFSET.d!;
        behaviours.push(
          d === 'l' || d === 'r' ? axis('ppt_x', off, '#ppt_x') : axis('ppt_y', off, '#ppt_y'),
        );
      }
    }
    const nodeType =
      a.trigger === 'onClick'
        ? 'clickEffect'
        : a.trigger === 'withPrevious'
          ? 'withEffect'
          : 'afterEffect';
    const subtype = a.presetId === 2 ? FLY_SUBTYPE[a.direction ?? 'd'] : undefined;
    return {
      dur,
      node: el(
        'p:par',
        {},
        el(
          'p:cTn',
          {
            id: id(),
            presetID: a.presetId,
            presetClass: a.presetClass,
            presetSubtype: subtype ?? 0,
            fill: 'hold',
            grpId: 0,
            nodeType,
          },
          el('p:stCondLst', {}, el('p:cond', { delay })),
          el('p:childTnLst', {}, entr ? [visibility, behaviours] : [behaviours, visibility]),
        ),
      ),
    };
  };
  const clickPars = clicks.map((group) => {
    // Effects "with previous" share a start; "after previous" start when the last ends.
    const chains: { delay: number; nodes: XmlElement[] }[] = [];
    let cursor = 0;
    let lastEnd = 0;
    for (const a of group) {
      const startNewChain = chains.length === 0 || a.trigger === 'afterPrevious';
      if (startNewChain) {
        cursor = chains.length === 0 ? 0 : lastEnd;
        chains.push({ delay: cursor, nodes: [] });
      }
      const { dur, node } = effectNode(a, 0);
      chains.at(-1)!.nodes.push(node);
      lastEnd = Math.max(lastEnd, cursor + dur);
    }
    const firstIsClick = group[0]?.trigger === 'onClick';
    return el(
      'p:par',
      {},
      el(
        'p:cTn',
        { id: id(), fill: 'hold' },
        el(
          'p:stCondLst',
          {},
          el('p:cond', { delay: firstIsClick ? 'indefinite' : 0 }),
          !firstIsClick && el('p:cond', { evt: 'onBegin', delay: 0 }, el('p:tn', { val: 2 })),
        ),
        el(
          'p:childTnLst',
          {},
          chains.map((chain) =>
            el(
              'p:par',
              {},
              el(
                'p:cTn',
                { id: id(), fill: 'hold' },
                el('p:stCondLst', {}, el('p:cond', { delay: chain.delay })),
                el('p:childTnLst', {}, chain.nodes),
              ),
            ),
          ),
        ),
      ),
    );
  });
  const spids = [...new Set(animations.map((a) => a.shapeId))];
  return el(
    'p:timing',
    {},
    el(
      'p:tnLst',
      {},
      el(
        'p:par',
        {},
        el(
          'p:cTn',
          { id: 1, dur: 'indefinite', restart: 'never', nodeType: 'tmRoot' },
          el(
            'p:childTnLst',
            {},
            el(
              'p:seq',
              { concurrent: 1, nextAc: 'seek' },
              el(
                'p:cTn',
                { id: 2, dur: 'indefinite', nodeType: 'mainSeq' },
                el('p:childTnLst', {}, clickPars),
              ),
              el(
                'p:prevCondLst',
                {},
                el('p:cond', { evt: 'onPrev', delay: 0 }, el('p:tgtEl', {}, el('p:sldTgt'))),
              ),
              el(
                'p:nextCondLst',
                {},
                el('p:cond', { evt: 'onNext', delay: 0 }, el('p:tgtEl', {}, el('p:sldTgt'))),
              ),
            ),
          ),
        ),
      ),
    ),
    el(
      'p:bldLst',
      {},
      spids.map((spid) => el('p:bldP', { spid, grpId: 0, animBg: 1 })),
    ),
  );
}

function slideXml(ctx: SlideContext, slide: PptxDeckSlide): XmlElement {
  return el(
    'p:sld',
    {
      ...NSATTRS,
      'xmlns:mc': MC_NS,
      'xmlns:p14': P14_NS,
      'mc:Ignorable': 'p14',
      show: slide.hidden ? 0 : undefined,
    },
    el(
      'p:cSld',
      {},
      backgroundEl(slide.background),
      el(
        'p:spTree',
        {},
        groupProps(),
        slide.drawings.map((d) => drawingEl(ctx, d)),
      ),
    ),
    el('p:clrMapOvr', {}, el('a:masterClrMapping')),
    transitionEl(slide.transition),
    timingEl(slide.animations),
  );
}

function themeXml(theme: PptxTheme): XmlElement {
  return el(
    'a:theme',
    { 'xmlns:a': NS.a, name: theme.name },
    el(
      'a:themeElements',
      {},
      el(
        'a:clrScheme',
        { name: theme.name },
        THEME_COLOR_SLOTS.map((slot) =>
          el(`a:${slot}`, {}, el('a:srgbClr', { val: theme.colors[slot].toUpperCase() })),
        ),
      ),
      el(
        'a:fontScheme',
        { name: theme.name },
        el(
          'a:majorFont',
          {},
          el('a:latin', { typeface: theme.majorFont }),
          el('a:ea', { typeface: '' }),
          el('a:cs', { typeface: '' }),
        ),
        el(
          'a:minorFont',
          {},
          el('a:latin', { typeface: theme.minorFont }),
          el('a:ea', { typeface: '' }),
          el('a:cs', { typeface: '' }),
        ),
      ),
      el(
        'a:fmtScheme',
        { name: theme.name },
        el(
          'a:fillStyleLst',
          {},
          [1, 2, 3].map(() => phFill()),
        ),
        el(
          'a:lnStyleLst',
          {},
          [6350, 12700, 19050].map((w) => el('a:ln', { w }, phFill())),
        ),
        el(
          'a:effectStyleLst',
          {},
          [1, 2, 3].map(() => el('a:effectStyle', {}, el('a:effectLst'))),
        ),
        el(
          'a:bgFillStyleLst',
          {},
          [1, 2, 3].map(() => phFill()),
        ),
      ),
    ),
    el('a:objectDefaults'),
    el('a:extraClrSchemeLst'),
  );
}

function phFill(): XmlElement {
  return el('a:solidFill', {}, el('a:schemeClr', { val: 'phClr' }));
}

function levelStyle(lvl: number, sz: number, bullet: boolean, font: string): XmlElement {
  return el(
    `a:lvl${lvl}pPr`,
    bullet
      ? { marL: 285750 + (lvl - 1) * 457200, indent: -285750, algn: 'l' }
      : { marL: 0, indent: 0, algn: 'l' },
    el('a:lnSpc', {}, el('a:spcPct', { val: 90000 })),
    el('a:spcBef', {}, el('a:spcPts', { val: bullet ? 1000 : 0 })),
    bullet
      ? [el('a:buFont', { typeface: 'Arial' }), el('a:buChar', { char: '•' })]
      : el('a:buNone'),
    el(
      'a:defRPr',
      { sz, kern: 1200 },
      el('a:solidFill', {}, el('a:schemeClr', { val: 'tx1' })),
      el('a:latin', { typeface: font }),
    ),
  );
}

const CLR_MAP = {
  bg1: 'lt1',
  tx1: 'dk1',
  bg2: 'lt2',
  tx2: 'dk2',
  accent1: 'accent1',
  accent2: 'accent2',
  accent3: 'accent3',
  accent4: 'accent4',
  accent5: 'accent5',
  accent6: 'accent6',
  hlink: 'hlink',
  folHlink: 'folHlink',
};

function placeholderSp(
  id: number,
  name: string,
  ph: { type: string; idx?: number },
  xfrm: PptxTransform | undefined,
  anchor?: 't' | 'ctr' | 'b',
): XmlElement {
  return el(
    'p:sp',
    {},
    el(
      'p:nvSpPr',
      {},
      el('p:cNvPr', { id, name }),
      el('p:cNvSpPr', {}, el('a:spLocks', { noGrp: 1 })),
      el('p:nvPr', {}, phEl(ph)),
    ),
    el('p:spPr', {}, xfrm && xfrmEl('a:xfrm', xfrm)),
    textBodyEl('p:txBody', undefined, false, { anchor }),
  );
}

function masterXml(size: { cx: number; cy: number }, layoutRelIds: string[]): XmlElement {
  const [, obj] = standardPptxLayouts(size);
  const title = obj!.placeholders[0]!.xfrm;
  const body = obj!.placeholders[1]!.xfrm;
  return el(
    'p:sldMaster',
    NSATTRS,
    el(
      'p:cSld',
      {},
      el('p:bg', {}, el('p:bgRef', { idx: 1001 }, el('a:schemeClr', { val: 'bg1' }))),
      el(
        'p:spTree',
        {},
        groupProps(),
        placeholderSp(2, 'Title Placeholder 1', { type: 'title' }, title, 'ctr'),
        placeholderSp(3, 'Text Placeholder 2', { type: 'body', idx: 1 }, body),
      ),
    ),
    el('p:clrMap', CLR_MAP),
    el(
      'p:sldLayoutIdLst',
      {},
      layoutRelIds.map((rid, i) => el('p:sldLayoutId', { id: 2147483649 + i, 'r:id': rid })),
    ),
    el(
      'p:txStyles',
      {},
      el('p:titleStyle', {}, levelStyle(1, 4400, false, '+mj-lt')),
      el(
        'p:bodyStyle',
        {},
        [1, 2, 3, 4, 5].map((l) =>
          levelStyle(l, [2800, 2400, 2000, 2000, 2000][l - 1]!, true, '+mn-lt'),
        ),
      ),
      el('p:otherStyle', {}, el('a:defPPr', {}, el('a:defRPr', { lang: 'en-US' }))),
    ),
  );
}

function layoutXml(layout: PptxLayoutDefinition): XmlElement {
  return el(
    'p:sldLayout',
    { ...NSATTRS, type: layout.type, preserve: 1 },
    el(
      'p:cSld',
      { name: layout.name },
      el(
        'p:spTree',
        {},
        groupProps(),
        layout.placeholders.map((ph, i) =>
          placeholderSp(
            i + 2,
            `${ph.type === 'ctrTitle' || ph.type === 'title' ? 'Title' : 'Placeholder'} ${i + 1}`,
            ph,
            ph.xfrm,
            ph.type === 'ctrTitle' ? 'b' : undefined,
          ),
        ),
      ),
    ),
    el('p:clrMapOvr', {}, el('a:masterClrMapping')),
  );
}

function notesMasterXml(): XmlElement {
  return el(
    'p:notesMaster',
    NSATTRS,
    el(
      'p:cSld',
      {},
      el(
        'p:spTree',
        {},
        groupProps(),
        placeholderSp(
          2,
          'Slide Image Placeholder 1',
          { type: 'sldImg', idx: 2 },
          {
            x: 685800,
            y: 1143000,
            cx: 5486400,
            cy: 3086100,
          },
        ),
        placeholderSp(
          3,
          'Notes Placeholder 2',
          { type: 'body', idx: 3 },
          {
            x: 685800,
            y: 4400550,
            cx: 5486400,
            cy: 3600450,
          },
        ),
      ),
    ),
    el('p:clrMap', CLR_MAP),
  );
}

function notesSlideXml(notes: string): XmlElement {
  const body: PptxTextBody = {
    paragraphs: notes.split('\n').map((text) => ({ runs: text ? [{ text }] : [] })),
  };
  return el(
    'p:notes',
    NSATTRS,
    el(
      'p:cSld',
      {},
      el(
        'p:spTree',
        {},
        groupProps(),
        el(
          'p:sp',
          {},
          el(
            'p:nvSpPr',
            {},
            el('p:cNvPr', { id: 2, name: 'Slide Image Placeholder 1' }),
            el('p:cNvSpPr', {}, el('a:spLocks', { noGrp: 1, noRot: 1, noChangeAspect: 1 })),
            el('p:nvPr', {}, el('p:ph', { type: 'sldImg' })),
          ),
          el('p:spPr'),
        ),
        el(
          'p:sp',
          {},
          el(
            'p:nvSpPr',
            {},
            el('p:cNvPr', { id: 3, name: 'Notes Placeholder 2' }),
            el('p:cNvSpPr', {}, el('a:spLocks', { noGrp: 1 })),
            el('p:nvPr', {}, el('p:ph', { type: 'body', idx: 1 })),
          ),
          el('p:spPr'),
          textBodyEl('p:txBody', body, false),
        ),
      ),
    ),
    el('p:clrMapOvr', {}, el('a:masterClrMapping')),
  );
}

/** Builds a .pptx package from a deck. */
export function createPptxDeckPackage(deck: PptxDeck): OpcPackage {
  const size = deck.slideSize;
  const layouts = deck.layouts?.length ? deck.layouts : standardPptxLayouts(size);
  const pkg = OpcPackage.create();
  const pres = '/ppt/presentation.xml';
  let master = '/ppt/slideMasters/slideMaster1.xml';
  let theme = '/ppt/theme/theme1.xml';
  const media = { next: 1 };
  const carried = new Map<string, string>();

  let layoutParts: string[];
  /** Layout part for a slide: its own design layout, else the first with its type. */
  let layoutFor: (slide: PptxDeckSlide) => string;
  if (deck.design) {
    // The template's master, layouts and theme go in as they were.
    const ctx: SlideContext = { pkg, part: pres, media, carried };
    master = copyCarriedPart(ctx, deck.design.master);
    const themeRel = deck.design.master.relationships.find((r) => r.type === REL.theme);
    theme = (themeRel?.part && carried.get(themeRel.part.name)) ?? theme;
    const design = deck.design.layouts.filter((l) => carried.has(l.part));
    layoutParts = design.map((l) => carried.get(l.part)!);
    layoutFor = (slide) =>
      carried.get(slide.layoutPart ?? '') ??
      carried.get((design.find((l) => l.type === slide.layoutType) ?? design[0])?.part ?? '') ??
      layoutParts[0]!;
  } else {
    layoutParts = layouts.map((_, i) => `/ppt/slideLayouts/slideLayout${i + 1}.xml`);
    const layoutRelIds = layoutParts.map(
      (part) => pkg.addRelationship(master, REL.slideLayout, part).id,
    );
    pkg.addRelationship(master, REL.theme, theme);
    pkg.writeXml(master, createDocument(masterXml(size, layoutRelIds)), CT.pptxSlideMaster);
    layouts.forEach((layout, i) => {
      pkg.writeXml(layoutParts[i]!, createDocument(layoutXml(layout)), CT.pptxSlideLayout);
      pkg.addRelationship(layoutParts[i]!, REL.slideMaster, master);
    });
    pkg.writeXml(theme, createDocument(themeXml(deck.theme)), CT.theme);
    layoutFor = (slide) =>
      layoutParts[
        Math.max(
          0,
          layouts.findIndex((l) => l.type === slide.layoutType),
        )
      ]!;
  }

  const masterRel = pkg.addRelationship(pres, REL.slideMaster, master);
  const hasNotes = deck.slides.some((s) => s.notes);
  let notesMasterRelId: string | undefined;
  const notesMaster = '/ppt/notesMasters/notesMaster1.xml';
  if (hasNotes) {
    let notesTheme = '/ppt/theme/theme2.xml';
    for (let n = 3; pkg.hasPart(notesTheme); n++) notesTheme = `/ppt/theme/theme${n}.xml`;
    pkg.writeXml(notesMaster, createDocument(notesMasterXml()), PPTX_CT.notesMaster);
    pkg.writeXml(notesTheme, createDocument(themeXml(deck.theme)), CT.theme);
    pkg.addRelationship(notesMaster, REL.theme, notesTheme);
    notesMasterRelId = pkg.addRelationship(pres, PPTX_REL.notesMaster, notesMaster).id;
  }

  const slideIds = deck.slides.map((slide, i) => {
    const part = `/ppt/slides/slide${i + 1}.xml`;
    pkg.addRelationship(part, REL.slideLayout, layoutFor(slide));
    const xml = slideXml({ pkg, part, media, carried }, slide);
    pkg.writeXml(part, createDocument(xml), CT.pptxSlide);
    if (slide.notes) {
      const notesPart = `/ppt/notesSlides/notesSlide${i + 1}.xml`;
      pkg.writeXml(notesPart, createDocument(notesSlideXml(slide.notes)), PPTX_CT.notesSlide);
      pkg.addRelationship(notesPart, PPTX_REL.notesMaster, notesMaster);
      pkg.addRelationship(notesPart, REL.slide, part);
      pkg.addRelationship(part, PPTX_REL.notesSlide, notesPart);
    }
    const rel = pkg.addRelationship(pres, REL.slide, part);
    return el('p:sldId', { id: 256 + i, 'r:id': rel.id });
  });

  pkg.writeXml(
    '/ppt/presProps.xml',
    createDocument(el('p:presentationPr', NSATTRS)),
    PPTX_CT.presProps,
  );
  pkg.addRelationship(pres, PPTX_REL.presProps, '/ppt/presProps.xml');
  pkg.writeXml(
    '/ppt/tableStyles.xml',
    createDocument(
      el('a:tblStyleLst', { 'xmlns:a': NS.a, def: '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}' }),
    ),
    PPTX_CT.tableStyles,
  );
  pkg.addRelationship(pres, PPTX_REL.tableStyles, '/ppt/tableStyles.xml');
  pkg.addRelationship(pres, REL.theme, theme);

  const children: ChildInput[] = [
    el('p:sldMasterIdLst', {}, el('p:sldMasterId', { id: 2147483648, 'r:id': masterRel.id })),
    notesMasterRelId &&
      el('p:notesMasterIdLst', {}, el('p:notesMasterId', { 'r:id': notesMasterRelId })),
    slideIds.length > 0 && el('p:sldIdLst', {}, slideIds),
    el('p:sldSz', { cx: size.cx, cy: size.cy }),
    el('p:notesSz', { cx: 6858000, cy: 9144000 }),
  ];
  pkg.writeXml(
    pres,
    createDocument(el('p:presentation', { ...NSATTRS, saveSubsetFonts: 1 }, children)),
    CT.pptxMain,
  );
  pkg.addRelationship('/', REL.officeDocument, pres);
  addDocProps(pkg, deck.coreProperties ?? {});
  return pkg;
}

/** Writes a deck to .pptx bytes. */
export function writePptxDeck(deck: PptxDeck): Uint8Array {
  return createPptxDeckPackage(deck).save();
}

/** Points to EMU. */
export const ptToEmu = (pt: number) => Math.round(pt * EMU_PER_PT);
/** EMU to points. */
export const emuToPt = (value: number) => value / EMU_PER_PT;
