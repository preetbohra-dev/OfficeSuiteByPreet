import {
  emuToPt,
  ptToEmu,
  readPptxDeck,
  writePptxDeck,
  type PptxAnimation,
  type PptxColor,
  type PptxDeck,
  type PptxDeckSlide,
  type PptxDesign,
  type PptxDesignLayout,
  type PptxDrawing,
  type PptxFill,
  type PptxLayoutDefinition,
  type PptxParagraph,
  type PptxTextBody,
  type PptxTheme,
  type PptxTransform,
  type PptxUnknownDrawing,
} from '@workdeck/formats-ooxml';
import { readOdp, writeOdp } from '@workdeck/formats-odf';
import { unionBounds } from '../model/geometry';
import { LAYOUTS, layoutFromPptxType, layoutInfo, layoutPlaceholders } from '../model/layouts';
import { newId } from '../model/ops';
import type { MediaStore } from '../model/store';
import { THEMES } from '../model/themes';
import type {
  Animation,
  AnimationEffect,
  AutoShape,
  ColorValue,
  Design,
  DesignLayout,
  Fill,
  GradientFill,
  LayoutPlaceholder,
  LayoutId,
  Paragraph,
  PlaceholderRole,
  Presentation,
  Shape,
  Slide,
  SlideSize,
  TextBody,
  Theme,
  ThemeColorSlot,
  Transition,
} from '../model/types';

const r2 = (n: number) => Math.round(n * 100) / 100;
const pt = (emu: number) => r2(emuToPt(emu));

// ---------------------------------------------------------------------------------------------
// Import

function color(c: PptxColor): ColorValue {
  if ('srgb' in c) return `#${c.srgb.toUpperCase()}`;
  return c.scheme === 'phClr' ? 'tx1' : c.scheme;
}

function fill(f: PptxFill | undefined): Fill {
  if (f?.type === 'solid') return { type: 'solid', color: color(f.color) };
  if (f?.type === 'gradient') {
    const g: GradientFill = {
      type: 'gradient',
      stops: f.stops.map((s) => ({ position: s.pos, color: color(s.color) })),
      angle: f.angle ?? 0,
    };
    // shortcut: rectangle and shape-path gradients are drawn as radial ones.
    if (f.path) g.radial = true;
    return g;
  }
  return { type: 'none' };
}

/** Placeholder boxes of a design layout, named and prompted like the built-in ones. */
function designPlaceholders(placeholders: PptxDesignLayout['placeholders']): LayoutPlaceholder[] {
  let content = 0;
  return placeholders.flatMap((p) => {
    const role = ROLES[p.type];
    if (!role) return [];
    const title = role === 'title' || role === 'ctrTitle';
    const name = title
      ? 'Title'
      : role === 'subTitle'
        ? 'Subtitle'
        : `Content Placeholder ${++content}`;
    const spec: LayoutPlaceholder = {
      role,
      name,
      prompt: title ? 'Click to add title' : 'Click to add text',
      x: pt(p.xfrm.x),
      y: pt(p.xfrm.y),
      w: pt(p.xfrm.cx),
      h: pt(p.xfrm.cy),
    };
    if (p.idx !== undefined) spec.idx = p.idx;
    return [spec];
  });
}

/** No background, or the theme's own background colour. */
function plainBackground(f: PptxFill | undefined): boolean {
  return (
    !f || (f.type === 'solid' && 'scheme' in f.color && ['bg1', 'lt1'].includes(f.color.scheme))
  );
}

function importDesign(design: PptxDesign, media: MediaStore, size: SlideSize): Design {
  return {
    payloadId: media.addPayload(design),
    layouts: design.layouts.map((l) => {
      const layout = layoutFromPptxType(l.type);
      const ctx: ImportContext = { media, size, layout, ids: new Map() };
      const out: DesignLayout = {
        id: l.part,
        name: l.name,
        layout,
        shapes: l.drawings.map((d) => importDrawing(ctx, d)),
        placeholders: designPlaceholders(l.placeholders),
      };
      if (l.background) out.background = fill(l.background);
      return out;
    }),
  };
}

const ALIGN = { l: 'left', ctr: 'center', r: 'right', just: 'justify' } as const;

function paragraph(p: PptxParagraph): Paragraph {
  const out: Paragraph = {
    runs: p.runs.map((r) => {
      const run: Paragraph['runs'][number] = { text: r.text };
      if (r.bold !== undefined) run.bold = r.bold;
      if (r.italic !== undefined) run.italic = r.italic;
      if (r.underline !== undefined) run.underline = r.underline;
      if (r.strike !== undefined) run.strike = r.strike;
      if (r.size !== undefined) run.size = r.size;
      if (r.font !== undefined) run.font = r.font;
      if (r.color) run.color = color(r.color);
      return run;
    }),
  };
  if (p.align) out.align = ALIGN[p.align];
  if (p.level) out.level = p.level;
  if (p.bullet) {
    out.bullet = p.bullet.type === 'none' ? 'none' : p.bullet.type === 'char' ? 'bullet' : 'number';
  }
  return out;
}

function textBody(body: PptxTextBody | undefined): TextBody | undefined {
  if (!body) return undefined;
  const out: TextBody = {
    paragraphs: body.paragraphs.length ? body.paragraphs.map(paragraph) : [{ runs: [] }],
  };
  if (body.anchor)
    out.anchor = body.anchor === 't' ? 'top' : body.anchor === 'b' ? 'bottom' : 'middle';
  return out;
}

const ROLES: Record<string, PlaceholderRole> = {
  title: 'title',
  ctrTitle: 'ctrTitle',
  subTitle: 'subTitle',
  body: 'body',
  obj: 'obj',
  pic: 'obj',
  tbl: 'obj',
  chart: 'obj',
  clipArt: 'obj',
  dgm: 'obj',
  media: 'obj',
};

function box(x: PptxTransform | undefined) {
  return x
    ? { x: pt(x.x), y: pt(x.y), w: pt(x.cx), h: pt(x.cy), rotation: x.rot ? r2(x.rot) : 0 }
    : undefined;
}

function flips(target: Shape, x: PptxTransform | undefined) {
  if (x?.flipH) target.flipH = true;
  if (x?.flipV) target.flipV = true;
}

interface ImportContext {
  media: MediaStore;
  size: SlideSize;
  layout: LayoutId;
  ids: Map<number, string>;
}

function preservedLabel(xml: string): string {
  if (xml.includes('drawingml/2006/chart')) return 'Chart';
  if (xml.includes('drawingml/2006/diagram')) return 'SmartArt graphic';
  if (xml.includes('oleObj')) return 'Embedded object';
  if (/<p:(video|audio)|videoFile|audioFile/.test(xml)) return 'Media';
  return 'Object';
}

function importDrawing(ctx: ImportContext, d: PptxDrawing): Shape {
  const id = newId('sh');
  ctx.ids.set(d.id, id);
  const b = box(d.xfrm) ?? { x: 0, y: 0, w: 0, h: 0, rotation: 0 };
  switch (d.kind) {
    case 'sp': {
      const role = d.placeholder ? ROLES[d.placeholder.type] : undefined;
      let geometryBox = b;
      if (!d.xfrm && role) {
        const spec = layoutPlaceholders(ctx.layout, ctx.size).find(
          (p) => p.role === role || (p.idx !== undefined && p.idx === d.placeholder?.idx),
        );
        if (spec) geometryBox = { x: spec.x, y: spec.y, w: spec.w, h: spec.h, rotation: 0 };
      }
      const line = d.line;
      const shape: AutoShape = {
        id,
        type: 'shape',
        name: d.name,
        geometry: d.connector ? 'line' : (d.geometry ?? 'rect'),
        ...geometryBox,
        fill: fill(d.fill),
        outline: {
          color: line?.fill?.type === 'solid' ? color(line.fill.color) : null,
          width: line?.width !== undefined ? pt(line.width) : 1,
        },
      };
      if (line?.headEnd) shape.outline.headEnd = 'triangle';
      if (line?.tailEnd) shape.outline.tailEnd = 'triangle';
      if (line?.dash) shape.outline.dash = line.dash;
      if (d.adjust) shape.adjust = { ...d.adjust };
      if (role) {
        shape.placeholder = { role };
        if (d.placeholder?.idx !== undefined) shape.placeholder.idx = d.placeholder.idx;
      } else if (d.placeholder || d.textBox) {
        shape.textBox = true;
      }
      const text = textBody(d.text);
      if (text) shape.text = text;
      else if (role || shape.textBox) shape.text = { paragraphs: [{ runs: [] }] };
      flips(shape, d.xfrm);
      return shape;
    }
    case 'pic': {
      const shape: Shape = {
        id,
        type: 'image',
        name: d.name,
        mediaId: ctx.media.add(d.image.data, d.image.contentType),
        ...b,
      };
      if (d.description) shape.description = d.description;
      flips(shape, d.xfrm);
      return shape;
    }
    case 'table':
      return {
        id,
        type: 'table',
        name: d.name,
        ...b,
        columns: d.columns.map(pt),
        rows: d.rows.map((row) => ({
          height: pt(row.height),
          cells: row.cells.map((cell) => {
            const c: { text: TextBody; fill?: Fill } = {
              text: textBody(cell.text) ?? { paragraphs: [{ runs: [] }] },
            };
            if (cell.fill) c.fill = fill(cell.fill);
            return c;
          }),
        })),
      };
    case 'group': {
      const children = d.children.map((c) => importDrawing(ctx, c));
      const bounds = box(d.xfrm) ??
        (unionBounds(children) && { ...unionBounds(children)!, rotation: 0 }) ?? {
          ...b,
        };
      return { id, type: 'group', name: d.name, ...bounds, rotation: 0, children };
    }
    case 'unknown':
      return {
        id,
        type: 'preserved',
        name: d.name,
        ...b,
        payloadId: ctx.media.addPayload(d),
        label: preservedLabel(d.xml),
      };
  }
}

const EFFECTS: Record<number, AnimationEffect> = { 1: 'appear', 10: 'fade', 2: 'fly', 53: 'zoom' };

function importTransition(t: PptxDeckSlide['transition']): Transition | undefined {
  if (!t) return undefined;
  const type = t.type === 'cut' ? 'none' : t.type === 'other' ? 'fade' : t.type;
  const out: Transition = { type, duration: t.duration ?? 700 };
  if (t.direction && (type === 'push' || type === 'wipe' || type === 'split')) {
    out.direction = t.direction as Transition['direction'];
  }
  return out;
}

function importTheme(theme: PptxTheme): Theme {
  const colors = Object.fromEntries(
    Object.entries(theme.colors).map(([k, v]) => [k, `#${v.toUpperCase()}`]),
  ) as Record<ThemeColorSlot, string>;
  const builtIn = THEMES.find(
    (t) =>
      t.name === theme.name &&
      t.majorFont === theme.majorFont &&
      t.minorFont === theme.minorFont &&
      Object.entries(t.colors).every(([k, v]) => colors[k as ThemeColorSlot] === v.toUpperCase()),
  );
  if (builtIn) return structuredClone(builtIn);
  return {
    id: `file-${theme.name.toLowerCase().replace(/[^a-z0-9]+/g, '-')}`,
    name: theme.name,
    colors,
    majorFont: theme.majorFont,
    minorFont: theme.minorFont,
  };
}

/** Converts a formats-ooxml deck to the Slides model, registering images in `media`. */
export function deckToPresentation(deck: PptxDeck, media: MediaStore): Presentation {
  const size = { width: pt(deck.slideSize.cx), height: pt(deck.slideSize.cy) };
  // A design that draws nothing (like Workdeck's own) adds nothing over the built-in layouts.
  // shortcut: such a template's text styles are then not kept either.
  const design = deck.design?.layouts.some(
    (l) => l.drawings.length || !plainBackground(l.background),
  )
    ? importDesign(deck.design, media, size)
    : undefined;
  const presentation: Presentation = {
    size,
    theme: importTheme(deck.theme),
    slides: deck.slides.map((s) => {
      const layout = layoutFromPptxType(s.layoutType);
      const ids = new Map<number, string>();
      const shapes = s.drawings.map((d) => importDrawing({ media, size, layout, ids }, d));
      const slide: Slide = {
        id: newId('sl'),
        layout,
        shapes,
        notes: s.notes ?? '',
        animations: (s.animations ?? [])
          .filter((a) => ids.has(a.shapeId))
          .map((a) => {
            const anim: Animation = {
              id: newId('an'),
              shapeId: ids.get(a.shapeId)!,
              kind: a.presetClass === 'exit' ? 'exit' : 'entrance',
              effect: EFFECTS[a.presetId] ?? 'fade',
              trigger: a.trigger,
              duration: a.duration ?? 500,
            };
            const dir = a.direction;
            if (
              anim.effect === 'fly' &&
              (dir === 'l' || dir === 'r' || dir === 'u' || dir === 'd')
            ) {
              anim.direction = dir;
            }
            return anim;
          }),
      };
      if (s.hidden) slide.hidden = true;
      if (s.background?.type === 'solid') slide.background = color(s.background.color);
      if (s.background?.type === 'gradient') slide.background = fill(s.background) as GradientFill;
      if (design?.layouts.some((l) => l.id === s.layoutPart)) slide.design = s.layoutPart!;
      const transition = importTransition(s.transition);
      if (transition) slide.transition = transition;
      return slide;
    }),
  };
  if (deck.coreProperties?.title) presentation.title = deck.coreProperties.title;
  if (design) presentation.design = design;
  return presentation;
}

/** Reads .pptx bytes into the Slides model. */
export function importPptx(bytes: Uint8Array, media: MediaStore): Presentation {
  return deckToPresentation(readPptxDeck(bytes), media);
}

/** Reads .odp bytes into the Slides model. */
export function importOdp(bytes: Uint8Array, media: MediaStore): Presentation {
  return deckToPresentation(readOdp(bytes), media);
}

// ---------------------------------------------------------------------------------------------
// Export

function pColor(c: ColorValue): PptxColor {
  return c.startsWith('#') ? { srgb: c.slice(1).toUpperCase() } : { scheme: c };
}

function pFill(f: Fill): PptxFill {
  if (f.type === 'solid') return { type: 'solid', color: pColor(f.color) };
  if (f.type === 'gradient') {
    const stops = f.stops.map((s) => ({ pos: s.position, color: pColor(s.color) }));
    return f.radial
      ? { type: 'gradient', stops, path: 'circle' }
      : { type: 'gradient', stops, angle: f.angle };
  }
  return { type: 'none' };
}

const P_ALIGN = { left: 'l', center: 'ctr', right: 'r', justify: 'just' } as const;

function pText(body: TextBody): PptxTextBody {
  const out: PptxTextBody = {
    paragraphs: body.paragraphs.map((p) => {
      const para: PptxParagraph = {
        runs: p.runs.map((r) => {
          const run: PptxParagraph['runs'][number] = { text: r.text };
          if (r.bold !== undefined) run.bold = r.bold;
          if (r.italic !== undefined) run.italic = r.italic;
          if (r.underline !== undefined) run.underline = r.underline;
          if (r.strike !== undefined) run.strike = r.strike;
          if (r.size !== undefined) run.size = r.size;
          if (r.font !== undefined) run.font = r.font;
          if (r.color) run.color = pColor(r.color);
          return run;
        }),
      };
      if (p.align) para.align = P_ALIGN[p.align];
      if (p.level) para.level = p.level;
      if (p.bullet) {
        para.bullet =
          p.bullet === 'none'
            ? { type: 'none' }
            : p.bullet === 'bullet'
              ? { type: 'char', char: '•' }
              : { type: 'autoNum' };
      }
      return para;
    }),
  };
  if (body.anchor)
    out.anchor = body.anchor === 'top' ? 't' : body.anchor === 'bottom' ? 'b' : 'ctr';
  return out;
}

function pXfrm(s: Shape): PptxTransform {
  const x: PptxTransform = { x: ptToEmu(s.x), y: ptToEmu(s.y), cx: ptToEmu(s.w), cy: ptToEmu(s.h) };
  if (s.rotation) x.rot = s.rotation;
  if (s.flipH) x.flipH = true;
  if (s.flipV) x.flipV = true;
  return x;
}

interface ExportContext {
  media: MediaStore;
  next: number;
  ids: Map<string, number>;
}

function exportShape(ctx: ExportContext, s: Shape): PptxDrawing | undefined {
  const id = ctx.next++;
  ctx.ids.set(s.id, id);
  const base = { id, name: s.name, xfrm: pXfrm(s) };
  switch (s.type) {
    case 'shape': {
      const d: PptxDrawing = {
        kind: 'sp',
        ...base,
        geometry: s.geometry,
        fill: pFill(s.fill),
        line: {
          fill: s.outline.color
            ? { type: 'solid', color: pColor(s.outline.color) }
            : { type: 'none' },
          width: ptToEmu(s.outline.width),
        },
      };
      if (s.outline.headEnd) d.line!.headEnd = 'triangle';
      if (s.outline.tailEnd) d.line!.tailEnd = 'triangle';
      if (s.outline.dash) d.line!.dash = s.outline.dash;
      if (s.geometry === 'line' && !s.text) d.connector = true;
      if (s.adjust) d.adjust = { ...s.adjust };
      if (s.placeholder) {
        d.placeholder = { type: s.placeholder.role };
        if (s.placeholder.idx !== undefined) d.placeholder.idx = s.placeholder.idx;
      }
      if (s.textBox) d.textBox = true;
      if (s.text) d.text = pText(s.text);
      return d;
    }
    case 'image': {
      const item = ctx.media.get(s.mediaId);
      if (!item) return undefined;
      const d: PptxDrawing = {
        kind: 'pic',
        ...base,
        image: { data: item.data, contentType: item.mime },
      };
      if (s.description) d.description = s.description;
      return d;
    }
    case 'table':
      return {
        kind: 'table',
        ...base,
        columns: s.columns.map(ptToEmu),
        rows: s.rows.map((row) => ({
          height: ptToEmu(row.height),
          cells: row.cells.map((cell) => {
            const c: { text: PptxTextBody; fill?: PptxFill } = { text: pText(cell.text) };
            if (cell.fill) c.fill = pFill(cell.fill);
            return c;
          }),
        })),
      };
    case 'group':
      return {
        kind: 'group',
        ...base,
        children: s.children.map((c) => exportShape(ctx, c)).filter((c): c is PptxDrawing => !!c),
      };
    case 'preserved': {
      const payload = ctx.media.payload<PptxUnknownDrawing>(s.payloadId);
      if (!payload) return undefined;
      return { ...payload, id, name: s.name, xfrm: pXfrm(s) };
    }
  }
}

const PRESET: Record<AnimationEffect, number> = { appear: 1, fade: 10, fly: 2, zoom: 53 };

function exportTransition(t: Transition | undefined): PptxDeckSlide['transition'] {
  if (!t || t.type === 'none') return undefined;
  const out: NonNullable<PptxDeckSlide['transition']> = { type: t.type, duration: t.duration };
  if (t.direction) out.direction = t.direction;
  return out;
}

/** Layout definitions written to the file, from the built-in layouts. */
export function exportLayouts(size: SlideSize): PptxLayoutDefinition[] {
  return LAYOUTS.map((layout) => ({
    type: layout.pptxType,
    name: layout.name,
    placeholders: layoutPlaceholders(layout.id, size).map((p) => {
      const ph: PptxLayoutDefinition['placeholders'][number] = {
        type: p.role,
        xfrm: { x: ptToEmu(p.x), y: ptToEmu(p.y), cx: ptToEmu(p.w), cy: ptToEmu(p.h) },
      };
      if (p.idx !== undefined) ph.idx = p.idx;
      return ph;
    }),
  }));
}

export function presentationToDeck(p: Presentation, media: MediaStore): PptxDeck {
  const theme: PptxTheme = {
    name: p.theme.name,
    colors: Object.fromEntries(
      Object.entries(p.theme.colors).map(([k, v]) => [k, v.replace('#', '').toUpperCase()]),
    ) as unknown as PptxTheme['colors'],
    majorFont: p.theme.majorFont,
    minorFont: p.theme.minorFont,
  };
  const design = p.design && media.payload<PptxDesign>(p.design.payloadId);
  return {
    slideSize: { cx: ptToEmu(p.size.width), cy: ptToEmu(p.size.height) },
    theme,
    layouts: exportLayouts(p.size),
    ...(design ? { design } : {}),
    coreProperties: p.title ? { title: p.title } : {},
    slides: p.slides.map((slide) => {
      const ctx: ExportContext = { media, next: 2, ids: new Map() };
      const drawings = slide.shapes
        .map((s) => exportShape(ctx, s))
        .filter((d): d is PptxDrawing => !!d);
      const out: PptxDeckSlide = { layoutType: layoutInfo(slide.layout).pptxType, drawings };
      if (design && slide.design) out.layoutPart = slide.design;
      if (slide.hidden) out.hidden = true;
      if (slide.background) {
        out.background =
          typeof slide.background === 'string'
            ? { type: 'solid', color: pColor(slide.background) }
            : pFill(slide.background);
      }
      if (slide.notes) out.notes = slide.notes;
      const transition = exportTransition(slide.transition);
      if (transition) out.transition = transition;
      const animations: PptxAnimation[] = slide.animations
        .filter((a) => ctx.ids.has(a.shapeId))
        .map((a) => {
          const anim: PptxAnimation = {
            shapeId: ctx.ids.get(a.shapeId)!,
            presetClass: a.kind === 'exit' ? 'exit' : 'entr',
            presetId: PRESET[a.effect],
            trigger: a.trigger,
            duration: a.duration,
          };
          if (a.effect === 'fly') anim.direction = a.direction ?? 'd';
          return anim;
        });
      if (animations.length) out.animations = animations;
      return out;
    }),
  };
}

/** Writes the Slides model to .pptx bytes. */
export function exportPptx(p: Presentation, media: MediaStore): Uint8Array {
  return writePptxDeck(presentationToDeck(p, media));
}

/** Writes the Slides model to .odp bytes. */
export function exportOdp(p: Presentation, media: MediaStore): Uint8Array {
  return writeOdp(presentationToDeck(p, media));
}
