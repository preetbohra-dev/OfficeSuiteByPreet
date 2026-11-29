import { boundsOf, unionBounds, type Box } from './geometry';
import {
  designLayoutFor,
  layoutPlaceholders,
  placeholdersFor,
  type PlaceholderSpec,
} from './layouts';
import { DEFAULT_THEME } from './themes';
import type {
  Animation,
  AutoShape,
  Fill,
  Geometry,
  GroupShape,
  ImageShape,
  LayoutId,
  Outline,
  Paragraph,
  Presentation,
  Shape,
  Slide,
  SlideSize,
  TableShape,
  TextBody,
  TextRun,
  Theme,
} from './types';
import { SLIDE_16_9 } from './types';

/*
 * Pure operations on a mutable draft of the presentation. The store clones the
 * presentation, runs one of these, and records before/after for undo.
 */

let counter = 0;
const session = Math.random().toString(36).slice(2, 6);

/** A short unique id, e.g. `sh-k3f9-12`. */
export function newId(prefix: string): string {
  counter += 1;
  return `${prefix}-${session}-${counter.toString(36)}`;
}

export function emptyText(): TextBody {
  return { paragraphs: [{ runs: [] }] };
}

export function textFrom(lines: string | string[], run: Omit<TextRun, 'text'> = {}): TextBody {
  const list = typeof lines === 'string' ? lines.split('\n') : lines;
  return { paragraphs: list.map((text) => ({ runs: text ? [{ ...run, text }] : [] })) };
}

export function plainText(body: TextBody | undefined): string {
  return (body?.paragraphs ?? []).map((p) => p.runs.map((r) => r.text).join('')).join('\n');
}

export function isTextEmpty(body: TextBody | undefined): boolean {
  return !body || body.paragraphs.every((p) => p.runs.every((r) => !r.text));
}

const NO_OUTLINE: Outline = { color: null, width: 1 };

export function createPlaceholders(
  layout: LayoutId,
  size: SlideSize,
  specs: PlaceholderSpec[] = layoutPlaceholders(layout, size),
): AutoShape[] {
  return specs.map((spec) => ({
    id: newId('sh'),
    type: 'shape',
    name: spec.name,
    geometry: 'rect',
    x: spec.x,
    y: spec.y,
    w: spec.w,
    h: spec.h,
    rotation: 0,
    fill: { type: 'none' },
    outline: { ...NO_OUTLINE },
    text: emptyText(),
    placeholder: spec.idx === undefined ? { role: spec.role } : { role: spec.role, idx: spec.idx },
  }));
}

export function createSlide(layout: LayoutId, size: SlideSize): Slide {
  return {
    id: newId('sl'),
    layout,
    shapes: createPlaceholders(layout, size),
    notes: '',
    animations: [],
  };
}

export function createPresentation(
  options: { size?: SlideSize; theme?: Theme } = {},
): Presentation {
  const size = options.size ?? SLIDE_16_9;
  return {
    size: { ...size },
    theme: structuredClone(options.theme ?? DEFAULT_THEME),
    slides: [createSlide('title', size)],
  };
}

export function createAutoShape(geometry: Geometry, box: Box): AutoShape {
  const linear = geometry === 'line';
  return {
    id: newId('sh'),
    type: 'shape',
    name: shapeName(geometry),
    geometry,
    ...box,
    rotation: 0,
    fill: linear ? { type: 'none' } : { type: 'solid', color: 'accent1' },
    outline: linear ? { color: 'tx1', width: 1.5 } : { color: 'dk2', width: 1 },
  };
}

/** A straight arrow (line with an arrowhead at its end). */
export function createArrow(box: Box): AutoShape {
  const shape = createAutoShape('line', box);
  shape.name = 'Arrow';
  shape.outline.tailEnd = 'triangle';
  return shape;
}

export function createTextBox(box: Box, text = ''): AutoShape {
  return {
    id: newId('sh'),
    type: 'shape',
    name: 'TextBox',
    geometry: 'rect',
    ...box,
    rotation: 0,
    fill: { type: 'none' },
    outline: { ...NO_OUTLINE },
    textBox: true,
    text: textFrom(text),
  };
}

export function createTable(rows: number, cols: number, box: Box): TableShape {
  const colW = box.w / cols;
  const rowH = box.h / rows;
  return {
    id: newId('sh'),
    type: 'table',
    name: 'Table',
    ...box,
    rotation: 0,
    columns: Array.from({ length: cols }, () => colW),
    rows: Array.from({ length: rows }, () => ({
      height: rowH,
      cells: Array.from({ length: cols }, () => ({ text: emptyText() })),
    })),
  };
}

export function createImage(mediaId: string, box: Box, description?: string): ImageShape {
  const shape: ImageShape = {
    id: newId('sh'),
    type: 'image',
    name: 'Picture',
    mediaId,
    ...box,
    rotation: 0,
  };
  if (description) shape.description = description;
  return shape;
}

function shapeName(geometry: string): string {
  const names: Record<string, string> = {
    rect: 'Rectangle',
    roundRect: 'Rounded Rectangle',
    ellipse: 'Oval',
    triangle: 'Triangle',
    line: 'Line',
    rightArrow: 'Block Arrow',
    star5: 'Star',
    wedgeRectCallout: 'Callout',
  };
  return names[geometry] ?? 'Shape';
}

// ---------------------------------------------------------------------------------------------
// Lookup

export function getSlide(deck: Presentation, slideId: string): Slide {
  const slide = deck.slides.find((s) => s.id === slideId);
  if (!slide) throw new Error(`No slide ${slideId}`);
  return slide;
}

export function slideIndex(deck: Presentation, slideId: string): number {
  return deck.slides.findIndex((s) => s.id === slideId);
}

export function getShape(slide: Slide, shapeId: string): Shape | undefined {
  return slide.shapes.find((s) => s.id === shapeId);
}

/** Every shape including group members, depth first. */
export function allShapes(shapes: Shape[]): Shape[] {
  const out: Shape[] = [];
  for (const s of shapes) {
    out.push(s);
    if (s.type === 'group') out.push(...allShapes(s.children));
  }
  return out;
}

// ---------------------------------------------------------------------------------------------
// Slides

export function addSlide(
  deck: Presentation,
  layout: LayoutId,
  afterIndex = deck.slides.length - 1,
): Slide {
  const slide = createSlide(layout, deck.size);
  const design = designLayoutFor(deck, layout);
  if (design) {
    slide.design = design.id;
    slide.shapes = createPlaceholders(layout, deck.size, design.placeholders);
  }
  deck.slides.splice(afterIndex + 1, 0, slide);
  return slide;
}

/** Deep copy of shapes with fresh ids (including group members). */
export function cloneShapes(shapes: Shape[], offset = 0): Shape[] {
  return shapes.map((shape) => {
    const copy = structuredClone(shape);
    const visit = (s: Shape) => {
      s.id = newId('sh');
      s.x += offset;
      s.y += offset;
      if (s.type === 'group') s.children.forEach(visit);
    };
    visit(copy);
    return copy;
  });
}

function cloneSlide(slide: Slide): Slide {
  const ids = new Map<string, string>();
  const shapes = slide.shapes.map((shape) => {
    const copy = structuredClone(shape);
    const visit = (s: Shape) => {
      const id = newId('sh');
      ids.set(s.id, id);
      s.id = id;
      if (s.type === 'group') s.children.forEach(visit);
    };
    visit(copy);
    return copy;
  });
  return {
    ...structuredClone(slide),
    id: newId('sl'),
    shapes,
    animations: slide.animations
      .filter((a) => ids.has(a.shapeId))
      .map((a) => ({ ...a, id: newId('an'), shapeId: ids.get(a.shapeId)! })),
  };
}

/** Duplicates slides, each copy right after its last original. Returns the new ids. */
export function duplicateSlides(deck: Presentation, slideIds: string[]): string[] {
  const ordered = deck.slides.filter((s) => slideIds.includes(s.id));
  if (!ordered.length) return [];
  const copies = ordered.map(cloneSlide);
  const last = Math.max(...ordered.map((s) => slideIndex(deck, s.id)));
  deck.slides.splice(last + 1, 0, ...copies);
  return copies.map((s) => s.id);
}

export function deleteSlides(deck: Presentation, slideIds: string[]): void {
  deck.slides = deck.slides.filter((s) => !slideIds.includes(s.id));
}

/**
 * Moves slides (keeping their relative order) so the first lands at `toIndex`, an index
 * into the list as it was before the move (an insertion point between slides).
 */
export function moveSlides(deck: Presentation, slideIds: string[], toIndex: number): void {
  const moving = deck.slides.filter((s) => slideIds.includes(s.id));
  if (!moving.length) return;
  const before = deck.slides.slice(0, toIndex).filter((s) => !slideIds.includes(s.id)).length;
  const rest = deck.slides.filter((s) => !slideIds.includes(s.id));
  rest.splice(before, 0, ...moving);
  deck.slides = rest;
}

const sameSlot = (a: AutoShape, role: string, idx: number | undefined) => {
  const ph = a.placeholder!;
  const kind = (r: string) => (r === 'ctrTitle' || r === 'title' ? 'title' : 'body');
  if (idx !== undefined || ph.idx !== undefined)
    return ph.idx === idx && kind(ph.role) === kind(role);
  return kind(ph.role) === kind(role);
};

/**
 * Applies a layout: placeholders move to the new layout's boxes (matched by kind and
 * index), new ones are added, empty unmatched ones are removed and other content stays.
 */
export function setLayout(deck: Presentation, slideId: string, layout: LayoutId): void {
  const slide = getSlide(deck, slideId);
  slide.layout = layout;
  const design = designLayoutFor(deck, layout);
  if (design) slide.design = design.id;
  else delete slide.design;
  const specs = placeholdersFor(deck, slide);
  const used = new Set<string>();
  const added: Shape[] = [];
  for (const spec of specs) {
    const match = slide.shapes.find(
      (s): s is AutoShape =>
        s.type === 'shape' &&
        !!s.placeholder &&
        !used.has(s.id) &&
        sameSlot(s, spec.role, spec.idx),
    );
    if (match) {
      used.add(match.id);
      Object.assign(match, { x: spec.x, y: spec.y, w: spec.w, h: spec.h, rotation: 0 });
      match.placeholder =
        spec.idx === undefined ? { role: spec.role } : { role: spec.role, idx: spec.idx };
      match.name = spec.name;
    } else {
      added.push(...createPlaceholders(layout, deck.size, [spec]));
    }
  }
  slide.shapes = slide.shapes.filter(
    (s) => !(s.type === 'shape' && s.placeholder && !used.has(s.id) && isTextEmpty(s.text)),
  );
  slide.shapes.push(...added);
}

/** Reset: placeholders go back to their layout boxes and lose direct run formatting. */
export function resetSlide(deck: Presentation, slideId: string): void {
  const slide = getSlide(deck, slideId);
  setLayout(deck, slideId, slide.layout);
  for (const s of slide.shapes) {
    if (s.type !== 'shape' || !s.placeholder || !s.text) continue;
    for (const p of s.text.paragraphs) {
      delete p.align;
      for (const r of p.runs) {
        delete r.size;
        delete r.font;
        delete r.color;
      }
    }
    delete s.text.anchor;
  }
}

// ---------------------------------------------------------------------------------------------
// Shapes

export function addShapes(slide: Slide, shapes: Shape[]): void {
  slide.shapes.push(...shapes);
}

export function deleteShapes(slide: Slide, ids: string[]): void {
  const removed = new Set<string>();
  slide.shapes = slide.shapes.filter((s) => {
    if (!ids.includes(s.id)) return true;
    for (const x of allShapes([s])) removed.add(x.id);
    return false;
  });
  slide.animations = slide.animations.filter((a) => !removed.has(a.shapeId));
}

function translate(shape: Shape, dx: number, dy: number): void {
  shape.x += dx;
  shape.y += dy;
  if (shape.type === 'group') for (const c of shape.children) translate(c, dx, dy);
}

export function moveShapes(slide: Slide, ids: string[], dx: number, dy: number): void {
  for (const s of slide.shapes) if (ids.includes(s.id)) translate(s, dx, dy);
}

function scaleShape(shape: Shape, from: Box, to: Box): void {
  const sx = from.w ? to.w / from.w : 1;
  const sy = from.h ? to.h / from.h : 1;
  shape.x = to.x + (shape.x - from.x) * sx;
  shape.y = to.y + (shape.y - from.y) * sy;
  shape.w *= sx;
  shape.h *= sy;
  if (shape.type === 'table') {
    shape.columns = shape.columns.map((c) => c * sx);
    for (const r of shape.rows) r.height *= sy;
  }
  if (shape.type === 'group') for (const c of shape.children) scaleShape(c, from, to);
}

/** Sets a shape's box (resize/move) and rotation; groups and tables scale their contents. */
export function setShapeBox(slide: Slide, id: string, box: Box & { rotation?: number }): void {
  const shape = getShape(slide, id);
  if (!shape) return;
  const from = { x: shape.x, y: shape.y, w: shape.w, h: shape.h };
  if (shape.type === 'group' || shape.type === 'table') {
    if (shape.type === 'group') {
      for (const c of shape.children) scaleShape(c, from, box);
      Object.assign(shape, { x: box.x, y: box.y, w: box.w, h: box.h });
    } else scaleShape(shape, from, box);
  } else {
    Object.assign(shape, { x: box.x, y: box.y, w: box.w, h: box.h });
  }
  if (box.rotation !== undefined) shape.rotation = box.rotation;
}

export type ZOrder = 'forward' | 'backward' | 'front' | 'back';

export function reorderShapes(slide: Slide, ids: string[], order: ZOrder): void {
  const list = slide.shapes;
  const selected = (s: Shape) => ids.includes(s.id);
  if (order === 'front') {
    slide.shapes = [...list.filter((s) => !selected(s)), ...list.filter(selected)];
  } else if (order === 'back') {
    slide.shapes = [...list.filter(selected), ...list.filter((s) => !selected(s))];
  } else if (order === 'forward') {
    for (let i = list.length - 2; i >= 0; i--) {
      if (selected(list[i]!) && !selected(list[i + 1]!)) {
        [list[i], list[i + 1]] = [list[i + 1]!, list[i]!];
      }
    }
  } else {
    for (let i = 1; i < list.length; i++) {
      if (selected(list[i]!) && !selected(list[i - 1]!)) {
        [list[i], list[i - 1]] = [list[i - 1]!, list[i]!];
      }
    }
  }
}

export function shapeBounds(shape: Shape): Box {
  return boundsOf(shape);
}

function groupBox(children: Shape[]): Box {
  return unionBounds(children.map(shapeBounds)) ?? { x: 0, y: 0, w: 0, h: 0 };
}

/** Groups shapes (at the position of the topmost one). Returns the group id. */
export function groupShapes(slide: Slide, ids: string[]): string | undefined {
  const members = slide.shapes.filter((s) => ids.includes(s.id));
  if (members.length < 2) return undefined;
  const top = Math.max(...members.map((m) => slide.shapes.indexOf(m)));
  const group: GroupShape = {
    id: newId('sh'),
    type: 'group',
    name: 'Group',
    ...groupBox(members),
    rotation: 0,
    children: members,
  };
  const at = top - (members.length - 1);
  slide.shapes = slide.shapes.filter((s) => !ids.includes(s.id));
  slide.shapes.splice(at, 0, group);
  // Animations of members move to the group.
  const memberIds = new Set(allShapes(members).map((m) => m.id));
  const seen = new Set<string>();
  slide.animations = slide.animations
    .map((a) => (memberIds.has(a.shapeId) ? { ...a, shapeId: group.id } : a))
    .filter((a) => {
      const key = `${a.shapeId}:${a.kind}`;
      if (a.shapeId !== group.id) return true;
      if (seen.has(key)) return false;
      seen.add(key);
      return true;
    });
  return group.id;
}

/** Ungroups; returns the ids of the former members. */
export function ungroupShapes(slide: Slide, ids: string[]): string[] {
  const out: string[] = [];
  const next: Shape[] = [];
  for (const s of slide.shapes) {
    if (s.type === 'group' && ids.includes(s.id)) {
      next.push(...s.children);
      out.push(...s.children.map((c) => c.id));
      slide.animations = slide.animations.filter((a) => a.shapeId !== s.id);
    } else next.push(s);
  }
  slide.shapes = next;
  return out;
}

export type AlignMode = 'left' | 'center' | 'right' | 'top' | 'middle' | 'bottom';

/**
 * Aligns shapes to each other, or to the slide when only one shape is selected or
 * `toSlide` is set.
 */
export function alignShapes(
  deck: Presentation,
  slide: Slide,
  ids: string[],
  mode: AlignMode,
  toSlide = ids.length < 2,
): void {
  const shapes = slide.shapes.filter((s) => ids.includes(s.id));
  if (!shapes.length) return;
  const target = toSlide
    ? { x: 0, y: 0, w: deck.size.width, h: deck.size.height }
    : unionBounds(shapes.map(shapeBounds))!;
  for (const s of shapes) {
    const b = shapeBounds(s);
    let dx = 0;
    let dy = 0;
    if (mode === 'left') dx = target.x - b.x;
    if (mode === 'center') dx = target.x + target.w / 2 - (b.x + b.w / 2);
    if (mode === 'right') dx = target.x + target.w - (b.x + b.w);
    if (mode === 'top') dy = target.y - b.y;
    if (mode === 'middle') dy = target.y + target.h / 2 - (b.y + b.h / 2);
    if (mode === 'bottom') dy = target.y + target.h - (b.y + b.h);
    translate(s, dx, dy);
  }
}

/** Spaces three or more shapes evenly between the outermost two. */
export function distributeShapes(slide: Slide, ids: string[], axis: 'h' | 'v'): void {
  const shapes = slide.shapes.filter((s) => ids.includes(s.id));
  if (shapes.length < 3) return;
  const key = axis === 'h' ? 'x' : 'y';
  const size = axis === 'h' ? 'w' : 'h';
  const sorted = shapes.map((s) => ({ s, b: shapeBounds(s) })).sort((a, b) => a.b[key] - b.b[key]);
  const first = sorted[0]!.b;
  const last = sorted.at(-1)!.b;
  const total = sorted.reduce((sum, x) => sum + x.b[size], 0);
  const gap = (last[key] + last[size] - first[key] - total) / (sorted.length - 1);
  let pos = first[key];
  for (const { s, b } of sorted) {
    const d = pos - b[key];
    translate(s, axis === 'h' ? d : 0, axis === 'h' ? 0 : d);
    pos += b[size] + gap;
  }
}

// ---------------------------------------------------------------------------------------------
// Formatting

export type RunFormat = Partial<Omit<TextRun, 'text'>>;
export type ParagraphFormat = Partial<Pick<Paragraph, 'align' | 'bullet' | 'level'>>;

/** Text bodies of a shape (its own text, or every table cell). */
export function textBodies(shape: Shape): TextBody[] {
  if (shape.type === 'shape') return shape.text ? [shape.text] : [];
  if (shape.type === 'table') return shape.rows.flatMap((r) => r.cells.map((c) => c.text));
  if (shape.type === 'group') return shape.children.flatMap(textBodies);
  return [];
}

export function applyRunFormat(shape: Shape, format: RunFormat): void {
  if (shape.type === 'shape' && !shape.text) shape.text = emptyText();
  for (const body of textBodies(shape)) {
    for (const p of body.paragraphs) {
      for (const r of p.runs) {
        for (const [k, v] of Object.entries(format)) {
          if (v === undefined) delete (r as unknown as Record<string, unknown>)[k];
          else (r as unknown as Record<string, unknown>)[k] = v;
        }
      }
    }
  }
}

export function applyParagraphFormat(shape: Shape, format: ParagraphFormat): void {
  for (const body of textBodies(shape)) {
    for (const p of body.paragraphs) Object.assign(p, format);
  }
}

export function changeIndent(shape: Shape, delta: number): void {
  for (const body of textBodies(shape)) {
    for (const p of body.paragraphs) p.level = Math.min(8, Math.max(0, (p.level ?? 0) + delta));
  }
}

export function setFill(shape: Shape, fill: Fill): void {
  if (shape.type === 'shape') shape.fill = fill;
  else if (shape.type === 'table') {
    for (const r of shape.rows) for (const c of r.cells) c.fill = fill;
  } else if (shape.type === 'group') shape.children.forEach((c) => setFill(c, fill));
}

export function setOutline(shape: Shape, outline: Partial<Outline>): void {
  if (shape.type === 'shape') shape.outline = { ...shape.outline, ...outline };
  else if (shape.type === 'group') shape.children.forEach((c) => setOutline(c, outline));
}

/** Changes the slide size, scaling and centring content to fit. */
/** Leaves the template design behind (a new theme or slide size replaces it). */
export function dropDesign(deck: Presentation): void {
  delete deck.design;
  for (const slide of deck.slides) delete slide.design;
}

export function setSlideSize(deck: Presentation, size: SlideSize): void {
  // shortcut: the template's backgrounds and logos are not rescaled; the design is dropped instead.
  dropDesign(deck);
  const old = deck.size;
  if (old.width === size.width && old.height === size.height) return;
  const k = Math.min(size.width / old.width, size.height / old.height);
  const ox = (size.width - old.width * k) / 2;
  const oy = (size.height - old.height * k) / 2;
  const from = { x: 0, y: 0, w: old.width, h: old.height };
  const to = { x: ox, y: oy, w: old.width * k, h: old.height * k };
  for (const slide of deck.slides) {
    for (const s of slide.shapes) scaleShape(s, from, to);
    for (const s of slide.shapes) {
      if (s.type === 'shape' && s.placeholder) {
        const spec = layoutPlaceholders(slide.layout, size).find(
          (p) => p.role === s.placeholder!.role && p.idx === s.placeholder!.idx,
        );
        if (spec) Object.assign(s, { x: spec.x, y: spec.y, w: spec.w, h: spec.h });
      }
    }
  }
  deck.size = { ...size };
}

// ---------------------------------------------------------------------------------------------
// Animations

export function addAnimation(
  slide: Slide,
  shapeId: string,
  anim: Omit<Animation, 'id' | 'shapeId'>,
): Animation {
  const animation: Animation = { id: newId('an'), shapeId, ...anim };
  slide.animations.push(animation);
  return animation;
}

/** Replaces a shape's animation of the same kind (entrance/exit), like PowerPoint's gallery. */
export function setShapeAnimation(
  slide: Slide,
  shapeId: string,
  anim: Omit<Animation, 'id' | 'shapeId'>,
): Animation {
  const existing = slide.animations.find((a) => a.shapeId === shapeId && a.kind === anim.kind);
  if (existing) {
    Object.assign(existing, anim);
    return existing;
  }
  return addAnimation(slide, shapeId, anim);
}

/** Moves an animation one place earlier (-1) or later (+1) in the sequence. */
export function moveAnimation(slide: Slide, animationId: string, delta: -1 | 1): void {
  const i = slide.animations.findIndex((a) => a.id === animationId);
  const j = i + delta;
  if (i < 0 || j < 0 || j >= slide.animations.length) return;
  const list = slide.animations;
  [list[i], list[j]] = [list[j]!, list[i]!];
}
