import { describe, expect, it } from 'vitest';
import { resizeBox, rotationTowards, boundsOf } from './geometry';
import {
  addShapes,
  addSlide,
  alignShapes,
  applyParagraphFormat,
  applyRunFormat,
  createAutoShape,
  createPresentation,
  createTextBox,
  deleteShapes,
  deleteSlides,
  distributeShapes,
  duplicateSlides,
  groupShapes,
  moveShapes,
  moveSlides,
  reorderShapes,
  setLayout,
  setShapeAnimation,
  setShapeBox,
  setSlideSize,
  textFrom,
  ungroupShapes,
} from './ops';
import { DeckStore } from './store';
import type { AutoShape, GroupShape, Presentation } from './types';
import { SLIDE_4_3 } from './types';

function deckWithShapes(): { deck: Presentation; ids: string[] } {
  const deck = createPresentation();
  const slide = deck.slides[0]!;
  slide.shapes = [];
  const shapes = [
    createAutoShape('rect', { x: 10, y: 10, w: 100, h: 50 }),
    createAutoShape('ellipse', { x: 200, y: 100, w: 60, h: 60 }),
    createAutoShape('star5', { x: 400, y: 300, w: 80, h: 40 }),
  ];
  addShapes(slide, shapes);
  return { deck, ids: shapes.map((s) => s.id) };
}

describe('slides', () => {
  it('creates a 16:9 deck with a title slide', () => {
    const deck = createPresentation();
    expect(deck.size).toEqual({ width: 960, height: 540 });
    expect(deck.slides).toHaveLength(1);
    expect(deck.slides[0]!.layout).toBe('title');
    expect(deck.slides[0]!.shapes.map((s) => (s as AutoShape).placeholder?.role)).toEqual([
      'ctrTitle',
      'subTitle',
    ]);
  });

  it('adds, duplicates, moves and deletes slides', () => {
    const deck = createPresentation();
    const a = deck.slides[0]!.id;
    const b = addSlide(deck, 'titleContent').id;
    const c = addSlide(deck, 'blank', 0).id;
    expect(deck.slides.map((s) => s.id)).toEqual([a, c, b]);
    const copy = duplicateSlides(deck, [a])[0]!;
    expect(deck.slides.map((s) => s.id)).toEqual([a, copy, c, b]);
    expect(deck.slides[1]!.shapes[0]!.id).not.toBe(deck.slides[0]!.shapes[0]!.id);
    moveSlides(deck, [a], 4);
    expect(deck.slides.map((s) => s.id)).toEqual([copy, c, b, a]);
    moveSlides(deck, [b, a], 0);
    expect(deck.slides.map((s) => s.id)).toEqual([b, a, copy, c]);
    deleteSlides(deck, [copy, c]);
    expect(deck.slides.map((s) => s.id)).toEqual([b, a]);
  });

  it('changes layout keeping filled placeholders', () => {
    const deck = createPresentation();
    const slide = deck.slides[0]!;
    const title = slide.shapes[0] as AutoShape;
    title.text = textFrom('Hello');
    setLayout(deck, slide.id, 'twoContent');
    const roles = slide.shapes.map((s) => [
      (s as AutoShape).placeholder?.role,
      (s as AutoShape).placeholder?.idx,
    ]);
    expect(roles).toEqual([
      ['title', undefined],
      ['obj', 1],
      ['obj', 2],
    ]);
    expect((slide.shapes[0] as AutoShape).text!.paragraphs[0]!.runs[0]!.text).toBe('Hello');
    expect(slide.shapes[0]!.id).toBe(title.id);
  });
});

describe('shapes', () => {
  it('moves, resizes and deletes', () => {
    const { deck, ids } = deckWithShapes();
    const slide = deck.slides[0]!;
    moveShapes(slide, [ids[0]!, ids[1]!], 5, -5);
    expect(slide.shapes.map((s) => [s.x, s.y])).toEqual([
      [15, 5],
      [205, 95],
      [400, 300],
    ]);
    setShapeBox(slide, ids[2]!, { x: 0, y: 0, w: 10, h: 20, rotation: 30 });
    expect(slide.shapes[2]).toMatchObject({ x: 0, y: 0, w: 10, h: 20, rotation: 30 });
    setShapeAnimation(slide, ids[1]!, {
      kind: 'entrance',
      effect: 'fade',
      trigger: 'onClick',
      duration: 500,
    });
    deleteShapes(slide, [ids[1]!]);
    expect(slide.shapes.map((s) => s.id)).toEqual([ids[0], ids[2]]);
    expect(slide.animations).toEqual([]);
  });

  it('changes z-order', () => {
    const { deck, ids } = deckWithShapes();
    const slide = deck.slides[0]!;
    const [a, b, c] = ids as [string, string, string];
    const order = () => slide.shapes.map((s) => s.id);
    reorderShapes(slide, [a], 'forward');
    expect(order()).toEqual([b, a, c]);
    reorderShapes(slide, [a], 'front');
    expect(order()).toEqual([b, c, a]);
    reorderShapes(slide, [a], 'back');
    expect(order()).toEqual([a, b, c]);
    reorderShapes(slide, [c], 'backward');
    expect(order()).toEqual([a, c, b]);
    reorderShapes(slide, [a], 'backward');
    expect(order()).toEqual([a, c, b]);
  });

  it('groups and ungroups, scaling members with the group', () => {
    const { deck, ids } = deckWithShapes();
    const slide = deck.slides[0]!;
    const groupId = groupShapes(slide, [ids[0]!, ids[1]!])!;
    expect(slide.shapes.map((s) => s.id)).toEqual([groupId, ids[2]]);
    const group = slide.shapes[0] as GroupShape;
    expect(group).toMatchObject({ x: 10, y: 10, w: 250, h: 150 });
    moveShapes(slide, [groupId], 10, 10);
    expect(group.children.map((c) => [c.x, c.y])).toEqual([
      [20, 20],
      [210, 110],
    ]);
    setShapeBox(slide, groupId, { x: 20, y: 20, w: 500, h: 300 });
    expect(group.children[1]).toMatchObject({ x: 400, y: 200, w: 120, h: 120 });
    expect(ungroupShapes(slide, [groupId])).toEqual([ids[0], ids[1]]);
    expect(slide.shapes.map((s) => s.id)).toEqual([ids[0], ids[1], ids[2]]);
  });

  it('aligns and distributes', () => {
    const { deck, ids } = deckWithShapes();
    const slide = deck.slides[0]!;
    alignShapes(deck, slide, ids, 'left');
    expect(slide.shapes.map((s) => s.x)).toEqual([10, 10, 10]);
    alignShapes(deck, slide, [ids[0]!], 'center');
    expect(slide.shapes[0]!.x).toBe(430);
    alignShapes(deck, slide, ids, 'bottom');
    expect(slide.shapes.map((s) => s.y + s.h)).toEqual([340, 340, 340]);
    slide.shapes[0]!.x = 0;
    slide.shapes[1]!.x = 100;
    slide.shapes[2]!.x = 500;
    distributeShapes(slide, ids, 'h');
    // Total span 0..580, widths 100+60+80 = 240, gaps (580-240)/2 = 170.
    expect(slide.shapes.map((s) => s.x)).toEqual([0, 270, 500]);
  });

  it('formats text runs and paragraphs', () => {
    const box = createTextBox({ x: 0, y: 0, w: 100, h: 40 }, 'a\nb');
    applyRunFormat(box, { bold: true, size: 30, color: 'accent2' });
    applyParagraphFormat(box, { align: 'center', bullet: 'number' });
    expect(box.text!.paragraphs).toEqual([
      {
        runs: [{ text: 'a', bold: true, size: 30, color: 'accent2' }],
        align: 'center',
        bullet: 'number',
      },
      {
        runs: [{ text: 'b', bold: true, size: 30, color: 'accent2' }],
        align: 'center',
        bullet: 'number',
      },
    ]);
    applyRunFormat(box, { size: undefined });
    expect(box.text!.paragraphs[0]!.runs[0]!.size).toBeUndefined();
  });

  it('switches slide size to 4:3 scaling content to fit', () => {
    const { deck } = deckWithShapes();
    setSlideSize(deck, SLIDE_4_3);
    expect(deck.size).toEqual(SLIDE_4_3);
    expect(deck.slides[0]!.shapes[0]).toMatchObject({ x: 7.5, w: 75 });
  });
});

describe('geometry', () => {
  it('resizes from corners and sides, keeping the opposite edge fixed', () => {
    const box = { x: 100, y: 100, w: 200, h: 100, rotation: 0 };
    expect(resizeBox(box, 'se', { x: 400, y: 250 })).toEqual({
      x: 100,
      y: 100,
      w: 300,
      h: 150,
      rotation: 0,
    });
    expect(resizeBox(box, 'nw', { x: 50, y: 80 })).toEqual({
      x: 50,
      y: 80,
      w: 250,
      h: 120,
      rotation: 0,
    });
    expect(resizeBox(box, 'e', { x: 350, y: 999 })).toMatchObject({
      x: 100,
      y: 100,
      w: 250,
      h: 100,
    });
    // Shift keeps the aspect ratio (2:1).
    expect(resizeBox(box, 'se', { x: 500, y: 150 }, true)).toMatchObject({ w: 400, h: 200 });
  });

  it('resizes rotated boxes about the opposite handle', () => {
    const box = { x: 0, y: 0, w: 100, h: 100, rotation: 90 };
    // Rotated 90°, the local "e" handle points down; drag it 50 further.
    const out = resizeBox(box, 'e', { x: 50, y: 150 });
    expect(out.w).toBeCloseTo(150);
    expect(out.h).toBeCloseTo(100);
    const bounds = boundsOf(out);
    expect(bounds.y).toBeCloseTo(0);
    expect(bounds.y + bounds.h).toBeCloseTo(150);
  });

  it('computes rotation with 15° snapping', () => {
    const box = { x: 0, y: 0, w: 100, h: 100 };
    expect(rotationTowards(box, { x: 50, y: -100 })).toBe(0);
    expect(rotationTowards(box, { x: 200, y: 50 })).toBe(90);
    expect(rotationTowards(box, { x: 200, y: 10 }, true)).toBe(75);
  });
});

describe('DeckStore undo', () => {
  it('undoes and redoes edits and tracks dirty state', () => {
    const { deck, ids } = deckWithShapes();
    const store = new DeckStore(deck);
    expect(store.dirty).toBe(false);
    store.applySlide('Move', (slide) => moveShapes(slide, [ids[0]!], 10, 0));
    expect(store.currentSlide!.shapes[0]!.x).toBe(20);
    expect(store.dirty).toBe(true);
    store.applySlide('Group', (slide) => groupShapes(slide, [ids[0]!, ids[1]!]));
    expect(store.currentSlide!.shapes).toHaveLength(2);
    store.undo.undo();
    expect(store.currentSlide!.shapes).toHaveLength(3);
    store.undo.undo();
    expect(store.currentSlide!.shapes[0]!.x).toBe(10);
    expect(store.dirty).toBe(false);
    store.undo.redo();
    expect(store.currentSlide!.shapes[0]!.x).toBe(20);
    // The original snapshot is untouched by later edits.
    expect(deck.slides[0]!.shapes[0]!.x).toBe(10);
  });

  it('merges consecutive nudges into one step', () => {
    const { deck, ids } = deckWithShapes();
    const store = new DeckStore(deck);
    for (let i = 0; i < 5; i++) {
      store.applySlide('Nudge', (slide) => moveShapes(slide, [ids[0]!], 1, 0), 'nudge');
    }
    expect(store.currentSlide!.shapes[0]!.x).toBe(15);
    store.undo.undo();
    expect(store.currentSlide!.shapes[0]!.x).toBe(10);
    expect(store.undo.canUndo).toBe(false);
  });

  it('drops selection of shapes removed by undo', () => {
    const deck = createPresentation();
    const store = new DeckStore(deck);
    const shape = createAutoShape('rect', { x: 0, y: 0, w: 10, h: 10 });
    store.applySlide('Insert', (slide) => addShapes(slide, [shape]));
    store.select({ shapeIds: [shape.id] });
    store.undo.undo();
    expect(store.selection.shapeIds).toEqual([]);
  });
});
