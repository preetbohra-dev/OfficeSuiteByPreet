import { describe, expect, it } from 'vitest';
import { addAnimation, addSlide, createAutoShape, createPresentation } from '../model/ops';
import type { Presentation } from '../model/types';
import {
  buildSteps,
  hiddenShapesAt,
  keyToShowAction,
  reduceShow,
  showInfo,
  startShow,
  type ShowAction,
  type ShowState,
} from './state';

function deck(): { p: Presentation; a: string; b: string; c: string } {
  const p = createPresentation();
  addSlide(p, 'titleContent');
  addSlide(p, 'blank');
  addSlide(p, 'blank');
  const slide = p.slides[1]!;
  const [a, b, c] = ['rect', 'ellipse', 'star5'].map((g) => {
    const s = createAutoShape(g as 'rect', { x: 0, y: 0, w: 10, h: 10 });
    slide.shapes.push(s);
    return s.id;
  }) as [string, string, string];
  const anim = (
    shapeId: string,
    kind: 'entrance' | 'exit',
    trigger: 'onClick' | 'withPrevious' | 'afterPrevious',
  ) => addAnimation(slide, shapeId, { kind, effect: 'fade', trigger, duration: 400 });
  anim(a, 'entrance', 'onClick');
  anim(b, 'entrance', 'withPrevious');
  anim(c, 'entrance', 'afterPrevious');
  anim(a, 'exit', 'onClick');
  p.slides[2]!.hidden = true;
  return { p, a, b, c };
}

function run(p: Presentation, state: ShowState, ...actions: ShowAction[]): ShowState {
  const info = showInfo(p);
  return actions.reduce((s, a) => reduceShow(s, a, info), state);
}

describe('build steps', () => {
  it('groups animations by click with delays for with/after previous', () => {
    const { p } = deck();
    const steps = buildSteps(p.slides[1]!);
    expect(steps.map((s) => s.map((t) => t.delay))).toEqual([[], [0, 0, 400], [0]]);
  });

  it('computes which shapes are hidden at each step', () => {
    const { p, a, b, c } = deck();
    const slide = p.slides[1]!;
    expect(hiddenShapesAt(slide, 0)).toEqual(new Set([a, b, c]));
    expect(hiddenShapesAt(slide, 1)).toEqual(new Set());
    expect(hiddenShapesAt(slide, 2)).toEqual(new Set([a]));
  });
});

describe('slide show navigation', () => {
  it('steps through clicks, skips hidden slides and ends', () => {
    const { p } = deck();
    let s = startShow(showInfo(p));
    const at = () => [s.slide, s.step, s.ended];
    expect(at()).toEqual([0, 0, false]);
    s = run(p, s, { type: 'next' });
    expect(at()).toEqual([1, 0, false]);
    s = run(p, s, { type: 'next' }, { type: 'next' });
    expect(at()).toEqual([1, 2, false]);
    s = run(p, s, { type: 'next' });
    expect(at()).toEqual([3, 0, false]);
    s = run(p, s, { type: 'next' });
    expect(at()).toEqual([3, 0, true]);
    s = run(p, s, { type: 'next' });
    expect(at()).toEqual([3, 0, true]);
    s = run(p, s, { type: 'prev' });
    expect(at()).toEqual([3, 0, false]);
    s = run(p, s, { type: 'prev' });
    // Back onto a slide lands on its last build step.
    expect(at()).toEqual([1, 2, false]);
    expect(s.move).toBe('backward');
    s = run(p, s, { type: 'prev' }, { type: 'prev' }, { type: 'prev' });
    expect(at()).toEqual([0, 0, false]);
    s = run(p, s, { type: 'prev' });
    expect(at()).toEqual([0, 0, false]);
  });

  it('supports Home/End, number + Enter and blank screens', () => {
    const { p } = deck();
    let s = startShow(showInfo(p), 1);
    s = run(p, s, { type: 'last' });
    expect([s.slide, s.step]).toEqual([3, 0]);
    s = run(p, s, { type: 'first' });
    expect(s.slide).toBe(0);
    s = run(p, s, { type: 'digit', digit: '3' }, { type: 'enter' });
    // Typing a number jumps even to a hidden slide.
    expect([s.slide, s.move]).toEqual([2, 'jump']);
    s = run(p, s, { type: 'digit', digit: '9' }, { type: 'enter' });
    expect(s.slide).toBe(2);
    s = run(p, s, { type: 'blank', color: 'black' });
    expect(s.blank).toBe('black');
    s = run(p, s, { type: 'blank', color: 'white' });
    expect(s.blank).toBe('white');
    s = run(p, s, { type: 'next' });
    // The first key after a blank screen only clears it.
    expect([s.blank, s.slide]).toEqual([null, 2]);
  });

  it('maps keys like PowerPoint', () => {
    expect(keyToShowAction('ArrowRight')).toEqual({ type: 'next' });
    expect(keyToShowAction(' ')).toEqual({ type: 'next' });
    expect(keyToShowAction('PageUp')).toEqual({ type: 'prev' });
    expect(keyToShowAction('Home')).toEqual({ type: 'first' });
    expect(keyToShowAction('7')).toEqual({ type: 'digit', digit: '7' });
    expect(keyToShowAction('b')).toEqual({ type: 'blank', color: 'black' });
    expect(keyToShowAction('Escape')).toBe('exit');
    expect(keyToShowAction('x')).toBeUndefined();
  });
});
