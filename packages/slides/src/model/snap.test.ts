import { describe, expect, it } from 'vitest';
import { snapBox, snapValue } from './snap';

const slide = { width: 960, height: 540 };

describe('snapBox', () => {
  it('snaps a box centre to the slide centre lines', () => {
    const r = snapBox({ x: 427, y: 216, w: 100, h: 100 }, slide, [], 6);
    expect(r.dx).toBe(3);
    expect(r.dy).toBe(4);
    expect(r.guides).toEqual([
      { axis: 'x', pos: 480, from: 0, to: 540 },
      { axis: 'y', pos: 270, from: 0, to: 960 },
    ]);
  });

  it('snaps edges to slide edges', () => {
    const r = snapBox({ x: -4, y: 527, w: 50, h: 10 }, slide, [], 6);
    expect(r.dx).toBe(4);
    expect(r.dy).toBe(3);
  });

  it('snaps to other shapes and spans the guide over both', () => {
    const other = { x: 300, y: 50, w: 100, h: 40 };
    const r = snapBox({ x: 302, y: 200, w: 30, h: 30 }, slide, [other], 6);
    expect(r.dx).toBe(-2);
    expect(r.dy).toBe(0);
    expect(r.guides).toEqual([{ axis: 'x', pos: 300, from: 50, to: 230 }]);
  });

  it('prefers the nearest candidate and ignores ones beyond the threshold', () => {
    const r = snapBox({ x: 100, y: 100, w: 10, h: 10 }, slide, [{ x: 112, y: 0, w: 5, h: 5 }], 6);
    // Right edge 110 → 112 (2 away) beats nothing else; y has no candidate within 6.
    expect(r.dx).toBe(2);
    expect(r.dy).toBe(0);
    expect(snapBox({ x: 100, y: 100, w: 10, h: 10 }, slide, [], 6)).toEqual({
      dx: 0,
      dy: 0,
      guides: [],
    });
  });
});

describe('snapValue', () => {
  it('snaps to the closest candidate within threshold', () => {
    expect(snapValue(97, [100, 90], 5)).toBe(100);
    expect(snapValue(80, [100, 90], 5)).toBe(80);
  });
});
