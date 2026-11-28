import type { Box } from './geometry';

/** A guide line drawn while snapping: vertical (`x`) or horizontal (`y`) at `pos`. */
export interface Guide {
  axis: 'x' | 'y';
  pos: number;
  /** Extent of the line along the other axis. */
  from: number;
  to: number;
}

export interface SnapResult {
  dx: number;
  dy: number;
  guides: Guide[];
}

interface Candidate {
  value: number;
  /** Other-axis extent of the thing being snapped to (for drawing the guide). */
  from: number;
  to: number;
}

function edges(b: Box, axis: 'x' | 'y'): number[] {
  return axis === 'x' ? [b.x, b.x + b.w / 2, b.x + b.w] : [b.y, b.y + b.h / 2, b.y + b.h];
}

function bestOffset(
  moving: number[],
  candidates: Candidate[],
  threshold: number,
): { offset: number; hits: Candidate[] } | undefined {
  let best: number | undefined;
  for (const m of moving) {
    for (const c of candidates) {
      const d = c.value - m;
      if (Math.abs(d) <= threshold && (best === undefined || Math.abs(d) < Math.abs(best))) {
        best = d;
      }
    }
  }
  if (best === undefined) return undefined;
  const offset = best;
  const hits = candidates.filter((c) =>
    moving.some((m) => Math.abs(c.value - (m + offset)) < 0.01),
  );
  return { offset, hits };
}

/**
 * Snaps a moving box (already offset by the drag) to the slide's edges and centre lines
 * and to the edges/centres of other shapes. Returns the extra offset to apply and the
 * guides to draw. `threshold` is in slide units.
 */
export function snapBox(
  box: Box,
  slide: { width: number; height: number },
  others: Box[],
  threshold: number,
): SnapResult {
  const slideBox: Box = { x: 0, y: 0, w: slide.width, h: slide.height };
  const cand = (axis: 'x' | 'y'): Candidate[] => {
    const out: Candidate[] = [];
    for (const b of [slideBox, ...others]) {
      const [from, to] = axis === 'x' ? [b.y, b.y + b.h] : [b.x, b.x + b.w];
      for (const value of edges(b, axis)) out.push({ value, from, to });
    }
    return out;
  };
  const sx = bestOffset(edges(box, 'x'), cand('x'), threshold);
  const sy = bestOffset(edges(box, 'y'), cand('y'), threshold);
  const dx = sx?.offset ?? 0;
  const dy = sy?.offset ?? 0;
  const moved = { ...box, x: box.x + dx, y: box.y + dy };
  const guides: Guide[] = [];
  const addGuides = (axis: 'x' | 'y', hits: Candidate[] | undefined) => {
    const seen = new Set<number>();
    for (const hit of hits ?? []) {
      const key = Math.round(hit.value * 100);
      if (seen.has(key)) continue;
      seen.add(key);
      const [mFrom, mTo] =
        axis === 'x' ? [moved.y, moved.y + moved.h] : [moved.x, moved.x + moved.w];
      const sameValue = (hits ?? []).filter((h) => Math.round(h.value * 100) === key);
      guides.push({
        axis,
        pos: hit.value,
        from: Math.min(mFrom, ...sameValue.map((h) => h.from)),
        to: Math.max(mTo, ...sameValue.map((h) => h.to)),
      });
    }
  };
  addGuides('x', sx?.hits);
  addGuides('y', sy?.hits);
  return { dx, dy, guides };
}

/** Snaps a single value (e.g. a resize edge) to the nearest candidate within threshold. */
export function snapValue(value: number, candidates: number[], threshold: number): number {
  let best = value;
  let dist = threshold + 1;
  for (const c of candidates) {
    const d = Math.abs(c - value);
    if (d <= threshold && d < dist) {
      best = c;
      dist = d;
    }
  }
  return best;
}
