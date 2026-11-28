import type { CellRef, Layout, LineFragment, Page } from './layout';
import type { GlyphRun } from './lines';
import type { TextMeasurer } from './measure';

/** A document position: a text offset inside a paragraph (optionally inside a table cell). */
export interface Position {
  block: number;
  offset: number;
  cell?: CellRef;
}

/** Caret geometry for a position, in page coordinates. */
export interface CaretPoint {
  page: number;
  x: number;
  /** Top of the line box. */
  y: number;
  height: number;
  baseline: number;
}

const sameCell = (a: CellRef | undefined, b: CellRef | undefined): boolean =>
  a === b || (!!a && !!b && a.row === b.row && a.col === b.col && a.para === b.para);

function countSpaces(text: string): number {
  let n = 0;
  for (let i = 0; i < text.length; i++) if (text.charCodeAt(i) === 32) n++;
  return n;
}

/** X of the boundary `k` code units into a text run. */
function textRunX(run: GlyphRun, k: number, measurer: TextMeasurer): number {
  if (k <= 0) return run.x;
  if (k >= run.text.length) return run.x + run.width;
  const prefix = run.text.slice(0, k);
  return run.x + measurer.measure(prefix, run.font).width + countSpaces(prefix) * run.wordSpacing;
}

/** X coordinate of `offset` on a line fragment. */
export function lineOffsetToX(line: LineFragment, offset: number, measurer: TextMeasurer): number {
  for (const run of line.runs) {
    if (offset < run.start) return run.x;
    if (offset <= run.end) {
      if (run.kind === 'text') return textRunX(run, offset - run.start, measurer);
      return offset === run.start ? run.x : run.x + run.width;
    }
  }
  const last = line.runs.at(-1);
  return last ? last.x + last.width : line.textX;
}

/** Nearest offset on a line fragment to `x`. */
export function lineXToOffset(line: LineFragment, x: number, measurer: TextMeasurer): number {
  const runs = line.runs;
  const first = runs[0];
  if (!first) return line.start;
  if (x <= first.x) return first.start;
  for (const run of runs) {
    if (x >= run.x + run.width) continue;
    if (run.kind !== 'text') return x < run.x + run.width / 2 ? run.start : run.end;
    let prevX = run.x;
    let prevK = 0;
    for (let k = 1; k <= run.text.length; k++) {
      const code = run.text.charCodeAt(k);
      if (k < run.text.length && code >= 0xdc00 && code <= 0xdfff) continue;
      const kx = textRunX(run, k, measurer);
      if (kx >= x) return run.start + (x - prevX <= kx - x ? prevK : k);
      prevX = kx;
      prevK = k;
    }
    return run.end;
  }
  const last = runs.at(-1)!;
  // Past the end: stay before a trailing manual line break, else the line end.
  return line.end > last.end ? last.end : line.end;
}

function firstPageAtOrAfter(pages: Page[], block: number): number {
  let lo = 0;
  let hi = pages.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (pages[mid]!.start.block < block) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

/** Finds the body line fragment showing `pos`, preferring the later line at a wrap point. */
export function findLine(
  layout: Layout,
  pos: Position,
): { page: number; line: LineFragment } | null {
  const pages = layout.pages;
  let best: { page: number; line: LineFragment } | null = null;
  for (let i = Math.max(0, firstPageAtOrAfter(pages, pos.block) - 1); i < pages.length; i++) {
    const page = pages[i]!;
    if (page.start.block > pos.block) break;
    for (const f of page.fragments) {
      if (f.kind !== 'line' || f.block !== pos.block || !sameCell(f.cell, pos.cell)) continue;
      if (f.start <= pos.offset && pos.offset <= f.end && (!best || f.start === pos.offset)) {
        best = { page: i, line: f };
      }
    }
  }
  return best;
}

/** Screen geometry for a document position, or null if it is not laid out. */
export function positionToPoint(
  layout: Layout,
  pos: Position,
  measurer: TextMeasurer,
): CaretPoint | null {
  const hit = findLine(layout, pos);
  if (!hit) return null;
  const { line } = hit;
  return {
    page: hit.page,
    x: lineOffsetToX(line, pos.offset, measurer),
    y: line.y,
    height: line.height,
    baseline: line.baseline,
  };
}

/** Document position nearest to a point on a page (body text only). */
export function pointToPosition(
  layout: Layout,
  pageIndex: number,
  x: number,
  y: number,
  measurer: TextMeasurer,
): Position | null {
  const page = layout.pages[pageIndex];
  if (!page) return null;
  let best: LineFragment | null = null;
  let bestDy = Infinity;
  let bestDx = Infinity;
  for (const f of page.fragments) {
    if (f.kind !== 'line') continue;
    const dy = y < f.y ? f.y - y : y >= f.y + f.height ? y - (f.y + f.height) + 1e-9 : 0;
    const dx = x < f.x ? f.x - x : x > f.x + f.width ? x - (f.x + f.width) : 0;
    if (dy < bestDy || (dy === bestDy && dx < bestDx)) {
      best = f;
      bestDy = dy;
      bestDx = dx;
    }
  }
  if (!best) return null;
  const pos: Position = { block: best.block, offset: lineXToOffset(best, x, measurer) };
  if (best.cell) pos.cell = best.cell;
  return pos;
}
