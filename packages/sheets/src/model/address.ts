import { MAX_COLS, MAX_ROWS, columnToLetters, lettersToColumn } from '@workdeck/formula';

export { MAX_COLS, MAX_ROWS };

export interface CellPos {
  row: number;
  col: number;
}

/** A rectangle of cells, 0-based and inclusive. */
export interface CellRange {
  top: number;
  left: number;
  bottom: number;
  right: number;
}

/** Map key for a cell; fits comfortably in a double. */
export const cellKey = (row: number, col: number): number => row * MAX_COLS + col;
export const keyRow = (key: number): number => Math.floor(key / MAX_COLS);
export const keyCol = (key: number): number => key % MAX_COLS;

export function cellRange(row: number, col: number): CellRange {
  return { top: row, left: col, bottom: row, right: col };
}

/** Normalised range between two corners. */
export function rangeOf(a: CellPos, b: CellPos): CellRange {
  return {
    top: Math.min(a.row, b.row),
    left: Math.min(a.col, b.col),
    bottom: Math.max(a.row, b.row),
    right: Math.max(a.col, b.col),
  };
}

export function inRange(r: CellRange, row: number, col: number): boolean {
  return row >= r.top && row <= r.bottom && col >= r.left && col <= r.right;
}

export function rangesIntersect(a: CellRange, b: CellRange): boolean {
  return a.left <= b.right && b.left <= a.right && a.top <= b.bottom && b.top <= a.bottom;
}

export function intersection(a: CellRange, b: CellRange): CellRange | undefined {
  if (!rangesIntersect(a, b)) return undefined;
  return {
    top: Math.max(a.top, b.top),
    left: Math.max(a.left, b.left),
    bottom: Math.min(a.bottom, b.bottom),
    right: Math.min(a.right, b.right),
  };
}

export function unionRange(a: CellRange, b: CellRange): CellRange {
  return {
    top: Math.min(a.top, b.top),
    left: Math.min(a.left, b.left),
    bottom: Math.max(a.bottom, b.bottom),
    right: Math.max(a.right, b.right),
  };
}

export function containsRange(outer: CellRange, inner: CellRange): boolean {
  return (
    inner.top >= outer.top &&
    inner.bottom <= outer.bottom &&
    inner.left >= outer.left &&
    inner.right <= outer.right
  );
}

export function rangeEquals(a: CellRange, b: CellRange): boolean {
  return a.top === b.top && a.left === b.left && a.bottom === b.bottom && a.right === b.right;
}

export const rangeRows = (r: CellRange): number => r.bottom - r.top + 1;
export const rangeCols = (r: CellRange): number => r.right - r.left + 1;
export const rangeArea = (r: CellRange): number => rangeRows(r) * rangeCols(r);

export const isFullRows = (r: CellRange): boolean => r.left === 0 && r.right === MAX_COLS - 1;
export const isFullCols = (r: CellRange): boolean => r.top === 0 && r.bottom === MAX_ROWS - 1;

export const FULL_SHEET: CellRange = { top: 0, left: 0, bottom: MAX_ROWS - 1, right: MAX_COLS - 1 };

export function formatCell(row: number, col: number, abs = false): string {
  const d = abs ? '$' : '';
  return `${d}${columnToLetters(col)}${d}${row + 1}`;
}

/** `A1`, `A1:B2`, `A:C` (whole columns) or `2:5` (whole rows). */
export function formatRange(r: CellRange, abs = false): string {
  const d = abs ? '$' : '';
  if (isFullCols(r) && !isFullRows(r)) {
    return `${d}${columnToLetters(r.left)}:${d}${columnToLetters(r.right)}`;
  }
  if (isFullRows(r) && !isFullCols(r)) return `${d}${r.top + 1}:${d}${r.bottom + 1}`;
  const a = formatCell(r.top, r.left, abs);
  return r.top === r.bottom && r.left === r.right
    ? a
    : `${a}:${formatCell(r.bottom, r.right, abs)}`;
}

function parsePart(text: string): { row?: number; col?: number } | undefined {
  const m = /^\$?([A-Za-z]{0,3})\$?(\d{0,7})$/.exec(text);
  if (!m || (!m[1] && !m[2])) return undefined;
  const out: { row?: number; col?: number } = {};
  if (m[1]) {
    const col = lettersToColumn(m[1]);
    if (col < 0 || col >= MAX_COLS) return undefined;
    out.col = col;
  }
  if (m[2]) {
    const row = Number(m[2]) - 1;
    if (row < 0 || row >= MAX_ROWS) return undefined;
    out.row = row;
  }
  return out;
}

/**
 * Parses `A1`, `$A$1:B2`, `A:C`, `3:5` or a sheet-qualified form (`Sheet2!A1:B3`,
 * `'My Sheet'!A1`).
 */
export function parseRange(text: string): { sheet?: string; range: CellRange } | undefined {
  let t = text.trim();
  let sheet: string | undefined;
  const bang = t.lastIndexOf('!');
  if (bang >= 0) {
    sheet = t.slice(0, bang);
    if (sheet.startsWith("'") && sheet.endsWith("'"))
      sheet = sheet.slice(1, -1).replace(/''/g, "'");
    t = t.slice(bang + 1);
  }
  const [a, b, extra] = t.split(':');
  if (extra !== undefined || a === undefined) return undefined;
  const pa = parsePart(a);
  const pb = b === undefined ? pa : parsePart(b);
  if (!pa || !pb) return undefined;
  let range: CellRange;
  if (
    pa.row !== undefined &&
    pa.col !== undefined &&
    pb.row !== undefined &&
    pb.col !== undefined
  ) {
    range = rangeOf({ row: pa.row, col: pa.col }, { row: pb.row, col: pb.col });
  } else if (b !== undefined && pa.row === undefined && pb.row === undefined) {
    range = {
      top: 0,
      bottom: MAX_ROWS - 1,
      left: Math.min(pa.col!, pb.col!),
      right: Math.max(pa.col!, pb.col!),
    };
  } else if (b !== undefined && pa.col === undefined && pb.col === undefined) {
    range = {
      left: 0,
      right: MAX_COLS - 1,
      top: Math.min(pa.row!, pb.row!),
      bottom: Math.max(pa.row!, pb.row!),
    };
  } else {
    return undefined;
  }
  return sheet === undefined ? { range } : { sheet, range };
}

/** Iterates the cells of a range row by row. */
export function* cellsOf(r: CellRange): Generator<CellPos> {
  for (let row = r.top; row <= r.bottom; row++) {
    for (let col = r.left; col <= r.right; col++) yield { row, col };
  }
}

/** Adjusts a range for inserted (count > 0) or deleted rows/columns. Undefined when deleted. */
export function shiftRange(
  r: CellRange,
  axis: 'row' | 'col',
  at: number,
  count: number,
): CellRange | undefined {
  const [lo, hi] = axis === 'row' ? [r.top, r.bottom] : [r.left, r.right];
  const max = axis === 'row' ? MAX_ROWS : MAX_COLS;
  let nlo = lo;
  let nhi = hi;
  if (count > 0) {
    if (lo >= at) nlo = Math.min(max - 1, lo + count);
    if (hi >= at) nhi = Math.min(max - 1, hi + count);
  } else {
    const n = -count;
    const end = at + n;
    nlo = lo < at ? lo : lo >= end ? lo - n : at;
    nhi = hi < at ? hi : hi >= end ? hi - n : at - 1;
    if (nhi < nlo) return undefined;
  }
  return axis === 'row' ? { ...r, top: nlo, bottom: nhi } : { ...r, left: nlo, right: nhi };
}
