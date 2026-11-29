import {
  MAX_COLS,
  MAX_ROWS,
  cellKey,
  keyCol,
  keyRow,
  type CellPos,
  type CellRange,
} from './address';
import type { Sheet } from './sheet';

/** Sorted indices of non-empty cells along one row or column. */
function lineIndices(sheet: Sheet, fixed: number, vertical: boolean): number[] {
  const out: number[] = [];
  for (const k of sheet.cells.keys()) {
    if (vertical ? keyCol(k) === fixed : keyRow(k) === fixed)
      out.push(vertical ? keyRow(k) : keyCol(k));
  }
  return out.sort((a, b) => a - b);
}

/**
 * Ctrl+Arrow: from a non-empty cell with a non-empty neighbour, go to the end of the run;
 * otherwise go to the next non-empty cell, or the edge of the sheet.
 */
export function jumpToEdge(sheet: Sheet, pos: CellPos, dRow: number, dCol: number): CellPos {
  const vertical = dRow !== 0;
  const dir = vertical ? dRow : dCol;
  const fixed = vertical ? pos.col : pos.row;
  const cur = vertical ? pos.row : pos.col;
  const max = (vertical ? MAX_ROWS : MAX_COLS) - 1;
  const filled = new Set(lineIndices(sheet, fixed, vertical));
  const has = (i: number) => filled.has(i);
  const hidden = (i: number) => (vertical ? sheet.rows.isHidden(i) : sheet.cols.isHidden(i));
  const next = (i: number) => {
    let j = i + dir;
    while (j >= 0 && j <= max && hidden(j)) j += dir;
    return j;
  };
  const make = (i: number): CellPos =>
    vertical ? { row: i, col: pos.col } : { row: pos.row, col: i };
  let n = next(cur);
  if (n < 0 || n > max) return pos;
  if (has(cur) && has(n)) {
    let i = n;
    for (let j = next(i); j >= 0 && j <= max && has(j); j = next(j)) i = j;
    return make(i);
  }
  // Find the next filled cell in the direction.
  const sorted = [...filled].sort((a, b) => a - b);
  if (dir > 0) {
    const target = sorted.find((i) => i >= n && !hidden(i));
    return make(target ?? max);
  }
  for (let i = sorted.length - 1; i >= 0; i--) {
    if (sorted[i]! <= n && !hidden(sorted[i]!)) return make(sorted[i]!);
  }
  n = 0;
  return make(n);
}

/** The contiguous block of data around a cell (Ctrl+A, Ctrl+Shift+*, chart/sort defaults). */
export function currentRegion(sheet: Sheet, pos: CellPos): CellRange {
  const r: CellRange = { top: pos.row, left: pos.col, bottom: pos.row, right: pos.col };
  const filled = (row: number, col: number) =>
    row >= 0 && col >= 0 && row < MAX_ROWS && col < MAX_COLS && sheet.cells.has(cellKey(row, col));
  let grew = true;
  while (grew) {
    grew = false;
    // Check the ring around r (including diagonals).
    for (let col = r.left - 1; col <= r.right + 1; col++) {
      if (filled(r.top - 1, col)) {
        r.top--;
        grew = true;
        break;
      }
    }
    for (let col = r.left - 1; col <= r.right + 1; col++) {
      if (filled(r.bottom + 1, col)) {
        r.bottom++;
        grew = true;
        break;
      }
    }
    for (let row = r.top - 1; row <= r.bottom + 1; row++) {
      if (filled(row, r.left - 1)) {
        r.left--;
        grew = true;
        break;
      }
    }
    for (let row = r.top - 1; row <= r.bottom + 1; row++) {
      if (filled(row, r.right + 1)) {
        r.right++;
        grew = true;
        break;
      }
    }
    if (grew) {
      r.top = Math.max(0, r.top);
      r.left = Math.max(0, r.left);
    }
  }
  return r;
}

/** Ctrl+End: the last used row and column. */
export function lastCell(sheet: Sheet): CellPos {
  let row = 0;
  let col = 0;
  for (const k of sheet.cells.keys()) {
    row = Math.max(row, keyRow(k));
    col = Math.max(col, keyCol(k));
  }
  for (const k of sheet.styles.keys()) {
    row = Math.max(row, keyRow(k));
    col = Math.max(col, keyCol(k));
  }
  return { row, col };
}
