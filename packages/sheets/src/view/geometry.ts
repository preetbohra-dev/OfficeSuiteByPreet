import type { CellRange } from '../model/address';
import type { Sheet } from '../model/sheet';

export const HEADER_H = 20;

/** What is on screen. All lengths are sheet pixels (CSS px at 100% zoom). */
export interface Viewport {
  /** Size of the grid area in sheet px. */
  width: number;
  height: number;
  /** Offset of the scrolling panes past the frozen rows/columns. */
  scrollX: number;
  scrollY: number;
  headerW: number;
  headerH: number;
  frozenRows: number;
  frozenCols: number;
  frozenW: number;
  frozenH: number;
}

export interface Rect {
  x: number;
  y: number;
  w: number;
  h: number;
}

/** Row header width grows with the number of digits, like Excel's. */
export function headerWidth(lastRow: number): number {
  return Math.max(32, String(lastRow + 1).length * 7 + 14);
}

export function makeViewport(
  sheet: Sheet,
  width: number,
  height: number,
  scrollX: number,
  scrollY: number,
): Viewport {
  const show = sheet.showHeadings;
  const frozenRows = sheet.freeze.rows;
  const frozenCols = sheet.freeze.cols;
  const frozenH = sheet.rows.offset(frozenRows);
  const frozenW = sheet.cols.offset(frozenCols);
  const headerH = show ? HEADER_H : 0;
  const firstRow = sheet.rows.indexAt(frozenH + scrollY);
  const rowsVisible = Math.ceil(height / sheet.rows.defaultSize) + 1;
  const headerW = show ? headerWidth(firstRow + rowsVisible) : 0;
  return {
    width,
    height,
    scrollX,
    scrollY,
    headerW,
    headerH,
    frozenRows,
    frozenCols,
    frozenW,
    frozenH,
  };
}

/** Left edge of a column on screen. Frozen columns stay put; others scroll. */
export function colX(
  vp: Viewport,
  sheet: Sheet,
  col: number,
  frozenPane = col < vp.frozenCols,
): number {
  const off = sheet.cols.offset(col);
  return frozenPane ? vp.headerW + off : vp.headerW + vp.frozenW + off - vp.frozenW - vp.scrollX;
}

export function rowY(
  vp: Viewport,
  sheet: Sheet,
  row: number,
  frozenPane = row < vp.frozenRows,
): number {
  const off = sheet.rows.offset(row);
  return frozenPane ? vp.headerH + off : vp.headerH + vp.frozenH + off - vp.frozenH - vp.scrollY;
}

/** Visible indices of an axis in the scrolling pane. */
function visible(axis: Sheet['rows'], length: number, from: number, max: number): number[] {
  const out: number[] = [];
  let i = axis.indexAt(from);
  let pos = axis.offset(i);
  while (i < max && pos < from + length) {
    if (axis.size(i) > 0) out.push(i);
    pos += axis.size(i);
    i++;
  }
  return out;
}

export interface PaneLayout {
  frozenRows: number[];
  scrollRows: number[];
  frozenCols: number[];
  scrollCols: number[];
}

export function layoutPanes(vp: Viewport, sheet: Sheet): PaneLayout {
  const frozenRows: number[] = [];
  for (let r = 0; r < vp.frozenRows; r++) if (sheet.rows.size(r) > 0) frozenRows.push(r);
  const frozenCols: number[] = [];
  for (let c = 0; c < vp.frozenCols; c++) if (sheet.cols.size(c) > 0) frozenCols.push(c);
  const scrollRows = visible(
    sheet.rows,
    vp.height - vp.headerH - vp.frozenH,
    vp.frozenH + vp.scrollY,
    sheet.rows.count,
  ).filter((r) => r >= vp.frozenRows);
  const scrollCols = visible(
    sheet.cols,
    vp.width - vp.headerW - vp.frozenW,
    vp.frozenW + vp.scrollX,
    sheet.cols.count,
  ).filter((c) => c >= vp.frozenCols);
  return { frozenRows, scrollRows, frozenCols, scrollCols };
}

/** Screen rectangle of a range (positioned by the pane of its top-left cell). */
export function rangeRect(vp: Viewport, sheet: Sheet, r: CellRange): Rect {
  const x = colX(vp, sheet, r.left);
  const y = rowY(vp, sheet, r.top);
  const x2 = colX(vp, sheet, r.right) + sheet.cols.size(r.right);
  const y2 = rowY(vp, sheet, r.bottom) + sheet.rows.size(r.bottom);
  return { x, y, w: Math.max(0, x2 - x), h: Math.max(0, y2 - y) };
}

export type Hit =
  | { kind: 'corner' }
  | { kind: 'colHeader'; col: number; resize?: number }
  | { kind: 'rowHeader'; row: number; resize?: number }
  | { kind: 'cell'; row: number; col: number };

function axisAt(
  axis: Sheet['rows'],
  pos: number,
  origin: number,
  frozenCount: number,
  frozenLen: number,
  scroll: number,
): number {
  const p = pos - origin;
  if (p < frozenLen) return axis.indexAt(p);
  return Math.max(frozenCount, axis.indexAt(p + scroll));
}

/** What is under a point (sheet px relative to the grid's top-left). */
export function hitTest(vp: Viewport, sheet: Sheet, x: number, y: number): Hit {
  const col = axisAt(sheet.cols, x, vp.headerW, vp.frozenCols, vp.frozenW, vp.scrollX);
  const row = axisAt(sheet.rows, y, vp.headerH, vp.frozenRows, vp.frozenH, vp.scrollY);
  if (y < vp.headerH && x < vp.headerW) return { kind: 'corner' };
  if (y < vp.headerH) {
    const left = colX(vp, sheet, col);
    const right = left + sheet.cols.size(col);
    if (right - x <= 4) return { kind: 'colHeader', col, resize: col };
    if (x - left <= 3 && col > 0) {
      let prev = col - 1;
      while (prev > 0 && sheet.cols.size(prev) === 0) prev--;
      return { kind: 'colHeader', col, resize: prev };
    }
    return { kind: 'colHeader', col };
  }
  if (x < vp.headerW) {
    const top = rowY(vp, sheet, row);
    const bottom = top + sheet.rows.size(row);
    if (bottom - y <= 3) return { kind: 'rowHeader', row, resize: row };
    if (y - top <= 2 && row > 0) {
      let prev = row - 1;
      while (prev > 0 && sheet.rows.size(prev) === 0) prev--;
      return { kind: 'rowHeader', row, resize: prev };
    }
    return { kind: 'rowHeader', row };
  }
  return { kind: 'cell', row, col };
}

/** Scroll offsets that bring a cell into view (unchanged when already visible). */
export function scrollToReveal(
  vp: Viewport,
  sheet: Sheet,
  row: number,
  col: number,
): { x: number; y: number } {
  let { scrollX: x, scrollY: y } = vp;
  if (col >= vp.frozenCols) {
    const left = sheet.cols.offset(col) - vp.frozenW;
    const right = left + sheet.cols.size(col);
    const view = vp.width - vp.headerW - vp.frozenW;
    if (left < x) x = left;
    else if (right > x + view) x = Math.max(left - Math.max(0, view - (right - left)), 0);
  }
  if (row >= vp.frozenRows) {
    const top = sheet.rows.offset(row) - vp.frozenH;
    const bottom = top + sheet.rows.size(row);
    const view = vp.height - vp.headerH - vp.frozenH;
    if (top < y) y = top;
    else if (bottom > y + view) y = Math.max(top - Math.max(0, view - (bottom - top)), 0);
  }
  return { x: Math.max(0, x), y: Math.max(0, y) };
}
