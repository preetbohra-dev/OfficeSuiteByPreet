import { columnToLetters } from '@workdeck/formula';
import { inRange, isFullCols, isFullRows, rangesIntersect, type CellRange } from '../model/address';
import { ConditionalEvaluator } from '../model/conditional';
import type { SpreadsheetDocument } from '../model/document';
import type { RefToken } from '../model/formulaText';
import type { Sheet } from '../model/sheet';
import { cssFont, ptToPx, DEFAULT_SIZE, type BorderSide, type CellStyle } from '../model/style';
import { colX, layoutPanes, rangeRect, rowY, type Rect, type Viewport } from './geometry';

export interface GridColors {
  background: string;
  gridline: string;
  header: string;
  headerText: string;
  headerBorder: string;
  headerSelected: string;
  headerSelectedText: string;
  accent: string;
  selectionFill: string;
  text: string;
}

export const LIGHT_COLORS: GridColors = {
  background: '#FFFFFF',
  gridline: '#E1E1E1',
  header: '#F5F5F5',
  headerText: '#444444',
  headerBorder: '#D4D4D4',
  headerSelected: '#FDE9C9',
  headerSelectedText: '#7C2D12',
  accent: '#B45309',
  selectionFill: 'rgba(180, 83, 9, 0.12)',
  text: '#000000',
};

export interface RenderState {
  doc: SpreadsheetDocument;
  sheet: Sheet;
  vp: Viewport;
  /** Device pixels per sheet pixel (devicePixelRatio × zoom). */
  scale: number;
  ranges: CellRange[];
  active: { row: number; col: number };
  /** Hide the selection while pointing at references. */
  editing?: { row: number; col: number; refs: RefToken[] };
  copySource?: CellRange;
  fillPreview?: CellRange;
  colors?: GridColors;
}

const measureCache = new Map<string, number>();

function measure(ctx: CanvasRenderingContext2D, font: string, text: string): number {
  const k = font + '\u0000' + text;
  let w = measureCache.get(k);
  if (w === undefined) {
    if (measureCache.size > 20000) measureCache.clear();
    ctx.font = font;
    w = ctx.measureText(text).width;
    measureCache.set(k, w);
  }
  return w;
}

/** Breaks text into lines that fit `width` (for wrapped cells). */
export function wrapLines(
  ctx: CanvasRenderingContext2D,
  font: string,
  text: string,
  width: number,
): string[] {
  const out: string[] = [];
  for (const para of text.split('\n')) {
    const words = para.split(/(\s+)/);
    let line = '';
    for (const w of words) {
      const next = line + w;
      if (line && measure(ctx, font, next.trimEnd()) > width) {
        out.push(line.trimEnd());
        line = w.trimStart();
      } else line = next;
    }
    out.push(line);
  }
  return out;
}

/** Height in px a cell's content needs (row autofit). */
export function contentHeight(
  ctx: CanvasRenderingContext2D,
  style: CellStyle,
  text: string,
  width: number,
): number {
  const size = ptToPx(style.size ?? DEFAULT_SIZE);
  const lineH = Math.ceil(size * 1.25);
  const lines = style.wrap
    ? wrapLines(ctx, cssFont(style), text, width - 6).length
    : text.split('\n').length;
  return lines * lineH + 5;
}

/** Width in px a cell's displayed text needs (column autofit). */
export function contentWidth(
  ctx: CanvasRenderingContext2D,
  style: CellStyle,
  text: string,
): number {
  const font = cssFont(style);
  return (
    Math.max(...text.split('\n').map((l) => measure(ctx, font, l))) + 8 + (style.indent ?? 0) * 9
  );
}

function setLine(ctx: CanvasRenderingContext2D, scale: number, px: number, color: string) {
  ctx.lineWidth = px / scale;
  ctx.strokeStyle = color;
}

/** Snap a coordinate to the centre of a device pixel. */
function snap(v: number, scale: number): number {
  return (Math.round(v * scale) + 0.5) / scale;
}

function borderWidth(b: BorderSide): number {
  return b.style === 'medium' ? 2 : b.style === 'thick' ? 3 : 1;
}

function drawBorder(
  ctx: CanvasRenderingContext2D,
  scale: number,
  b: BorderSide,
  x1: number,
  y1: number,
  x2: number,
  y2: number,
) {
  const w = borderWidth(b);
  ctx.save();
  setLine(ctx, scale, w, b.color ?? '#000000');
  if (b.style === 'dashed') ctx.setLineDash([(4 / scale) * Math.max(1, scale / 2), 2]);
  else if (b.style === 'dotted') ctx.setLineDash([1, 1.5]);
  const horizontal = y1 === y2;
  const draw = (off: number) => {
    ctx.beginPath();
    if (horizontal) {
      const y = snap(y1 + off, scale);
      ctx.moveTo(x1, y);
      ctx.lineTo(x2, y);
    } else {
      const x = snap(x1 + off, scale);
      ctx.moveTo(x, y1);
      ctx.lineTo(x, y2);
    }
    ctx.stroke();
  };
  if (b.style === 'double') {
    ctx.lineWidth = 1 / scale;
    draw(-1);
    draw(1);
  } else draw(-0.5);
  ctx.restore();
}

interface CellInfo {
  row: number;
  col: number;
  rect: Rect;
  style: CellStyle;
  text: string;
  color?: string;
  kind: string;
  merge?: CellRange;
}

/** Draws the grid: cells, headers and selection, for every pane. */
export function renderGrid(ctx: CanvasRenderingContext2D, st: RenderState): void {
  const { doc, sheet, vp, scale } = st;
  const colors = st.colors ?? LIGHT_COLORS;
  const panes = layoutPanes(vp, sheet);
  const cond = new ConditionalEvaluator(doc, sheet);
  ctx.save();
  ctx.fillStyle = colors.background;
  ctx.fillRect(0, 0, vp.width, vp.height);
  ctx.textBaseline = 'alphabetic';

  const splitX = vp.headerW + vp.frozenW;
  const splitY = vp.headerH + vp.frozenH;
  const paneDefs = [
    {
      rows: panes.frozenRows,
      cols: panes.frozenCols,
      clip: { x: vp.headerW, y: vp.headerH, w: vp.frozenW, h: vp.frozenH },
    },
    {
      rows: panes.frozenRows,
      cols: panes.scrollCols,
      clip: { x: splitX, y: vp.headerH, w: vp.width - splitX, h: vp.frozenH },
    },
    {
      rows: panes.scrollRows,
      cols: panes.frozenCols,
      clip: { x: vp.headerW, y: splitY, w: vp.frozenW, h: vp.height - splitY },
    },
    {
      rows: panes.scrollRows,
      cols: panes.scrollCols,
      clip: { x: splitX, y: splitY, w: vp.width - splitX, h: vp.height - splitY },
    },
  ];
  for (const pane of paneDefs) {
    if (!pane.rows.length || !pane.cols.length || pane.clip.w <= 0 || pane.clip.h <= 0) continue;
    ctx.save();
    ctx.beginPath();
    ctx.rect(pane.clip.x, pane.clip.y, pane.clip.w, pane.clip.h);
    ctx.clip();
    drawCells(ctx, st, colors, cond, pane.rows, pane.cols, pane.clip);
    drawOverlays(ctx, st, colors);
    ctx.restore();
  }

  // Frozen pane dividers.
  setLine(ctx, scale, 1, '#BFBFBF');
  if (vp.frozenRows) {
    ctx.beginPath();
    ctx.moveTo(0, snap(splitY, scale));
    ctx.lineTo(vp.width, snap(splitY, scale));
    ctx.stroke();
  }
  if (vp.frozenCols) {
    ctx.beginPath();
    ctx.moveTo(snap(splitX, scale), 0);
    ctx.lineTo(snap(splitX, scale), vp.height);
    ctx.stroke();
  }
  if (sheet.showHeadings) drawHeaders(ctx, st, colors, panes);
  ctx.restore();
}

function drawCells(
  ctx: CanvasRenderingContext2D,
  st: RenderState,
  colors: GridColors,
  cond: ConditionalEvaluator,
  rows: number[],
  cols: number[],
  clip: Rect,
) {
  const { doc, sheet, vp, scale } = st;
  const xs = cols.map((c) => colX(vp, sheet, c));
  const ys = rows.map((r) => rowY(vp, sheet, r));
  const x0 = xs[0]!;
  const y0 = ys[0]!;
  const xEnd = xs[xs.length - 1]! + sheet.cols.size(cols[cols.length - 1]!);
  const yEnd = ys[ys.length - 1]! + sheet.rows.size(rows[rows.length - 1]!);
  const visibleRange: CellRange = {
    top: rows[0]!,
    bottom: rows[rows.length - 1]!,
    left: cols[0]!,
    right: cols[cols.length - 1]!,
  };
  const merges = sheet.merges.filter((m) => rangesIntersect(m, visibleRange));
  const inMerge = (row: number, col: number) => merges.find((m) => inRange(m, row, col));

  // Gridlines.
  if (sheet.showGridlines) {
    setLine(ctx, scale, 1, colors.gridline);
    ctx.beginPath();
    for (let i = 0; i < cols.length; i++) {
      const x = snap(xs[i]! + sheet.cols.size(cols[i]!) - 1 / scale, scale);
      ctx.moveTo(x, Math.max(y0, clip.y));
      ctx.lineTo(x, Math.min(yEnd, clip.y + clip.h));
    }
    for (let i = 0; i < rows.length; i++) {
      const y = snap(ys[i]! + sheet.rows.size(rows[i]!) - 1 / scale, scale);
      ctx.moveTo(Math.max(x0, clip.x), y);
      ctx.lineTo(Math.min(xEnd, clip.x + clip.w), y);
    }
    ctx.stroke();
  }

  const cells: CellInfo[] = [];
  const hasCond = sheet.condFormats.length > 0;
  const collect = (row: number, col: number, rect: Rect, merge?: CellRange) => {
    const style0 = doc.getStyle(sheet, row, col);
    const hasContent = !doc.isBlank(sheet, row, col);
    const c = hasCond && hasContent ? cond.styleAt(row, col) : undefined;
    const style = c
      ? {
          ...style0,
          ...(c.fill ? { fill: c.fill } : {}),
          ...(c.color ? { color: c.color } : {}),
          ...(c.bold ? { bold: true } : {}),
        }
      : style0;
    if (
      !hasContent &&
      !style.fill &&
      !style.borderTop &&
      !style.borderBottom &&
      !style.borderLeft &&
      !style.borderRight &&
      !merge
    )
      return;
    const disp = hasContent
      ? doc.getDisplay(sheet, row, col)
      : { text: '', kind: 'blank' as const };
    cells.push({
      row,
      col,
      rect,
      style,
      text: disp.text,
      color: 'color' in disp ? disp.color : undefined,
      kind: disp.kind,
      merge,
    });
  };

  for (let i = 0; i < rows.length; i++) {
    const row = rows[i]!;
    const h = sheet.rows.size(row);
    for (let j = 0; j < cols.length; j++) {
      const col = cols[j]!;
      if (merges.length && inMerge(row, col)) continue;
      collect(row, col, { x: xs[j]!, y: ys[i]!, w: sheet.cols.size(col), h });
    }
  }
  for (const m of merges) collect(m.top, m.left, rangeRect(vp, sheet, m), m);

  // Fills (merged areas paint white to hide inner gridlines).
  for (const c of cells) {
    const fill = c.style.fill ?? (c.merge ? colors.background : undefined);
    if (!fill) continue;
    ctx.fillStyle = fill;
    ctx.fillRect(
      c.rect.x,
      c.rect.y,
      c.rect.w - (c.merge && !c.style.fill && sheet.showGridlines ? 1 / scale : 0),
      c.rect.h - (c.merge && !c.style.fill && sheet.showGridlines ? 1 / scale : 0),
    );
  }

  // Text.
  const occupied = (row: number, col: number) =>
    !doc.isBlank(sheet, row, col) || !!inMerge(row, col);
  for (const c of cells) {
    if (!c.text) continue;
    drawText(ctx, st, colors, c, occupied, xs, cols);
  }

  // Borders.
  for (const c of cells) {
    const s = c.style;
    const { x, y, w, h } = c.rect;
    if (s.borderTop) drawBorder(ctx, scale, s.borderTop, x - 1, y, x + w, y);
    if (s.borderBottom) drawBorder(ctx, scale, s.borderBottom, x - 1, y + h, x + w, y + h);
    if (s.borderLeft) drawBorder(ctx, scale, s.borderLeft, x, y - 1, x, y + h);
    if (s.borderRight) drawBorder(ctx, scale, s.borderRight, x + w, y - 1, x + w, y + h);
  }

  // AutoFilter buttons on the header row.
  const f = sheet.filter;
  if (f && rows.includes(f.range.top)) {
    for (let j = 0; j < cols.length; j++) {
      const col = cols[j]!;
      if (col < f.range.left || col > f.range.right) continue;
      const r = filterButtonRect(st.vp, sheet, f.range.top, col);
      const active = !!f.columns[col];
      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(r.x, r.y, r.w, r.h);
      setLine(ctx, scale, 1, '#A6A6A6');
      ctx.strokeRect(snap(r.x, scale), snap(r.y, scale), r.w - 1 / scale, r.h - 1 / scale);
      ctx.fillStyle = '#404040';
      ctx.beginPath();
      const cx = r.x + r.w / 2;
      const cy = r.y + r.h / 2 + (active ? -2 : 0);
      ctx.moveTo(cx - 3.5, cy - 1.5);
      ctx.lineTo(cx + 3.5, cy - 1.5);
      ctx.lineTo(cx, cy + 2);
      ctx.fill();
      if (active) {
        ctx.fillRect(cx - 3, cy + 4, 6, 1.2);
      }
    }
  }
}

/** Where the AutoFilter dropdown button of a header cell is drawn. */
export function filterButtonRect(vp: Viewport, sheet: Sheet, row: number, col: number): Rect {
  const x = colX(vp, sheet, col) + sheet.cols.size(col);
  const y = rowY(vp, sheet, row) + sheet.rows.size(row);
  const size = Math.min(16, sheet.rows.size(row) - 2);
  return { x: x - size - 2, y: y - size - 2, w: size, h: size };
}

function drawText(
  ctx: CanvasRenderingContext2D,
  st: RenderState,
  colors: GridColors,
  c: CellInfo,
  occupied: (row: number, col: number) => boolean,
  xs: number[],
  cols: number[],
) {
  const { sheet } = st;
  const s = c.style;
  const font = cssFont(s);
  const size = ptToPx(s.size ?? DEFAULT_SIZE);
  const lineH = Math.ceil(size * 1.25);
  const padX = 3 + (s.indent ?? 0) * 9;
  let { x, w } = c.rect;
  const { y, h } = c.rect;
  const isNum = c.kind === 'number';
  let align =
    s.hAlign ?? (isNum ? 'right' : c.kind === 'boolean' || c.kind === 'error' ? 'center' : 'left');
  if (align === 'justify') align = 'left';
  let text = c.text;
  ctx.font = font;
  let lines: string[];
  if (s.wrap && !isNum) lines = wrapLines(ctx, font, text, w - padX * 2);
  else lines = text.split('\n').slice(0, Math.max(1, Math.floor(h / lineH)) || 1);
  // Numbers that do not fit show ####.
  if (isNum && !s.wrap && measure(ctx, font, text) > w - 4 && !c.merge) {
    const hash = measure(ctx, font, '#');
    text = '#'.repeat(Math.max(1, Math.floor((w - 4) / hash)));
    lines = [text];
  }
  // Text overflows into empty neighbours.
  let clipX = x;
  let clipW = w;
  if (!s.wrap && !isNum && !c.merge && lines.length === 1) {
    const need = measure(ctx, font, lines[0]!) + padX * 2;
    if (need > w) {
      const idx = cols.indexOf(c.col);
      if (align === 'left' || align === 'center') {
        let j = idx + 1;
        while (j < cols.length && clipX + clipW < x + need && !occupied(c.row, cols[j]!)) {
          clipW = xs[j]! + sheet.cols.size(cols[j]!) - clipX;
          j++;
        }
      }
      if (align === 'right' || align === 'center') {
        let j = idx - 1;
        while (j >= 0 && clipX > x + w - need && !occupied(c.row, cols[j]!)) {
          clipW += clipX - xs[j]!;
          clipX = xs[j]!;
          j--;
        }
      }
      if (align === 'center') {
        const mid = x + w / 2;
        x = mid - need / 2;
        w = need;
      } else if (align === 'right') {
        x = x + w - need;
        w = need;
      } else w = need;
      // Hide gridlines under overflowing text.
      if (clipW > c.rect.w) {
        ctx.fillStyle = colors.background;
        const ex = align === 'right' ? clipX : c.rect.x + c.rect.w;
        const ew = clipW - c.rect.w;
        ctx.fillRect(ex, y, ew - 1 / st.scale, h - 1 / st.scale);
      }
    }
  }
  ctx.save();
  ctx.beginPath();
  ctx.rect(clipX, y, clipW - 1 / st.scale, h);
  ctx.clip();
  ctx.fillStyle = c.color ?? s.color ?? colors.text;
  ctx.textAlign = align === 'center' ? 'center' : align === 'right' ? 'right' : 'left';
  const tx = align === 'center' ? x + w / 2 : align === 'right' ? x + w - padX : x + padX;
  const total = lines.length * lineH;
  const v = s.vAlign ?? 'bottom';
  let ty = v === 'top' ? y + 2 : v === 'middle' ? y + (h - total) / 2 : y + h - total - 2;
  ty = Math.max(ty, s.wrap ? y + 1 : -Infinity);
  const ascent = size * 0.95;
  for (const line of lines) {
    const baseline = ty + (lineH - size) / 2 + ascent;
    ctx.fillText(line, tx, baseline);
    if (s.underline || s.strike) {
      const lw = measure(ctx, font, line);
      const lx =
        ctx.textAlign === 'center' ? tx - lw / 2 : ctx.textAlign === 'right' ? tx - lw : tx;
      ctx.fillRect(
        lx,
        s.underline ? baseline + 1.5 : baseline - size * 0.3,
        lw,
        Math.max(1, size / 14),
      );
      if (s.underline && s.strike)
        ctx.fillRect(lx, baseline - size * 0.3, lw, Math.max(1, size / 14));
    }
    ty += lineH;
  }
  ctx.restore();
}

function drawOverlays(ctx: CanvasRenderingContext2D, st: RenderState, colors: GridColors) {
  const { vp, sheet, scale } = st;
  const rect = (r: CellRange) => rangeRect(vp, sheet, r);
  if (st.editing) {
    for (const ref of st.editing.refs) {
      const r = rect(ref.range);
      ctx.fillStyle = ref.color + '1A';
      ctx.fillRect(r.x, r.y, r.w, r.h);
      setLine(ctx, scale, 2, ref.color);
      ctx.strokeRect(r.x + 1 / scale, r.y + 1 / scale, r.w - 2 / scale, r.h - 2 / scale);
    }
  }
  // Selection fill (everything except the active cell) and border.
  const ranges = st.ranges;
  const multi = ranges.length > 1 || ranges.some((r) => r.top !== r.bottom || r.left !== r.right);
  const activeMerge = st.doc.mergeAt(sheet, st.active.row, st.active.col);
  const activeRect = rect(
    activeMerge ?? {
      top: st.active.row,
      left: st.active.col,
      bottom: st.active.row,
      right: st.active.col,
    },
  );
  if (multi) {
    ctx.save();
    ctx.beginPath();
    ctx.rect(activeRect.x, activeRect.y, activeRect.w, activeRect.h);
    ctx.rect(0, 0, vp.width, vp.height);
    ctx.clip('evenodd');
    ctx.fillStyle = colors.selectionFill;
    for (const r of ranges) {
      const rr = rect(r);
      ctx.fillRect(rr.x, rr.y, rr.w, rr.h);
    }
    ctx.restore();
  }
  const last = ranges[ranges.length - 1]!;
  const lr = rect(last);
  {
    setLine(ctx, scale, 2, colors.accent);
    if (ranges.length > 1) {
      setLine(ctx, scale, 1, colors.accent);
      ctx.strokeRect(
        snap(activeRect.x, scale),
        snap(activeRect.y, scale),
        activeRect.w - 1 / scale,
        activeRect.h - 1 / scale,
      );
    } else {
      ctx.strokeRect(lr.x, lr.y, lr.w - 1 / scale, lr.h - 1 / scale);
      // Fill handle.
      if (!st.editing) {
        const hx = lr.x + lr.w - 1 / scale;
        const hy = lr.y + lr.h - 1 / scale;
        ctx.fillStyle = '#FFFFFF';
        ctx.fillRect(hx - 4, hy - 4, 8, 8);
        ctx.fillStyle = colors.accent;
        ctx.fillRect(hx - 3, hy - 3, 6, 6);
      }
    }
  }
  // Outline the whole spill range when the active cell is (or is spilled from) an array formula.
  const anchor =
    st.doc.engine.getSpillAnchor(sheet.name, st.active.row, st.active.col) ?? st.active;
  const spill = st.doc.engine.source.getSpill?.(sheet.name, anchor.row, anchor.col);
  if (spill) {
    const r = rect(spill);
    ctx.save();
    setLine(ctx, scale, 1, colors.accent);
    ctx.setLineDash([3, 2]);
    ctx.strokeRect(r.x + 0.5, r.y + 0.5, r.w - 1, r.h - 1);
    ctx.restore();
  }
  if (st.copySource) {
    const r = rect(st.copySource);
    ctx.save();
    setLine(ctx, scale, 2, colors.accent);
    ctx.setLineDash([4, 3]);
    ctx.strokeRect(r.x + 1, r.y + 1, r.w - 2, r.h - 2);
    ctx.restore();
  }
  if (st.fillPreview) {
    const r = rect(st.fillPreview);
    ctx.save();
    setLine(ctx, scale, 1, '#666666');
    ctx.setLineDash([3, 2]);
    ctx.strokeRect(r.x + 0.5, r.y + 0.5, r.w - 1, r.h - 1);
    ctx.restore();
  }
}

function drawHeaders(
  ctx: CanvasRenderingContext2D,
  st: RenderState,
  colors: GridColors,
  panes: ReturnType<typeof layoutPanes>,
) {
  const { vp, sheet, scale } = st;
  const selCols = (c: number) => st.ranges.some((r) => c >= r.left && c <= r.right);
  const selRows = (r: number) => st.ranges.some((x) => r >= x.top && r <= x.bottom);
  const fullCol = (c: number) =>
    st.ranges.some((r) => isFullCols(r) && c >= r.left && c <= r.right);
  const fullRow = (r: number) =>
    st.ranges.some((x) => isFullRows(x) && r >= x.top && r <= x.bottom);
  ctx.font = `${11}px "Segoe UI", system-ui, sans-serif`;
  ctx.textBaseline = 'middle';
  ctx.textAlign = 'center';

  // Column headers.
  ctx.save();
  ctx.beginPath();
  ctx.rect(vp.headerW, 0, vp.width - vp.headerW, vp.headerH);
  ctx.clip();
  ctx.fillStyle = colors.header;
  ctx.fillRect(vp.headerW, 0, vp.width, vp.headerH);
  for (const c of [...panes.frozenCols, ...panes.scrollCols]) {
    const x = colX(vp, sheet, c);
    const w = sheet.cols.size(c);
    if (c >= vp.frozenCols && x + w <= vp.headerW + vp.frozenW) continue;
    const sel = selCols(c);
    if (sel) {
      ctx.fillStyle = fullCol(c) ? colors.accent : colors.headerSelected;
      ctx.fillRect(x, 0, w, vp.headerH);
    }
    ctx.fillStyle = sel ? (fullCol(c) ? '#FFFFFF' : colors.headerSelectedText) : colors.headerText;
    ctx.fillText(columnToLetters(c), x + w / 2, vp.headerH / 2 + 0.5);
    setLine(ctx, scale, 1, colors.headerBorder);
    ctx.beginPath();
    ctx.moveTo(snap(x + w - 1 / scale, scale), 0);
    ctx.lineTo(snap(x + w - 1 / scale, scale), vp.headerH);
    ctx.stroke();
    if (sel && !fullCol(c)) {
      ctx.fillStyle = colors.accent;
      ctx.fillRect(x, vp.headerH - 2, w, 2);
    }
  }
  ctx.restore();

  // Row headers.
  ctx.save();
  ctx.beginPath();
  ctx.rect(0, vp.headerH, vp.headerW, vp.height - vp.headerH);
  ctx.clip();
  ctx.fillStyle = colors.header;
  ctx.fillRect(0, vp.headerH, vp.headerW, vp.height);
  for (const r of [...panes.frozenRows, ...panes.scrollRows]) {
    const y = rowY(vp, sheet, r);
    const h = sheet.rows.size(r);
    if (r >= vp.frozenRows && y + h <= vp.headerH + vp.frozenH) continue;
    const sel = selRows(r);
    if (sel) {
      ctx.fillStyle = fullRow(r) ? colors.accent : colors.headerSelected;
      ctx.fillRect(0, y, vp.headerW, h);
    }
    ctx.fillStyle = sel ? (fullRow(r) ? '#FFFFFF' : colors.headerSelectedText) : colors.headerText;
    ctx.textAlign = 'right';
    ctx.fillText(String(r + 1), vp.headerW - 6, y + h / 2 + 0.5);
    setLine(ctx, scale, 1, colors.headerBorder);
    ctx.beginPath();
    ctx.moveTo(0, snap(y + h - 1 / scale, scale));
    ctx.lineTo(vp.headerW, snap(y + h - 1 / scale, scale));
    ctx.stroke();
    if (sel && !fullRow(r)) {
      ctx.fillStyle = colors.accent;
      ctx.fillRect(vp.headerW - 2, y, 2, h);
    }
  }
  ctx.restore();

  // Corner and header edges.
  ctx.fillStyle = colors.header;
  ctx.fillRect(0, 0, vp.headerW, vp.headerH);
  ctx.fillStyle = '#B4B4B4';
  ctx.beginPath();
  ctx.moveTo(vp.headerW - 4, vp.headerH - 13);
  ctx.lineTo(vp.headerW - 4, vp.headerH - 4);
  ctx.lineTo(vp.headerW - 13, vp.headerH - 4);
  ctx.fill();
  setLine(ctx, scale, 1, colors.headerBorder);
  ctx.beginPath();
  ctx.moveTo(0, snap(vp.headerH - 1 / scale, scale));
  ctx.lineTo(vp.width, snap(vp.headerH - 1 / scale, scale));
  ctx.moveTo(snap(vp.headerW - 1 / scale, scale), 0);
  ctx.lineTo(snap(vp.headerW - 1 / scale, scale), vp.height);
  ctx.stroke();
}
