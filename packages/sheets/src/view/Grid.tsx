import {
  useCallback,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  type KeyboardEvent,
  type PointerEvent as ReactPointerEvent,
} from 'react';
import type { MoveDir, SheetController } from '../app/controller';
import {
  MAX_COLS,
  MAX_ROWS,
  isFullCols,
  isFullRows,
  keyCol,
  keyRow,
  rangeOf,
  type CellPos,
  type CellRange,
} from '../model/address';
import { chartData } from '../model/chart';
import { scanReferences } from '../model/formulaText';
import type { ChartModel } from '../model/sheet';
import { cssFont, ptToPx, DEFAULT_SIZE } from '../model/style';
import { ChartView } from './ChartView';
import { FormulaInput, type FormulaInputHandle } from './FormulaInput';
import {
  colX,
  hitTest,
  makeViewport,
  rangeRect,
  rowY,
  scrollToReveal,
  type Hit,
  type Viewport,
} from './geometry';
import { contentHeight, contentWidth, filterButtonRect, renderGrid } from './render';

/** Browsers cap element sizes; beyond this the scroll position is scaled. */
const MAX_SCROLL_PX = 8_000_000;

export interface GridProps {
  ctrl: SheetController;
  onContextMenu(x: number, y: number, hit: Hit): void;
  onFilterButton(col: number, anchor: { x: number; y: number }): void;
  /** Shows an error to the user (bad formula). */
  onError(message: string): void;
  /** Register the focus sink so the app can return focus to the grid. */
  focusRef?: (focus: () => void) => void;
}

type Drag =
  | { kind: 'select'; add: boolean }
  | { kind: 'rows' | 'cols'; from: number; add: boolean }
  | {
      kind: 'resize';
      axis: 'row' | 'col';
      index: number;
      start: number;
      startSize: number;
      size: number;
    }
  | { kind: 'fill'; source: CellRange; target?: CellRange }
  | { kind: 'point'; anchor: CellPos }
  | {
      kind: 'chart';
      id: string;
      mode: 'move' | 'resize';
      sx: number;
      sy: number;
      orig: ChartModel;
      cur: ChartModel;
    };

let measureCtx: CanvasRenderingContext2D | null | undefined;
function getMeasureCtx(): CanvasRenderingContext2D | null {
  if (measureCtx === undefined) {
    try {
      measureCtx =
        typeof document !== 'undefined' ? document.createElement('canvas').getContext('2d') : null;
    } catch {
      measureCtx = null;
    }
  }
  return measureCtx ?? null;
}

/** Canvas-rendered, virtualised sheet grid with an in-cell editor and chart overlays. */
export function Grid({ ctrl, onContextMenu, onFilterButton, onError, focusRef }: GridProps) {
  const host = useRef<HTMLDivElement>(null);
  const scroller = useRef<HTMLDivElement>(null);
  const canvas = useRef<HTMLCanvasElement>(null);
  const input = useRef<FormulaInputHandle>(null);
  const [size, setSize] = useState({ w: 800, h: 400, sbw: 0, sbh: 0 });
  const [scroll, setScroll] = useState({ x: 0, y: 0 });
  const [extent, setExtent] = useState({ rows: 200, cols: 40 });
  const [drag, setDrag] = useState<Drag>();
  const dragRef = useRef<Drag | undefined>(undefined);
  dragRef.current = drag;
  const sheet = ctrl.sheet;
  const zoom = ctrl.zoom / 100;
  const edit = ctrl.edit;

  const vp: Viewport = useMemo(
    () =>
      makeViewport(
        sheet,
        (size.w - size.sbw) / zoom,
        (size.h - size.sbh) / zoom,
        scroll.x,
        scroll.y,
      ),
    [sheet, size, zoom, scroll, ctrl.version],
  );

  useEffect(() => {
    focusRef?.(() => input.current?.focus());
  }, [focusRef]);

  // Track the host size.
  useLayoutEffect(() => {
    const el = host.current;
    const sc = scroller.current;
    if (!el || !sc) return;
    const update = () =>
      setSize({
        w: el.clientWidth || 800,
        h: el.clientHeight || 400,
        sbw: sc.offsetWidth - sc.clientWidth,
        sbh: sc.offsetHeight - sc.clientHeight,
      });
    update();
    if (typeof ResizeObserver === 'undefined') return;
    const ro = new ResizeObserver(update);
    ro.observe(el);
    return () => ro.disconnect();
  }, []);

  // Scrollable extent grows with data, selection and scrolling (Excel-style).
  const used = useMemo(() => {
    let rows = 0;
    let cols = 0;
    for (const k of sheet.cells.keys()) {
      rows = Math.max(rows, keyRow(k));
      cols = Math.max(cols, keyCol(k));
    }
    return { rows, cols };
  }, [sheet, ctrl.doc.revision]);
  const wantRows = Math.min(
    MAX_ROWS,
    Math.max(extent.rows, used.rows + 100, ctrl.revealPos.row + 50),
  );
  const wantCols = Math.min(
    MAX_COLS,
    Math.max(extent.cols, used.cols + 20, ctrl.revealPos.col + 10),
  );
  if (wantRows !== extent.rows || wantCols !== extent.cols)
    setExtent({ rows: wantRows, cols: wantCols });

  const contentW = (sheet.cols.offset(extent.cols) - vp.frozenW) * zoom + size.w;
  const contentH = (sheet.rows.offset(extent.rows) - vp.frozenH) * zoom + size.h;
  const spacerW = Math.min(contentW, MAX_SCROLL_PX);
  const spacerH = Math.min(contentH, MAX_SCROLL_PX);
  const kx = contentW > spacerW ? (contentW - size.w) / (spacerW - size.w) : 1;
  const ky = contentH > spacerH ? (contentH - size.h) / (spacerH - size.h) : 1;
  const scaleRef = useRef({ kx, ky, zoom });
  scaleRef.current = { kx, ky, zoom };

  const onScroll = () => {
    const sc = scroller.current;
    if (!sc) return;
    const { kx: ax, ky: ay, zoom: z } = scaleRef.current;
    const x = (sc.scrollLeft * ax) / z;
    const y = (sc.scrollTop * ay) / z;
    setScroll((s) => (Math.abs(s.x - x) < 0.01 && Math.abs(s.y - y) < 0.01 ? s : { x, y }));
    // Grow the extent near the end (infinite scrolling).
    const bottomRow = sheet.rows.indexAt(vp.frozenH + y + vp.height);
    const rightCol = sheet.cols.indexAt(vp.frozenW + x + vp.width);
    if (bottomRow + 50 > extent.rows || rightCol + 10 > extent.cols) {
      setExtent((e) => ({
        rows: Math.min(MAX_ROWS, Math.max(e.rows, bottomRow + 200)),
        cols: Math.min(MAX_COLS, Math.max(e.cols, rightCol + 20)),
      }));
    }
  };

  const setScrollTo = useCallback((x: number, y: number) => {
    const sc = scroller.current;
    const { kx: ax, ky: ay, zoom: z } = scaleRef.current;
    setScroll({ x, y });
    if (sc) {
      sc.scrollLeft = (x * z) / ax;
      sc.scrollTop = (y * z) / ay;
    }
  }, []);

  // Reveal the active cell when asked.
  const lastReveal = useRef(-1);
  useLayoutEffect(() => {
    if (lastReveal.current === ctrl.revealSeq) return;
    lastReveal.current = ctrl.revealSeq;
    const p = ctrl.revealPos;
    const next = scrollToReveal(vp, sheet, p.row, p.col);
    if (next.x !== vp.scrollX || next.y !== vp.scrollY) setScrollTo(next.x, next.y);
  });

  // Draw.
  useLayoutEffect(() => {
    const cv = canvas.current;
    if (!cv) return;
    const dpr = (typeof window !== 'undefined' && window.devicePixelRatio) || 1;
    const cssW = size.w - size.sbw;
    const cssH = size.h - size.sbh;
    const wPx = Math.max(1, Math.floor(cssW * dpr));
    const hPx = Math.max(1, Math.floor(cssH * dpr));
    if (cv.width !== wPx) cv.width = wPx;
    if (cv.height !== hPx) cv.height = hPx;
    let ctx: CanvasRenderingContext2D | null;
    try {
      ctx = cv.getContext('2d');
    } catch {
      ctx = null;
    }
    if (!ctx) return;
    const scale = dpr * zoom;
    ctx.setTransform(scale, 0, 0, scale, 0, 0);
    const refs = edit && edit.text.startsWith('=') ? scanReferences(edit.text) : [];
    const editSheet = edit ? ctrl.doc.sheetById(edit.sheetId) : undefined;
    const d = dragRef.current;
    renderGrid(ctx, {
      doc: ctrl.doc,
      sheet,
      vp,
      scale,
      ranges: ctrl.sel.ranges,
      active: ctrl.sel.active,
      editing: edit
        ? {
            row: edit.row,
            col: edit.col,
            refs: refs.filter((r) =>
              r.sheet ? r.sheet.toUpperCase() === sheet.name.toUpperCase() : editSheet === sheet,
            ),
          }
        : undefined,
      copySource: ctrl.copySource,
      fillPreview: d?.kind === 'fill' ? d.target : undefined,
    });
  });

  // ---------- Pointer handling ----------

  const local = (e: { clientX: number; clientY: number }) => {
    const rect = host.current!.getBoundingClientRect();
    return { x: (e.clientX - rect.left) / zoom, y: (e.clientY - rect.top) / zoom };
  };

  const nearFillHandle = (x: number, y: number) => {
    if (ctrl.sel.ranges.length !== 1 || edit) return false;
    const r = rangeRect(vp, sheet, ctrl.activeRange);
    return Math.abs(x - (r.x + r.w)) <= 5 && Math.abs(y - (r.y + r.h)) <= 5;
  };

  const autoScroll = useRef<number | undefined>(undefined);
  const lastPointer = useRef({ x: 0, y: 0 });

  const commitIfEditing = (): boolean => {
    if (!ctrl.edit) return true;
    const err = ctrl.commitEdit('none');
    if (err) {
      onError(err);
      return false;
    }
    return true;
  };

  const cellAt = (x: number, y: number): CellPos => {
    const h = hitTest(vp, sheet, Math.max(vp.headerW + 1, x), Math.max(vp.headerH + 1, y));
    return h.kind === 'cell' ? { row: h.row, col: h.col } : { row: 0, col: 0 };
  };

  const onPointerDown = (e: ReactPointerEvent<HTMLDivElement>) => {
    if (e.button !== 0) return;
    const target = e.target as HTMLElement;
    if (target.closest('.ws-chart, .ws-finput, .ws-autocomplete')) return;
    const { x, y } = local(e);
    lastPointer.current = { x, y };
    const hit = hitTest(vp, sheet, x, y);
    e.preventDefault();
    input.current?.focus();
    host.current?.setPointerCapture?.(e.pointerId);
    if (hit.kind === 'cell' && ctrl.edit && ctrl.pointing) {
      const anchor = { row: hit.row, col: hit.col };
      ctrl.insertReference(rangeOf(anchor, anchor));
      setDrag({ kind: 'point', anchor });
      return;
    }
    if (nearFillHandle(x, y)) {
      setDrag({ kind: 'fill', source: ctrl.activeRange });
      return;
    }
    // AutoFilter dropdown buttons.
    if (
      hit.kind === 'cell' &&
      sheet.filter &&
      hit.row === sheet.filter.range.top &&
      hit.col >= sheet.filter.range.left &&
      hit.col <= sheet.filter.range.right
    ) {
      const b = filterButtonRect(vp, sheet, hit.row, hit.col);
      if (x >= b.x && x <= b.x + b.w && y >= b.y && y <= b.y + b.h) {
        const rect = host.current!.getBoundingClientRect();
        onFilterButton(hit.col, {
          x: rect.left + (b.x + b.w) * zoom,
          y: rect.top + (b.y + b.h) * zoom,
        });
        return;
      }
    }
    if (!commitIfEditing()) return;
    const add = e.ctrlKey || e.metaKey;
    switch (hit.kind) {
      case 'corner':
        ctrl.selectRange({ top: 0, left: 0, bottom: MAX_ROWS - 1, right: MAX_COLS - 1 });
        return;
      case 'colHeader':
        if (hit.resize !== undefined) {
          setDrag({
            kind: 'resize',
            axis: 'col',
            index: hit.resize,
            start: x,
            startSize: sheet.cols.rawSize(hit.resize),
            size: sheet.cols.rawSize(hit.resize),
          });
          return;
        }
        if (e.shiftKey) ctrl.selectCols(ctrl.sel.anchor.col, hit.col);
        else ctrl.selectCols(hit.col, hit.col, add);
        setDrag({ kind: 'cols', from: e.shiftKey ? ctrl.sel.anchor.col : hit.col, add });
        return;
      case 'rowHeader':
        if (hit.resize !== undefined) {
          setDrag({
            kind: 'resize',
            axis: 'row',
            index: hit.resize,
            start: y,
            startSize: sheet.rows.rawSize(hit.resize),
            size: sheet.rows.rawSize(hit.resize),
          });
          return;
        }
        if (e.shiftKey) ctrl.selectRows(ctrl.sel.anchor.row, hit.row);
        else ctrl.selectRows(hit.row, hit.row, add);
        setDrag({ kind: 'rows', from: e.shiftKey ? ctrl.sel.anchor.row : hit.row, add });
        return;
      case 'cell':
        ctrl.select(
          { row: hit.row, col: hit.col },
          { extend: e.shiftKey, add: add && !e.shiftKey },
        );
        setDrag({ kind: 'select', add });
        return;
    }
  };

  const dragTo = (x: number, y: number) => {
    const d = dragRef.current;
    if (!d) return;
    lastPointer.current = { x, y };
    const pos = cellAt(x, y);
    switch (d.kind) {
      case 'select':
        ctrl.extendTo(pos);
        break;
      case 'point': {
        ctrl.insertReference(rangeOf(d.anchor, pos));
        break;
      }
      case 'cols':
        ctrl.selectCols(d.from, pos.col, d.add);
        break;
      case 'rows':
        ctrl.selectRows(d.from, pos.row, d.add);
        break;
      case 'resize': {
        const delta = (d.axis === 'col' ? x : y) - d.start;
        setDrag({ ...d, size: Math.max(0, Math.round(d.startSize + delta)) });
        break;
      }
      case 'fill': {
        const s = d.source;
        const dy = pos.row > s.bottom ? pos.row - s.bottom : pos.row < s.top ? pos.row - s.top : 0;
        const dx = pos.col > s.right ? pos.col - s.right : pos.col < s.left ? pos.col - s.left : 0;
        let target: CellRange | undefined;
        if (Math.abs(dy) >= Math.abs(dx) && dy)
          target = dy > 0 ? { ...s, bottom: pos.row } : { ...s, top: pos.row };
        else if (dx) target = dx > 0 ? { ...s, right: pos.col } : { ...s, left: pos.col };
        setDrag({ ...d, target });
        break;
      }
      case 'chart':
        break;
    }
  };

  const onPointerMove = (e: ReactPointerEvent<HTMLDivElement>) => {
    const { x, y } = local(e);
    const d = dragRef.current;
    if (!d) {
      // Cursor feedback.
      const hit = hitTest(vp, sheet, x, y);
      const el = host.current!;
      el.style.cursor = nearFillHandle(x, y)
        ? 'crosshair'
        : hit.kind === 'colHeader' && hit.resize !== undefined
          ? 'col-resize'
          : hit.kind === 'rowHeader' && hit.resize !== undefined
            ? 'row-resize'
            : hit.kind === 'colHeader'
              ? 's-resize'
              : hit.kind === 'rowHeader'
                ? 'e-resize'
                : 'cell';
      return;
    }
    if (d.kind === 'chart') return;
    dragTo(x, y);
    // Auto-scroll while dragging outside the panes.
    const out =
      x > vp.width - 10 ||
      y > vp.height - 10 ||
      (x < vp.headerW + vp.frozenW && x > 0 && vp.scrollX > 0) ||
      (y < vp.headerH + vp.frozenH && vp.scrollY > 0);
    if (out && d.kind !== 'resize' && autoScroll.current === undefined) {
      const tick = () => {
        const dd = dragRef.current;
        if (!dd) {
          autoScroll.current = undefined;
          return;
        }
        const p = lastPointer.current;
        const { scrollX: sx, scrollY: sy } = scrollStateRef.current;
        let nx = sx;
        let ny = sy;
        if (p.x > vp.width - 10) nx += 20;
        else if (p.x < vp.headerW + vp.frozenW) nx = Math.max(0, nx - 20);
        if (p.y > vp.height - 10) ny += 20;
        else if (p.y < vp.headerH + vp.frozenH) ny = Math.max(0, ny - 20);
        if (nx === sx && ny === sy) {
          autoScroll.current = undefined;
          return;
        }
        setScrollTo(nx, ny);
        dragTo(p.x, p.y);
        autoScroll.current = requestAnimationFrame(tick);
      };
      autoScroll.current = requestAnimationFrame(tick);
    }
  };
  const scrollStateRef = useRef({ scrollX: 0, scrollY: 0 });
  scrollStateRef.current = { scrollX: vp.scrollX, scrollY: vp.scrollY };

  const onPointerUp = () => {
    const d = dragRef.current;
    setDrag(undefined);
    if (autoScroll.current !== undefined) cancelAnimationFrame(autoScroll.current);
    autoScroll.current = undefined;
    if (!d) return;
    if (d.kind === 'resize') {
      const a = d.axis;
      const full = ctrl.sel.ranges.find(
        (r) =>
          (a === 'col' ? isFullCols(r) : isFullRows(r)) &&
          (a === 'col'
            ? d.index >= r.left && d.index <= r.right
            : d.index >= r.top && d.index <= r.bottom),
      );
      const indices = full
        ? range(a === 'col' ? full.left : full.top, a === 'col' ? full.right : full.bottom)
        : [d.index];
      if (d.size === 0) {
        ctrl.doc.transact('Hide', () =>
          indices.forEach((i) => ctrl.doc.setAxisSize(sheet, a, i, undefined, true)),
        );
      } else ctrl.setSize(a, d.size, indices);
    } else if (d.kind === 'fill' && d.target) {
      ctrl.fillTo(d.target);
    } else if (d.kind === 'select' && ctrl.painter) {
      ctrl.applyPainter();
    }
  };

  const autofit = (axis: 'row' | 'col', index: number) => {
    const mctx = getMeasureCtx();
    let best = 0;
    for (const k of sheet.cells.keys()) {
      const r = keyRow(k);
      const c = keyCol(k);
      if ((axis === 'col' ? c : r) !== index) continue;
      if (ctrl.doc.mergeAt(sheet, r, c)) continue;
      const style = ctrl.doc.getStyle(sheet, r, c);
      const text = ctrl.doc.getDisplay(sheet, r, c).text;
      const size = mctx
        ? axis === 'col'
          ? contentWidth(mctx, style, text)
          : contentHeight(mctx, style, text, sheet.cols.size(c))
        : axis === 'col'
          ? text.length * 7 + 8
          : ptToPx(style.size ?? DEFAULT_SIZE) * 1.25 + 5;
      best = Math.max(best, size);
    }
    const full = ctrl.sel.ranges.find((r) =>
      axis === 'col'
        ? isFullCols(r) && index >= r.left && index <= r.right
        : isFullRows(r) && index >= r.top && index <= r.bottom,
    );
    const indices = full
      ? range(axis === 'col' ? full.left : full.top, axis === 'col' ? full.right : full.bottom)
      : [index];
    ctrl.setSize(
      axis,
      best ? Math.ceil(axis === 'row' ? Math.max(20, best) : best) : undefined,
      indices,
    );
  };

  const onDoubleClick = (e: React.MouseEvent<HTMLDivElement>) => {
    if ((e.target as HTMLElement).closest('.ws-chart, .ws-finput')) return;
    const { x, y } = local(e);
    const hit = hitTest(vp, sheet, x, y);
    if (hit.kind === 'colHeader' && hit.resize !== undefined) autofit('col', hit.resize);
    else if (hit.kind === 'rowHeader' && hit.resize !== undefined) autofit('row', hit.resize);
    else if (hit.kind === 'cell' && !ctrl.edit) {
      ctrl.beginEdit(undefined, 'edit');
      input.current?.focus();
    }
  };

  const onWheel = (e: React.WheelEvent<HTMLDivElement>) => {
    if (e.ctrlKey) {
      ctrl.setZoom(ctrl.zoom + (e.deltaY < 0 ? 10 : -10));
      return;
    }
    const sc = scroller.current;
    if (!sc) return;
    const factor = e.deltaMode === 1 ? 20 : e.deltaMode === 2 ? size.h : 1;
    sc.scrollTop += (e.shiftKey ? 0 : e.deltaY) * factor;
    sc.scrollLeft += (e.shiftKey ? e.deltaY : e.deltaX) * factor;
    onScroll();
  };

  // ---------- Keyboard ----------

  const pageRows = Math.max(
    1,
    Math.floor((vp.height - vp.headerH - vp.frozenH) / sheet.rows.defaultSize) - 1,
  );

  const onKey = (e: KeyboardEvent<HTMLTextAreaElement>): boolean => {
    const mod = e.ctrlKey || e.metaKey;
    const e2 = ctrl.edit;
    const arrows: Record<string, MoveDir> = {
      ArrowUp: 'up',
      ArrowDown: 'down',
      ArrowLeft: 'left',
      ArrowRight: 'right',
    };
    if (e2) {
      if (e.key === 'Escape') {
        ctrl.cancelEdit();
        return true;
      }
      if (e.key === 'Enter' && e.altKey) {
        const t = e2.text.slice(0, e2.caret) + '\n' + e2.text.slice(e2.caret);
        ctrl.setEditText(t, e2.caret + 1);
        return true;
      }
      if (e.key === 'Enter' || e.key === 'Tab') {
        const dir: MoveDir =
          e.key === 'Enter' ? (e.shiftKey ? 'up' : 'down') : e.shiftKey ? 'left' : 'right';
        const err = ctrl.commitEdit(
          mod && e.key === 'Enter' ? 'none' : dir,
          mod && e.key === 'Enter',
        );
        if (err) onError(err);
        return true;
      }
      if (e.key === 'F4') {
        ctrl.toggleAbsoluteRef();
        return true;
      }
      if (e.key === 'F2') {
        ctrl.edit = { ...e2, mode: e2.mode === 'edit' ? 'enter' : 'edit' };
        ctrl.emit();
        return true;
      }
      const dir = arrows[e.key];
      if (dir && e2.mode === 'enter') {
        if (ctrl.pointing) {
          ctrl.pointMove(dir, e.shiftKey);
          return true;
        }
        const err = ctrl.commitEdit(dir);
        if (err) onError(err);
        return true;
      }
      return false;
    }
    const dir = arrows[e.key];
    if (dir) {
      ctrl.move(dir, { extend: e.shiftKey, jump: mod });
      return true;
    }
    switch (e.key) {
      case 'Enter':
        ctrl.advance(e.shiftKey ? 'up' : 'down');
        return true;
      case 'Tab':
        ctrl.advance(e.shiftKey ? 'left' : 'right');
        return true;
      case 'F2':
        ctrl.beginEdit(undefined, 'edit');
        return true;
      case 'Delete':
        ctrl.clear('contents');
        return true;
      case 'Backspace': {
        // One cell: start editing it empty, like Excel. Several cells: clear them all,
        // which is what the Mac "delete" key (Backspace) is expected to do.
        const [only, ...rest] = ctrl.sel.ranges;
        const single =
          !!only && !rest.length && only.top === only.bottom && only.left === only.right;
        if (single) ctrl.beginEdit('', 'enter');
        else ctrl.clear('contents');
        return true;
      }
      case 'Escape':
        if (ctrl.painter) ctrl.startPainter();
        ctrl.clearCopy();
        return true;
      case 'PageDown':
      case 'PageUp': {
        const delta = e.key === 'PageDown' ? pageRows : -pageRows;
        const row = Math.max(0, Math.min(MAX_ROWS - 1, ctrl.sel.active.row + delta));
        ctrl.select({ row, col: ctrl.sel.active.col }, { extend: e.shiftKey });
        setScrollTo(vp.scrollX, Math.max(0, vp.scrollY + delta * sheet.rows.defaultSize));
        return true;
      }
      case 'Home':
        if (mod) ctrl.goHome();
        else
          ctrl.select({ row: ctrl.sel.active.row, col: sheet.freeze.cols }, { extend: e.shiftKey });
        return true;
      case 'End':
        if (mod) {
          ctrl.goEnd();
          return true;
        }
        return false;
      case ' ':
        if (mod && !e.shiftKey) {
          ctrl.selectEntireColumn();
          return true;
        }
        if (e.shiftKey && !mod) {
          ctrl.selectEntireRow();
          return true;
        }
        return false;
    }
    return false;
  };

  // ---------- Layout of overlays ----------

  const editorRect = useMemo(() => {
    const a =
      edit && edit.sheetId === sheet.id ? { row: edit.row, col: edit.col } : ctrl.sel.active;
    const m = ctrl.doc.mergeAt(sheet, a.row, a.col);
    return rangeRect(vp, sheet, m ?? { top: a.row, left: a.col, bottom: a.row, right: a.col });
  }, [vp, edit?.row, edit?.col, edit?.sheetId, ctrl.sel.active, ctrl.version]);

  const editStyle =
    edit && edit.sheetId === sheet.id ? ctrl.doc.getStyle(sheet, edit.row, edit.col) : undefined;
  const editorVisible = !!edit && edit.source === 'cell' && edit.sheetId === sheet.id;
  const textW = editorVisible ? Math.max(editorRect.w, measureText(edit.text, editStyle!) + 12) : 1;
  const lines = editorVisible ? edit.text.split('\n').length : 1;
  const lineH = editStyle ? Math.ceil(ptToPx(editStyle.size ?? DEFAULT_SIZE) * 1.25) : 18;
  const editorStyle: React.CSSProperties = editorVisible
    ? {
        left: editorRect.x * zoom,
        top: editorRect.y * zoom,
        minWidth: editorRect.w * zoom,
        width: Math.min(textW, vp.width - editorRect.x) * zoom,
        minHeight: editorRect.h * zoom,
        height: Math.max(editorRect.h, lines * lineH + 4) * zoom,
        font: cssFont(editStyle!, zoom),
        color: editStyle!.color ?? '#000',
        background: editStyle!.fill ?? '#fff',
        textAlign:
          editStyle!.hAlign === 'center' || editStyle!.hAlign === 'right'
            ? editStyle!.hAlign
            : 'left',
      }
    : { left: editorRect.x * zoom, top: editorRect.y * zoom, width: 1, height: 1 };

  const resizeGuide =
    drag?.kind === 'resize'
      ? drag.axis === 'col'
        ? {
            left: (colX(vp, sheet, drag.index) + drag.size) * zoom,
            top: 0,
            width: 1,
            height: size.h,
          }
        : {
            top: (rowY(vp, sheet, drag.index) + drag.size) * zoom,
            left: 0,
            height: 1,
            width: size.w,
          }
      : undefined;

  return (
    <div
      className="ws-grid"
      ref={host}
      onPointerDown={onPointerDown}
      onPointerMove={onPointerMove}
      onPointerUp={onPointerUp}
      onPointerCancel={onPointerUp}
      onDoubleClick={onDoubleClick}
      onWheel={onWheel}
      onContextMenu={(e) => {
        if ((e.target as HTMLElement).closest('.ws-finput') && ctrl.edit) return;
        e.preventDefault();
        const { x, y } = local(e);
        const hit = hitTest(vp, sheet, x, y);
        if (hit.kind === 'cell' && !ctrl.isSelected(hit.row, hit.col))
          ctrl.select({ row: hit.row, col: hit.col });
        if (
          hit.kind === 'colHeader' &&
          !ctrl.sel.ranges.some((r) => isFullCols(r) && hit.col >= r.left && hit.col <= r.right)
        )
          ctrl.selectCols(hit.col, hit.col);
        if (
          hit.kind === 'rowHeader' &&
          !ctrl.sel.ranges.some((r) => isFullRows(r) && hit.row >= r.top && hit.row <= r.bottom)
        )
          ctrl.selectRows(hit.row, hit.row);
        onContextMenu(e.clientX, e.clientY, hit);
      }}
      // A canvas grid has no row elements for role="grid"; as an application it gets the keys.
      role="application"
      aria-roledescription="spreadsheet grid"
      aria-label={`${sheet.name} grid`}
    >
      <div className="ws-grid-scroller" ref={scroller} onScroll={onScroll} aria-hidden="true">
        <div style={{ width: spacerW, height: spacerH }} />
      </div>
      <canvas
        ref={canvas}
        className="ws-grid-canvas"
        style={{ width: size.w - size.sbw, height: size.h - size.sbh }}
      />
      <div className="ws-grid-layer" style={{ right: size.sbw, bottom: size.sbh }}>
        {sheet.charts.map((c) => (
          <ChartBox
            key={c.id}
            chart={drag?.kind === 'chart' && drag.id === c.id ? drag.cur : c}
            ctrl={ctrl}
            vp={vp}
            zoom={zoom}
            onDrag={setDrag}
            drag={drag}
          />
        ))}
        <FormulaInput
          ref={input}
          ctrl={ctrl}
          source="cell"
          ariaLabel="Cell editor"
          className={editorVisible ? 'ws-cell-editor is-editing' : 'ws-cell-editor'}
          style={editorStyle}
          onKey={onKey}
          onIdleInput={(text) => {
            ctrl.beginEdit(text, 'enter');
          }}
        />
        {resizeGuide && <div className="ws-resize-guide" style={resizeGuide} />}
      </div>
      <CopyHandlers ctrl={ctrl} input={input} />
    </div>
  );
}

function range(a: number, b: number): number[] {
  const out: number[] = [];
  for (let i = a; i <= Math.min(b, a + 20000); i++) out.push(i);
  return out;
}

function measureText(text: string, style: { size?: number }): number {
  const ctx = getMeasureCtx();
  if (!ctx) return text.length * 7;
  ctx.font = cssFont(style);
  return Math.max(...text.split('\n').map((l) => ctx.measureText(l).width));
}

/** Native copy/cut/paste on the grid's focus sink (keyboard shortcuts and Edit menu). */
function CopyHandlers({
  ctrl,
  input,
}: {
  ctrl: SheetController;
  input: React.RefObject<FormulaInputHandle | null>;
}) {
  useEffect(() => {
    const el = input.current?.element;
    if (!el) return;
    const onCopy = (e: ClipboardEvent, cut: boolean) => {
      if (ctrl.edit) return;
      const payload = ctrl.copy(cut);
      e.preventDefault();
      if (payload && e.clipboardData) {
        e.clipboardData.setData('text/plain', payload.text);
        e.clipboardData.setData('text/html', payload.html);
      }
    };
    const copy = (e: ClipboardEvent) => onCopy(e, false);
    const cut = (e: ClipboardEvent) => onCopy(e, true);
    const paste = (e: ClipboardEvent) => {
      if (ctrl.edit) return;
      e.preventDefault();
      const text = e.clipboardData?.getData('text/plain') ?? '';
      const html = e.clipboardData?.getData('text/html') ?? '';
      ctrl.paste({ text: text || undefined, html: html || undefined });
    };
    el.addEventListener('copy', copy);
    el.addEventListener('cut', cut);
    el.addEventListener('paste', paste);
    return () => {
      el.removeEventListener('copy', copy);
      el.removeEventListener('cut', cut);
      el.removeEventListener('paste', paste);
    };
  }, [ctrl, input]);
  return null;
}

interface ChartBoxProps {
  chart: ChartModel;
  ctrl: SheetController;
  vp: Viewport;
  zoom: number;
  drag: Drag | undefined;
  onDrag(d: Drag | undefined): void;
}

/** A floating chart: click to select, drag to move, corner handle to resize. */
function ChartBox({ chart, ctrl, vp, zoom, drag, onDrag }: ChartBoxProps) {
  const sheet = ctrl.sheet;
  const selected = ctrl.selectedChart === chart.id;
  const data = useMemo(
    () => chartData(ctrl.doc, sheet, chart.source, chart.type),
    [ctrl.doc.revision, chart.source, chart.type, sheet],
  );
  const left = (vp.headerW + chart.x - (chart.x >= vp.frozenW ? vp.scrollX : 0)) * zoom;
  const top = (vp.headerH + chart.y - (chart.y >= vp.frozenH ? vp.scrollY : 0)) * zoom;

  const start = (e: ReactPointerEvent, mode: 'move' | 'resize') => {
    if (e.button !== 0) return;
    e.stopPropagation();
    e.preventDefault();
    (e.currentTarget as HTMLElement).setPointerCapture?.(e.pointerId);
    if (ctrl.edit) ctrl.commitEdit('none');
    ctrl.selectedChart = chart.id;
    ctrl.emit();
    onDrag({
      kind: 'chart',
      id: chart.id,
      mode,
      sx: e.clientX,
      sy: e.clientY,
      orig: chart,
      cur: chart,
    });
  };
  const move = (e: ReactPointerEvent) => {
    if (drag?.kind !== 'chart' || drag.id !== chart.id) return;
    const dx = (e.clientX - drag.sx) / zoom;
    const dy = (e.clientY - drag.sy) / zoom;
    const o = drag.orig;
    const cur =
      drag.mode === 'move'
        ? { ...o, x: Math.max(0, o.x + dx), y: Math.max(0, o.y + dy) }
        : { ...o, width: Math.max(120, o.width + dx), height: Math.max(90, o.height + dy) };
    onDrag({ ...drag, cur });
  };
  const end = () => {
    if (drag?.kind !== 'chart' || drag.id !== chart.id) return;
    const cur = drag.cur;
    onDrag(undefined);
    if (
      cur.x !== drag.orig.x ||
      cur.y !== drag.orig.y ||
      cur.width !== drag.orig.width ||
      cur.height !== drag.orig.height
    ) {
      ctrl.doc.transact(drag.mode === 'move' ? 'Move Chart' : 'Resize Chart', () =>
        ctrl.doc.setSheetProp(
          sheet,
          'charts',
          sheet.charts.map((c) => (c.id === cur.id ? cur : c)),
        ),
      );
    }
  };
  return (
    <div
      className={`ws-chart${selected ? ' is-selected' : ''}`}
      style={{ left, top, width: chart.width * zoom, height: chart.height * zoom }}
      onPointerDown={(e) => start(e, 'move')}
      onPointerMove={move}
      onPointerUp={end}
      data-chart-id={chart.id}
    >
      <div
        style={{
          transform: `scale(${zoom})`,
          transformOrigin: '0 0',
          width: chart.width,
          height: chart.height,
        }}
      >
        <ChartView
          type={chart.type}
          data={data}
          width={chart.width}
          height={chart.height}
          title={chart.title}
        />
      </div>
      {selected && (
        <div
          className="ws-chart-handle"
          onPointerDown={(e) => start(e, 'resize')}
          onPointerMove={move}
          onPointerUp={end}
          aria-label="Resize chart"
        />
      )}
    </div>
  );
}
