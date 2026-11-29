import { Emitter } from '@workdeck/core';
import { isError, jsDateToSerial } from '@workdeck/formula';
import {
  MAX_COLS,
  MAX_ROWS,
  cellRange,
  formatRange,
  inRange,
  intersection,
  isFullCols,
  isFullRows,
  parseRange,
  rangeOf,
  rangeArea,
  type CellPos,
  type CellRange,
} from '../model/address';
import {
  clipFromHtml,
  clipFromText,
  clipToHtml,
  clipToTsv,
  copyRange,
  finishCut,
  pasteClip,
  type ClipData,
  type PasteMode,
} from '../model/clipboard';
import {
  forEachIn,
  translateFormula,
  type ClearMode,
  type SpreadsheetDocument,
} from '../model/document';
import { fillRange } from '../model/fill';
import { canInsertReference, toggleAbsolute } from '../model/formulaText';
import { currentRegion, jumpToEdge, lastCell } from '../model/navigation';
import { adjustDecimals } from '../model/numberFormat';
import type { Sheet } from '../model/sheet';
import { patchStyle, type CellStyle, type StylePatch } from '../model/style';

export interface Selection {
  /** All selected ranges; the last one holds the active cell. */
  ranges: CellRange[];
  active: CellPos;
  /** Corner the last range extends from (Shift+click / Shift+arrows). */
  anchor: CellPos;
}

export interface EditState {
  sheetId: number;
  row: number;
  col: number;
  text: string;
  caret: number;
  /** `enter`: started by typing, arrows commit; `edit`: F2/double-click, arrows move the caret. */
  mode: 'enter' | 'edit';
  /** Span of the reference inserted by pointing, replaced while the user keeps pointing. */
  pointRef?: { start: number; end: number };
  /** Where the user is typing. */
  source: 'cell' | 'bar';
}

export type MoveDir = 'up' | 'down' | 'left' | 'right';

const DELTAS: Record<MoveDir, [number, number]> = {
  up: [-1, 0],
  down: [1, 0],
  left: [0, -1],
  right: [0, 1],
};

export interface SelectionStats {
  count: number;
  numericCount: number;
  sum: number;
  average?: number;
  min?: number;
  max?: number;
}

/**
 * State and actions behind one Sheets window: the active sheet, selection, in-cell editing,
 * clipboard, zoom and the format painter. The React view renders it; commands call it.
 */
export class SheetController {
  doc: SpreadsheetDocument;
  activeSheetId: number;
  sel: Selection = {
    ranges: [cellRange(0, 0)],
    active: { row: 0, col: 0 },
    anchor: { row: 0, col: 0 },
  };
  edit: EditState | undefined;
  zoom = 100;
  clip: ClipData | undefined;
  /** TSV we last put on the system clipboard, to recognise our own copies. */
  clipText: string | undefined;
  painter: { clip: ClipData; sticky: boolean } | undefined;
  selectedChart: string | undefined;
  /** Bumped when the active cell should be scrolled into view. */
  revealSeq = 0;
  /** Last error to show (e.g. a bad formula). */
  message: string | undefined;
  readonly changed = new Emitter<void>();
  version = 0;
  private perSheet = new Map<number, Selection>();
  private disposeDoc: () => void;

  constructor(doc: SpreadsheetDocument) {
    this.doc = doc;
    this.activeSheetId = doc.sheets[0]!.id;
    this.disposeDoc = doc.changed.on(() => this.emit());
  }

  dispose(): void {
    this.disposeDoc();
  }

  emit(): void {
    this.version++;
    this.changed.emit();
  }

  get sheet(): Sheet {
    let s = this.doc.sheetById(this.activeSheetId);
    if (!s) {
      s = this.doc.sheets[0]!;
      this.activeSheetId = s.id;
    }
    return s;
  }

  get activeRange(): CellRange {
    return this.sel.ranges[this.sel.ranges.length - 1]!;
  }

  /** Ranges intersected with what's in use, so whole-column selections stay cheap. */
  get selectionBounds(): CellRange {
    return this.sel.ranges.reduce((a, b) => ({
      top: Math.min(a.top, b.top),
      left: Math.min(a.left, b.left),
      bottom: Math.max(a.bottom, b.bottom),
      right: Math.max(a.right, b.right),
    }));
  }

  // ---------- Sheets ----------

  setSheet(id: number): void {
    if (id === this.activeSheetId) return;
    this.commitEdit('none');
    this.perSheet.set(this.activeSheetId, this.sel);
    this.activeSheetId = id;
    this.sel = this.perSheet.get(id) ?? {
      ranges: [cellRange(0, 0)],
      active: { row: 0, col: 0 },
      anchor: { row: 0, col: 0 },
    };
    this.selectedChart = undefined;
    this.revealSeq++;
    this.emit();
  }

  // ---------- Selection ----------

  private setSel(sel: Selection, reveal = true): void {
    this.sel = sel;
    this.tabReturnCol = undefined;
    this.selectedChart = undefined;
    if (reveal) this.revealSeq++;
    this.emit();
  }

  /** Selects a cell or extends/adds like Shift/Ctrl+click. */
  select(pos: CellPos, opts: { extend?: boolean; add?: boolean } = {}): void {
    const p = this.clampPos(pos);
    if (opts.extend) {
      const range = this.doc.expandToMerges(this.sheet, rangeOf(this.sel.anchor, p));
      this.setSel({ ...this.sel, ranges: [...this.sel.ranges.slice(0, -1), range] }, false);
      return;
    }
    const range = this.doc.expandToMerges(this.sheet, cellRange(p.row, p.col));
    const active = { row: range.top, col: range.left };
    const ranges = opts.add ? [...this.sel.ranges, range] : [range];
    this.setSel({ ranges, active, anchor: active });
  }

  /** Selects a range, keeping the given active cell (top-left by default). */
  selectRange(range: CellRange, active?: CellPos, add = false): void {
    const a = active ?? { row: range.top, col: range.left };
    this.setSel({ ranges: add ? [...this.sel.ranges, range] : [range], active: a, anchor: a });
  }

  /** Extends the last range to a corner (drag selection). */
  extendTo(pos: CellPos): void {
    const p = this.clampPos(pos);
    const range = this.doc.expandToMerges(this.sheet, rangeOf(this.sel.anchor, p));
    this.setSel({ ...this.sel, ranges: [...this.sel.ranges.slice(0, -1), range] }, false);
  }

  private clampPos(p: CellPos): CellPos {
    return {
      row: Math.max(0, Math.min(MAX_ROWS - 1, p.row)),
      col: Math.max(0, Math.min(MAX_COLS - 1, p.col)),
    };
  }

  /** The moving corner of the last range (opposite the anchor). */
  private get focusCorner(): CellPos {
    const r = this.activeRange;
    const a = this.sel.anchor;
    return { row: a.row === r.top ? r.bottom : r.top, col: a.col === r.left ? r.right : r.left };
  }

  /** Arrow keys: move, Shift extends, Ctrl jumps to the data edge. */
  move(dir: MoveDir, opts: { extend?: boolean; jump?: boolean } = {}): void {
    const [dr, dc] = DELTAS[dir];
    const sheet = this.sheet;
    const from = opts.extend ? this.focusCorner : this.sel.active;
    let next: CellPos;
    if (opts.jump) next = jumpToEdge(sheet, from, dr, dc);
    else {
      // Step out of merged areas.
      const m = !opts.extend ? this.doc.mergeAt(sheet, from.row, from.col) : undefined;
      const base = m
        ? {
            row: dr > 0 ? m.bottom : dr < 0 ? m.top : from.row,
            col: dc > 0 ? m.right : dc < 0 ? m.left : from.col,
          }
        : from;
      next = {
        row: dr ? sheet.rows.step(base.row, dr as 1 | -1) : base.row,
        col: dc ? sheet.cols.step(base.col, dc as 1 | -1) : base.col,
      };
    }
    if (opts.extend) {
      this.extendTo(next);
      this.revealCell(next);
    } else this.select(next);
  }

  private revealTarget: CellPos | undefined;

  /** Cell the grid should scroll into view. */
  get revealPos(): CellPos {
    return this.revealTarget ?? this.sel.active;
  }

  revealCell(pos: CellPos): void {
    this.revealTarget = pos;
    this.revealSeq++;
    this.emit();
    this.revealTarget = undefined;
  }

  /** Column Enter returns to after a run of Tab presses (Excel's data-entry row). */
  private tabReturnCol: number | undefined;

  /** Enter/Tab: move within a multi-cell selection, or to the next cell. */
  advance(dir: MoveDir): void {
    const r = this.activeRange;
    if (rangeArea(r) === 1 && this.sel.ranges.length === 1) {
      const back = this.tabReturnCol;
      if (dir === 'right') {
        const start = back ?? this.sel.active.col;
        this.move(dir);
        this.tabReturnCol = start;
        return;
      }
      if (dir === 'down' && back !== undefined) {
        this.select({ row: this.sheet.rows.step(this.sel.active.row, 1), col: back });
        return;
      }
    }
    if (rangeArea(r) > 1 && this.sel.ranges.length === 1) {
      const a = { ...this.sel.active };
      const [dr, dc] = DELTAS[dir];
      if (dc) {
        a.col += dc;
        if (a.col > r.right) {
          a.col = r.left;
          a.row = a.row >= r.bottom ? r.top : a.row + 1;
        } else if (a.col < r.left) {
          a.col = r.right;
          a.row = a.row <= r.top ? r.bottom : a.row - 1;
        }
      } else {
        a.row += dr;
        if (a.row > r.bottom) {
          a.row = r.top;
          a.col = a.col >= r.right ? r.left : a.col + 1;
        } else if (a.row < r.top) {
          a.row = r.bottom;
          a.col = a.col <= r.left ? r.right : a.col - 1;
        }
      }
      this.setSel({ ...this.sel, active: a });
      return;
    }
    this.move(dir);
  }

  /** Ctrl+A: current region first, then the whole sheet. */
  selectAll(): void {
    const region = currentRegion(this.sheet, this.sel.active);
    const r = this.activeRange;
    const isRegion =
      region.top === r.top &&
      region.left === r.left &&
      region.bottom === r.bottom &&
      region.right === r.right;
    if (
      rangeArea(region) > 1 &&
      !isRegion &&
      this.doc.getInput(this.sheet, this.sel.active.row, this.sel.active.col) !== null
    ) {
      this.setSel({ ranges: [region], active: this.sel.active, anchor: this.sel.active }, false);
    } else {
      this.setSel(
        {
          ranges: [{ top: 0, left: 0, bottom: MAX_ROWS - 1, right: MAX_COLS - 1 }],
          active: this.sel.active,
          anchor: this.sel.active,
        },
        false,
      );
    }
  }

  /** Shift+Space / Ctrl+Space and header clicks. */
  selectRows(from: number, to: number, add = false): void {
    const range = {
      top: Math.min(from, to),
      bottom: Math.max(from, to),
      left: 0,
      right: MAX_COLS - 1,
    };
    const active = { row: from, col: add ? 0 : this.sel.active.col };
    const sel = {
      ranges: add ? [...this.sel.ranges, range] : [range],
      active: { row: active.row, col: 0 },
      anchor: { row: from, col: 0 },
    };
    this.setSel(sel, false);
  }

  selectCols(from: number, to: number, add = false): void {
    const range = {
      left: Math.min(from, to),
      right: Math.max(from, to),
      top: 0,
      bottom: MAX_ROWS - 1,
    };
    const sel = {
      ranges: add ? [...this.sel.ranges, range] : [range],
      active: { row: 0, col: from },
      anchor: { row: 0, col: from },
    };
    this.setSel(sel, false);
  }

  selectEntireRow(): void {
    const r = this.activeRange;
    this.setSel(
      {
        ranges: [{ top: r.top, bottom: r.bottom, left: 0, right: MAX_COLS - 1 }],
        active: this.sel.active,
        anchor: this.sel.anchor,
      },
      false,
    );
  }

  selectEntireColumn(): void {
    const r = this.activeRange;
    this.setSel(
      {
        ranges: [{ left: r.left, right: r.right, top: 0, bottom: MAX_ROWS - 1 }],
        active: this.sel.active,
        anchor: this.sel.anchor,
      },
      false,
    );
  }

  /** Ctrl+Home / Ctrl+End. */
  goHome(): void {
    const f = this.sheet.freeze;
    this.select({ row: f.rows, col: f.cols });
  }

  goEnd(): void {
    this.select(lastCell(this.sheet));
  }

  /** Name Box / Go To: an address, a range, a sheet-qualified range or a defined name. */
  goTo(text: string): boolean {
    const t = text.trim();
    if (!t) return false;
    const def = this.doc.names.get(t.toUpperCase());
    const target = parseRange(def ? def.formula : t);
    if (!target) return false;
    if (target.sheet) {
      const s = this.doc.getSheet(target.sheet);
      if (!s) return false;
      this.setSheet(s.id);
    }
    this.selectRange(target.range);
    return true;
  }

  // ---------- Editing ----------

  get isEditing(): boolean {
    return this.edit !== undefined;
  }

  beginEdit(
    initial?: string,
    mode: EditState['mode'] = initial === undefined ? 'edit' : 'enter',
    source: EditState['source'] = 'cell',
  ): void {
    const { row, col } = this.sel.active;
    const text = initial ?? this.doc.getEditText(this.sheet, row, col);
    this.edit = { sheetId: this.sheet.id, row, col, text, caret: text.length, mode, source };
    this.message = undefined;
    this.revealSeq++;
    this.emit();
  }

  setEditText(text: string, caret = text.length, keepPoint = false): void {
    if (!this.edit) return;
    this.edit = { ...this.edit, text, caret, pointRef: keepPoint ? this.edit.pointRef : undefined };
    this.emit();
  }

  /** True when arrow keys or clicks should insert a reference instead of committing. */
  get pointing(): boolean {
    const e = this.edit;
    if (!e || !e.text.startsWith('=')) return false;
    if (e.pointRef && e.caret === e.pointRef.end) return true;
    return canInsertReference(e.text, e.caret);
  }

  /** Inserts (or replaces the last pointed) reference at the caret while editing a formula. */
  insertReference(range: CellRange): void {
    const e = this.edit;
    if (!e) return;
    const sheet = this.sheet;
    let ref = formatRange(range);
    if (sheet.id !== e.sheetId) ref = `${quoteName(sheet.name)}!${ref}`;
    const start = e.pointRef && e.caret === e.pointRef.end ? e.pointRef.start : e.caret;
    const end = e.pointRef && e.caret === e.pointRef.end ? e.pointRef.end : e.caret;
    const text = e.text.slice(0, start) + ref + e.text.slice(end);
    this.edit = {
      ...e,
      text,
      caret: start + ref.length,
      pointRef: { start, end: start + ref.length },
    };
    this.emit();
  }

  /** Arrow keys in point mode: move the pointed reference. */
  pointMove(dir: MoveDir, extend: boolean): void {
    const e = this.edit;
    if (!e) return;
    if (!this.pointRange)
      this.pointRange = { anchor: { row: e.row, col: e.col }, focus: { row: e.row, col: e.col } };
    const [dr, dc] = DELTAS[dir];
    const pr = this.pointRange;
    const focus = { row: Math.max(0, pr.focus.row + dr), col: Math.max(0, pr.focus.col + dc) };
    if (!e.pointRef || e.caret !== e.pointRef.end) {
      pr.anchor = focus;
    } else if (!extend) pr.anchor = focus;
    pr.focus = focus;
    this.insertReference(rangeOf(pr.anchor, pr.focus));
    this.revealCell(focus);
  }

  private pointRange: { anchor: CellPos; focus: CellPos } | undefined;

  /** F4 while editing. */
  toggleAbsoluteRef(): void {
    const e = this.edit;
    if (!e) return;
    const out = toggleAbsolute(e.text, e.caret);
    if (out) this.setEditText(out.text, out.caret);
  }

  cancelEdit(): void {
    if (!this.edit) return;
    const id = this.edit.sheetId;
    this.edit = undefined;
    this.pointRange = undefined;
    if (id !== this.activeSheetId) this.setSheet(id);
    this.emit();
  }

  /**
   * Commits the edit (Enter/Tab/arrows). With `fill`, writes the text into every selected cell
   * (Ctrl+Enter). Returns an error message if the formula is invalid; the edit stays open.
   */
  commitEdit(move: MoveDir | 'none', fill = false): string | undefined {
    const e = this.edit;
    if (!e) {
      if (move !== 'none') this.advance(move);
      return undefined;
    }
    const sheet = this.doc.sheetById(e.sheetId) ?? this.sheet;
    let text = e.text;
    // Close unbalanced parentheses like Excel.
    if (text.startsWith('=')) {
      let depth = 0;
      let inStr = false;
      for (const ch of text) {
        if (ch === '"') inStr = !inStr;
        else if (!inStr && ch === '(') depth++;
        else if (!inStr && ch === ')') depth--;
      }
      if (depth > 0 && !inStr) text += ')'.repeat(depth);
    }
    let error: string | undefined;
    if (fill) {
      this.doc.transact('Typing', () => {
        for (const r of this.sel.ranges) {
          const target = isFullRows(r) || isFullCols(r) ? this.doc.clipToUsed(sheet, r) : r;
          if (!target) continue;
          for (let row = target.top; row <= target.bottom; row++)
            for (let col = target.left; col <= target.right; col++) {
              const t =
                text.startsWith('=') && (row !== e.row || col !== e.col)
                  ? translateFormula(text, row - e.row, col - e.col)
                  : text;
              error ??= this.doc.enterText(sheet, row, col, t);
            }
        }
      });
    } else {
      error = this.doc.enterText(sheet, e.row, e.col, text);
    }
    if (error) {
      this.message = `There's a problem with this formula. ${error}`;
      this.emit();
      return this.message;
    }
    this.edit = undefined;
    this.pointRange = undefined;
    if (sheet.id !== this.activeSheetId) this.setSheet(sheet.id);
    if (move !== 'none') this.advance(move);
    else this.emit();
    return undefined;
  }

  // ---------- Content ----------

  private forSelection(fn: (range: CellRange) => void): void {
    for (const r of this.sel.ranges) fn(r);
  }

  /** Delete key. */
  clear(mode: ClearMode = 'contents'): void {
    if (this.selectedChart) {
      this.deleteChart(this.selectedChart);
      return;
    }
    this.doc.clear(this.sheet, this.sel.ranges, mode);
  }

  deleteChart(id: string): void {
    const sheet = this.sheet;
    this.doc.transact('Delete Chart', () =>
      this.doc.setSheetProp(
        sheet,
        'charts',
        sheet.charts.filter((c) => c.id !== id),
      ),
    );
    this.selectedChart = undefined;
    this.emit();
  }

  /** Effective style of the active cell (drives toggle states). */
  get activeStyle(): CellStyle {
    return this.doc.getStyle(this.sheet, this.sel.active.row, this.sel.active.col);
  }

  applyStyle(patch: StylePatch): void {
    this.doc.applyStyle(this.sheet, this.sel.ranges, patch);
  }

  toggleStyle(key: 'bold' | 'italic' | 'underline' | 'strike' | 'wrap'): void {
    this.applyStyle({ [key]: !this.activeStyle[key] });
  }

  changeFontSize(delta: 1 | -1): void {
    const sizes = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
    const cur = this.activeStyle.size ?? 11;
    const next =
      delta > 0
        ? (sizes.find((s) => s > cur) ?? cur + 10)
        : ([...sizes].reverse().find((s) => s < cur) ?? Math.max(1, cur - 1));
    this.applyStyle({ size: next });
  }

  adjustDecimals(delta: 1 | -1): void {
    const { row, col } = this.sel.active;
    const fmt = adjustDecimals(
      this.activeStyle.numFmt,
      delta,
      this.doc.getValue(this.sheet, row, col),
    );
    this.applyStyle({ numFmt: fmt });
  }

  /** Merge & Center and friends. */
  merge(kind: 'center' | 'across' | 'merge' | 'unmerge'): void {
    const sheet = this.sheet;
    const r = this.activeRange;
    if (kind === 'unmerge') return this.doc.unmerge(sheet, r);
    if (kind === 'center' && this.doc.mergeAt(sheet, r.top, r.left)) {
      const m = this.doc.mergeAt(sheet, r.top, r.left)!;
      if (m.top === r.top && m.left === r.left && m.bottom === r.bottom && m.right === r.right) {
        return this.doc.unmerge(sheet, r);
      }
    }
    this.doc.merge(sheet, r, kind === 'center', kind === 'across');
    this.selectRange(r);
  }

  // ---------- Clipboard ----------

  /** Copies (or cuts) the selection. Returns the system clipboard payloads. */
  copy(cut = false): { text: string; html: string } | undefined {
    if (this.sel.ranges.length > 1) {
      this.message = "This action won't work on multiple selections.";
      this.emit();
      return undefined;
    }
    let range = this.activeRange;
    if (isFullRows(range) || isFullCols(range))
      range = this.doc.clipToUsed(this.sheet, range) ?? cellRange(range.top, range.left);
    const clip = copyRange(this.doc, this.sheet, range);
    clip.cut = cut;
    this.clip = clip;
    const text = clipToTsv(clip);
    this.clipText = text;
    this.emit();
    return { text, html: clipToHtml(clip) };
  }

  /** Range being copied (for the marching-ants border). */
  get copySource(): CellRange | undefined {
    const c = this.clip;
    if (!c?.origin || c.origin.sheetId !== this.activeSheetId) return undefined;
    return {
      top: c.origin.row,
      left: c.origin.col,
      bottom: c.origin.row + c.rows - 1,
      right: c.origin.col + c.cols - 1,
    };
  }

  clearCopy(): void {
    if (!this.clip) return;
    this.clip = undefined;
    this.emit();
  }

  /**
   * Pastes. When the system clipboard holds what we copied, the internal data (formulas,
   * formats) is used; otherwise HTML tables or plain text from other apps.
   */
  paste(system?: { text?: string; html?: string }, mode: PasteMode = 'all'): void {
    let clip: ClipData | undefined;
    const ours =
      this.clip &&
      (!system?.text || normalizeEol(system.text) === normalizeEol(this.clipText ?? ''));
    if (ours) clip = this.clip;
    else if (system?.html)
      clip = clipFromHtml(system.html) ?? (system.text ? clipFromText(system.text) : undefined);
    else if (system?.text) clip = clipFromText(system.text);
    if (!clip) return;
    const sheet = this.sheet;
    const target = this.activeRange;
    const anchor =
      isFullRows(target) || isFullCols(target) ? cellRange(target.top, target.left) : target;
    this.doc.transact('Paste', () => {
      const written = pasteClip(this.doc, sheet, anchor, clip, mode);
      if (clip.cut) {
        finishCut(this.doc, clip, written, sheet);
        this.clip = undefined;
      }
      this.selectRange(written, { row: written.top, col: written.left });
    });
  }

  // ---------- Format painter ----------

  startPainter(sticky = false): void {
    if (this.painter) {
      this.painter = undefined;
      this.emit();
      return;
    }
    const clip = copyRange(this.doc, this.sheet, this.activeRange);
    this.painter = { clip, sticky };
    this.emit();
  }

  /** Applies the painter's formats to the current selection. */
  applyPainter(): void {
    const p = this.painter;
    if (!p) return;
    pasteClip(this.doc, this.sheet, this.activeRange, p.clip, 'formats');
    if (!p.sticky) this.painter = undefined;
    this.emit();
  }

  // ---------- Fill ----------

  /** Fill handle drag: extend the selection's contents into `target`. */
  fillTo(target: CellRange, opts: { series?: boolean } = {}): void {
    const source = this.activeRange;
    fillRange(this.doc, this.sheet, source, target, opts);
    this.selectRange(target, this.sel.active);
  }

  /** Ctrl+D / Ctrl+R and the Fill menu. */
  fill(dir: 'down' | 'right' | 'up' | 'left'): void {
    const r = this.activeRange;
    let source: CellRange;
    if (dir === 'down')
      source =
        r.top === r.bottom ? { ...r, top: r.top - 1, bottom: r.top - 1 } : { ...r, bottom: r.top };
    else if (dir === 'up')
      source =
        r.top === r.bottom ? { ...r, top: r.top + 1, bottom: r.top + 1 } : { ...r, top: r.bottom };
    else if (dir === 'right')
      source =
        r.left === r.right
          ? { ...r, left: r.left - 1, right: r.left - 1 }
          : { ...r, right: r.left };
    else
      source =
        r.left === r.right
          ? { ...r, left: r.left + 1, right: r.left + 1 }
          : { ...r, left: r.right };
    if (source.top < 0 || source.left < 0) return;
    const target = {
      top: Math.min(source.top, r.top),
      left: Math.min(source.left, r.left),
      bottom: Math.max(source.bottom, r.bottom),
      right: Math.max(source.right, r.right),
    };
    // Whole rows/columns would mean a million cells each; stop at the used area instead.
    // shortcut: Excel fills to the sheet's end; needs run-length storage to match it.
    const used = this.doc.usedRange(this.sheet, true);
    if (!used) return;
    if (isFullCols(r))
      target.bottom = Math.max(source.bottom, Math.min(target.bottom, used.bottom));
    if (isFullRows(r)) target.right = Math.max(source.right, Math.min(target.right, used.right));
    fillRange(this.doc, this.sheet, source, target, { series: false });
  }

  // ---------- Formulas ----------

  /** AutoSum: inserts =FN(range) for the numbers above (or left of) the active cell. */
  autoSum(fn = 'SUM'): void {
    const sheet = this.sheet;
    const r = this.activeRange;
    const isNum = (row: number, col: number) =>
      typeof this.doc.getValue(sheet, row, col) === 'number';
    if (rangeArea(r) > 1) {
      // Totals under each column of a selected block.
      const row = r.bottom + 1;
      this.doc.transact('AutoSum', () => {
        for (let col = r.left; col <= r.right; col++) {
          this.doc.enterText(
            sheet,
            row,
            col,
            `=${fn}(${formatRange({ top: r.top, bottom: r.bottom, left: col, right: col })})`,
          );
        }
      });
      return;
    }
    const { row, col } = this.sel.active;
    let range: CellRange | undefined;
    let top = row - 1;
    while (top >= 0 && isNum(top, col)) top--;
    if (top < row - 1) range = { top: top + 1, bottom: row - 1, left: col, right: col };
    else {
      let left = col - 1;
      while (left >= 0 && isNum(row, left)) left--;
      if (left < col - 1) range = { top: row, bottom: row, left: left + 1, right: col - 1 };
    }
    const text = `=${fn}(${range ? formatRange(range) : ''}`;
    this.beginEdit(text, 'edit');
    if (range && this.edit) {
      const start = text.length - formatRange(range).length;
      this.edit = { ...this.edit, pointRef: { start, end: text.length } };
      this.setEditText(text + ')', text.length, true);
    } else if (this.edit) this.setEditText(text + ')', text.length);
  }

  /** Inserts a function call into the active cell (Formulas tab). */
  insertFunction(name: string): void {
    if (this.edit && this.edit.text.startsWith('=')) {
      const e = this.edit;
      const text = e.text.slice(0, e.caret) + name + '(' + e.text.slice(e.caret);
      this.setEditText(text, e.caret + name.length + 1);
      return;
    }
    this.beginEdit(`=${name}()`, 'edit');
    if (this.edit) this.setEditText(this.edit.text, this.edit.text.length - 1);
  }

  /** Ctrl+; and Ctrl+Shift+; */
  insertNow(kind: 'date' | 'time'): void {
    const now = jsDateToSerial(new Date());
    const { row, col } = this.sel.active;
    const sheet = this.sheet;
    const value = kind === 'date' ? Math.floor(now) : now - Math.floor(now);
    this.doc.transact(kind === 'date' ? 'Insert Date' : 'Insert Time', () => {
      this.doc.setInput(sheet, row, col, Number(value.toFixed(10)));
      this.doc.setCellStyle(
        sheet,
        row,
        col,
        patchStyle(sheet.styles.get(row * MAX_COLS + col), {
          numFmt: kind === 'date' ? 'm/d/yyyy' : 'h:mm AM/PM',
        }),
      );
    });
  }

  // ---------- Rows, columns, cells ----------

  insert(kind: 'rows' | 'cols' | 'cellsRight' | 'cellsDown'): void {
    const sheet = this.sheet;
    const r = this.activeRange;
    if (kind === 'rows') this.doc.insertRows(sheet, r.top, r.bottom - r.top + 1);
    else if (kind === 'cols') this.doc.insertColumns(sheet, r.left, r.right - r.left + 1);
    else this.doc.insertCells(sheet, r, kind === 'cellsRight' ? 'right' : 'down');
  }

  remove(kind: 'rows' | 'cols' | 'cellsLeft' | 'cellsUp'): void {
    const sheet = this.sheet;
    const r = this.activeRange;
    if (kind === 'rows') this.doc.deleteRows(sheet, r.top, r.bottom - r.top + 1);
    else if (kind === 'cols') this.doc.deleteColumns(sheet, r.left, r.right - r.left + 1);
    else this.doc.deleteCells(sheet, r, kind === 'cellsLeft' ? 'left' : 'up');
    this.select(this.sel.active);
  }

  /** Hide/unhide rows or columns of the selection. */
  setHidden(axis: 'row' | 'col', hidden: boolean): void {
    const sheet = this.sheet;
    const r = this.activeRange;
    this.doc.transact(hidden ? 'Hide' : 'Unhide', () => {
      const [lo, hi] = axis === 'row' ? [r.top, r.bottom] : [r.left, r.right];
      const a = axis === 'row' ? sheet.rows : sheet.cols;
      const end = Math.min(hi, lo + 100000);
      for (let i = lo; i <= end; i++) {
        if (a.isHidden(i) !== hidden && (hidden || a.isHidden(i)))
          this.doc.setAxisSize(sheet, axis, i, a.customSize(i), hidden);
      }
    });
  }

  /** Sets a size for every row/column in the selection. */
  setSize(axis: 'row' | 'col', px: number | undefined, indices?: number[]): void {
    const sheet = this.sheet;
    const r = this.activeRange;
    const list =
      indices ??
      (axis === 'row'
        ? range(r.top, Math.min(r.bottom, r.top + 5000))
        : range(r.left, Math.min(r.right, r.left + 5000)));
    this.doc.transact(axis === 'row' ? 'Row Height' : 'Column Width', () => {
      for (const i of list) this.doc.setAxisSize(sheet, axis, i, px, false);
    });
  }

  /** Freeze Panes at the active cell, or top row / first column. */
  freeze(kind: 'panes' | 'row' | 'col' | 'none'): void {
    const sheet = this.sheet;
    const f = sheet.freeze;
    let next = { rows: 0, cols: 0 };
    if (kind === 'panes')
      next =
        f.rows || f.cols
          ? { rows: 0, cols: 0 }
          : { rows: this.sel.active.row, cols: this.sel.active.col };
    else if (kind === 'row') next = { rows: 1, cols: 0 };
    else if (kind === 'col') next = { rows: 0, cols: 1 };
    this.doc.transact('Freeze Panes', () => this.doc.setSheetProp(sheet, 'freeze', next));
  }

  // ---------- Status bar ----------

  /** Count/Sum/Average of the selection, like Excel's status bar. */
  stats(): SelectionStats {
    const sheet = this.sheet;
    let count = 0;
    let numericCount = 0;
    let sum = 0;
    let min = Infinity;
    let max = -Infinity;
    const seen = new Set<number>();
    const visit = (row: number, col: number) => {
      const k = row * MAX_COLS + col;
      if (seen.has(k)) return;
      seen.add(k);
      const v = this.doc.getValue(sheet, row, col);
      if (v === null || v === '') return;
      count++;
      if (typeof v === 'number' && !isError(v)) {
        numericCount++;
        sum += v;
        min = Math.min(min, v);
        max = Math.max(max, v);
      }
    };
    const spills = this.doc.engine.getSpills(sheet.name);
    for (const r of this.sel.ranges) {
      forEachIn(sheet.cells, r, visit);
      // Spilled values have no input, so they are not in sheet.cells.
      for (const s of spills) {
        const i = intersection(r, s);
        if (!i) continue;
        for (let row = i.top; row <= i.bottom; row++)
          for (let col = i.left; col <= i.right; col++) visit(row, col);
      }
    }
    return numericCount
      ? { count, numericCount, sum, average: sum / numericCount, min, max }
      : { count, numericCount, sum };
  }

  /** True when the active cell lies in a selected range (for repaint checks). */
  isSelected(row: number, col: number): boolean {
    return this.sel.ranges.some((r) => inRange(r, row, col));
  }

  // ---------- Undo ----------

  undo(): void {
    if (this.edit) return this.cancelEdit();
    this.doc.undoLast();
    this.clampSelection();
  }

  redo(): void {
    this.doc.redoLast();
    this.clampSelection();
  }

  private clampSelection(): void {
    if (!this.doc.sheetById(this.activeSheetId)) this.activeSheetId = this.doc.sheets[0]!.id;
    this.emit();
  }

  setZoom(z: number): void {
    this.zoom = Math.max(10, Math.min(400, Math.round(z)));
    this.emit();
  }

  setMessage(m: string | undefined): void {
    this.message = m;
    this.emit();
  }
}

function range(a: number, b: number): number[] {
  const out: number[] = [];
  for (let i = a; i <= b; i++) out.push(i);
  return out;
}

function normalizeEol(s: string): string {
  return s.replace(/\r\n/g, '\n').replace(/\n$/, '');
}

function quoteName(name: string): string {
  return /^[A-Za-z_][\w.]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name)
    ? name
    : `'${name.replace(/'/g, "''")}'`;
}
