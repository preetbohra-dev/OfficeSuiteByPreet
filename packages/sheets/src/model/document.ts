import { Emitter, UndoManager } from '@workdeck/core';
import {
  formatFormula,
  mapNodes,
  parse,
  shiftReferences,
  translateReferences,
  Workbook,
  type Scalar,
  type StructuralChange,
} from '@workdeck/formula';
import {
  FULL_SHEET,
  MAX_COLS,
  MAX_ROWS,
  cellKey,
  inRange,
  intersection,
  isFullCols,
  isFullRows,
  keyCol,
  keyRow,
  rangeArea,
  rangesIntersect,
  shiftRange,
  type CellRange,
} from './address';
import {
  editTextFor,
  formatValue,
  parseUserInput,
  type CellInput,
  unmarkLiteral,
  type DisplayValue,
} from './numberFormat';
import { recordedStatement } from '../macro/macro';
import { Sheet } from './sheet';
import {
  mergeStyles,
  patchStyle,
  styleEquals,
  type BorderSide,
  type CellStyle,
  type StylePatch,
} from './style';

const EMPTY_STYLE: CellStyle = Object.freeze({}) as CellStyle;

export type CalcMode = 'automatic' | 'manual';
export type ClearMode = 'all' | 'contents' | 'formats';

/** A defined name. */
export interface DefinedName {
  name: string;
  /** Formula text without `=`. */
  formula: string;
}

const isFormula = (v: CellInput | null | undefined): v is string =>
  typeof v === 'string' && v.length > 1 && v.startsWith('=');

/** Rewrites sheet references in a formula after a rename. */
export function renameSheetInFormula(formula: string, from: string, to: string): string {
  const body = formula.startsWith('=') ? formula.slice(1) : formula;
  try {
    const upper = from.toUpperCase();
    const ast = mapNodes(parse(body), (n) =>
      (n.type === 'ref' || n.type === 'range') && n.sheet?.toUpperCase() === upper
        ? { ...n, sheet: to }
        : n,
    );
    return (formula.startsWith('=') ? '=' : '') + formatFormula(ast);
  } catch {
    return formula;
  }
}

/** Moves a formula as if copied `rows` down and `cols` across. */
export function translateFormula(formula: string, rows: number, cols: number): string {
  if (!rows && !cols) return formula;
  try {
    return '=' + formatFormula(translateReferences(parse(formula.slice(1)), rows, cols));
  } catch {
    return formula;
  }
}

/** Validates a formula; returns an error message, or undefined when it parses. */
export function checkFormula(formula: string): string | undefined {
  try {
    parse(formula.slice(1));
    return undefined;
  } catch (e) {
    return e instanceof Error ? e.message : String(e);
  }
}

/** Calls fn for each key of `map` inside `range`, choosing the cheaper iteration. */
export function forEachIn<V>(
  map: Map<number, V>,
  range: CellRange,
  fn: (row: number, col: number, value: V) => void,
): void {
  if (rangeArea(range) <= map.size * 2) {
    for (let row = range.top; row <= range.bottom; row++) {
      for (let col = range.left; col <= range.right; col++) {
        const v = map.get(cellKey(row, col));
        if (v !== undefined) fn(row, col, v);
      }
    }
    return;
  }
  for (const [k, v] of [...map]) {
    const row = keyRow(k);
    const col = keyCol(k);
    if (inRange(range, row, col)) fn(row, col, v);
  }
}

interface Snapshot {
  sheets: Sheet[];
  names: Map<string, DefinedName>;
}

/**
 * A workbook: sheets of contents and formatting, evaluated by the @workdeck/formula engine.
 * Every mutation goes through a recorded setter so it can be undone; `transact` groups
 * them into one undo step and one change notification.
 */
export class SpreadsheetDocument {
  sheets: Sheet[];
  engine: Workbook;
  readonly undo = new UndoManager(1000);
  /** Fires once per change batch. */
  readonly changed = new Emitter<void>();
  readonly names = new Map<string, DefinedName>();
  calcMode: CalcMode = 'automatic';
  /** While the Macro Recorder runs: told each edit as a macro statement. */
  recorder: ((statement: string) => void) | undefined;
  /** Bumped on every change; used by view caches. */
  revision = 0;
  dirty = false;
  private batchDepth = 0;
  private pending = false;
  private idCounter = 0;

  constructor(sheetNames: string[] = ['Sheet1']) {
    this.sheets = sheetNames.map((n) => new Sheet(n));
    this.engine = new Workbook({ sheets: sheetNames });
  }

  nextId(prefix: string): string {
    return `${prefix}${++this.idCounter}`;
  }

  // ---------- Notifications ----------

  private touch(): void {
    this.revision++;
    this.dirty = true;
    if (this.batchDepth > 0) this.pending = true;
    else this.changed.emit();
  }

  /** Runs fn with change notifications batched into one. */
  batch<T>(fn: () => T): T {
    this.batchDepth++;
    try {
      return fn();
    } finally {
      if (--this.batchDepth === 0 && this.pending) {
        this.pending = false;
        this.changed.emit();
      }
    }
  }

  /** Groups recorded changes into one undo step and one notification. */
  transact(label: string, fn: () => void): void {
    this.batch(() => this.undo.transact(label, fn));
  }

  undoLast(): boolean {
    return this.batch(() => this.undo.undo());
  }

  redoLast(): boolean {
    return this.batch(() => this.undo.redo());
  }

  // ---------- Sheets ----------

  sheetById(id: number): Sheet | undefined {
    return this.sheets.find((s) => s.id === id);
  }

  getSheet(name: string): Sheet | undefined {
    const upper = name.toUpperCase();
    return this.sheets.find((s) => s.name.toUpperCase() === upper);
  }

  /** A sheet name not yet used, e.g. `Sheet3`. */
  uniqueSheetName(base = 'Sheet'): string {
    for (let i = this.sheets.length + 1; ; i++) {
      const name = `${base}${i}`;
      if (!this.getSheet(name)) return name;
    }
  }

  /** Returns an error message when the name is not a valid new sheet name. */
  validateSheetName(name: string, except?: Sheet): string | undefined {
    if (!name.trim()) return 'The sheet name cannot be blank.';
    if (name.length > 31) return 'Sheet names can have at most 31 characters.';
    if (/[\\/?*[\]:]/.test(name) || name.startsWith("'") || name.endsWith("'"))
      return 'Sheet names cannot contain \\ / ? * [ ] : or start or end with an apostrophe.';
    const other = this.getSheet(name);
    if (other && other !== except) return 'That name is already taken. Try a different one.';
    return undefined;
  }

  // ---------- Reading ----------

  /** Raw content: a literal or formula text. */
  getInput(sheet: Sheet, row: number, col: number): CellInput | null {
    return sheet.cells.get(cellKey(row, col)) ?? null;
  }

  getValue(sheet: Sheet, row: number, col: number): Scalar {
    const v =
      this.calcMode === 'automatic'
        ? this.engine.getValue(sheet.name, row, col)
        : this.engine.source.getValue(sheet.name, row, col);
    return typeof v === 'string' ? unmarkLiteral(v) : v;
  }

  /** Effective style: sheet default, then column, then row, then cell. */
  getStyle(sheet: Sheet, row: number, col: number): CellStyle {
    const cell = sheet.styles.get(cellKey(row, col));
    const rs = sheet.rowStyles.size ? sheet.rowStyles.get(row) : undefined;
    const cs = sheet.colStyles.size ? sheet.colStyles.get(col) : undefined;
    if (!rs && !cs && !sheet.defaultStyle) return cell ?? EMPTY_STYLE;
    return mergeStyles(sheet.defaultStyle, cs, rs, cell);
  }

  getDisplay(sheet: Sheet, row: number, col: number): DisplayValue {
    return formatValue(this.getValue(sheet, row, col), this.getStyle(sheet, row, col).numFmt);
  }

  /** What the formula bar shows for a cell. */
  getEditText(sheet: Sheet, row: number, col: number): string {
    const input = this.getInput(sheet, row, col);
    return editTextFor(input, this.getStyle(sheet, row, col).numFmt);
  }

  /** No input and no value spilled from an array formula. */
  isBlank(sheet: Sheet, row: number, col: number): boolean {
    return !sheet.cells.has(cellKey(row, col)) && !this.engine.getSpillAnchor(sheet.name, row, col);
  }

  /** Smallest range containing every non-empty cell, or undefined for an empty sheet. */
  usedRange(sheet: Sheet, includeStyles = false): CellRange | undefined {
    let top = Infinity;
    let left = Infinity;
    let bottom = -1;
    let right = -1;
    const visit = (k: number) => {
      const r = keyRow(k);
      const c = keyCol(k);
      if (r < top) top = r;
      if (r > bottom) bottom = r;
      if (c < left) left = c;
      if (c > right) right = c;
    };
    for (const k of sheet.cells.keys()) visit(k);
    if (includeStyles) for (const k of sheet.styles.keys()) visit(k);
    return bottom < 0 ? undefined : { top, left, bottom, right };
  }

  // ---------- Recorded low-level setters ----------

  private engineSet(
    engine: Workbook,
    sheetName: string,
    row: number,
    col: number,
    v: CellInput | null,
  ) {
    try {
      engine.setCell(sheetName, row, col, v);
    } catch {
      engine.setCell(sheetName, row, col, null);
    }
  }

  private rawSetInput(id: number, row: number, col: number, input: CellInput | null): void {
    const sheet = this.sheetById(id);
    if (!sheet) return;
    const k = cellKey(row, col);
    if (input === null || input === '') sheet.cells.delete(k);
    else sheet.cells.set(k, input);
    this.engineSet(this.engine, sheet.name, row, col, input === '' ? null : input);
    this.touch();
  }

  /** Sets raw content (literal or `=formula`). Formula text is normalised by the engine. */
  setInput(sheet: Sheet, row: number, col: number, input: CellInput | null): void {
    const before = this.getInput(sheet, row, col);
    let after = input === '' ? null : input;
    if (isFormula(after)) {
      try {
        after = '=' + formatFormula(parse(after.slice(1)));
      } catch {
        // Keep the text; the engine will evaluate it as blank.
      }
    }
    if (before === after) return;
    const id = sheet.id;
    this.rawSetInput(id, row, col, after);
    this.undo.push({
      label: 'Typing',
      undo: () => this.rawSetInput(id, row, col, before),
      redo: () => this.rawSetInput(id, row, col, after),
    });
  }

  private rawSetStyle(
    id: number,
    where: 'cell' | 'row' | 'col' | 'sheet',
    index: number,
    style: CellStyle | undefined,
  ): void {
    const sheet = this.sheetById(id);
    if (!sheet) return;
    if (where === 'sheet') sheet.defaultStyle = style;
    else {
      const map =
        where === 'cell' ? sheet.styles : where === 'row' ? sheet.rowStyles : sheet.colStyles;
      if (style) map.set(index, style);
      else map.delete(index);
    }
    this.touch();
  }

  private setStyleAt(
    sheet: Sheet,
    where: 'cell' | 'row' | 'col' | 'sheet',
    index: number,
    style: CellStyle | undefined,
  ): void {
    const map =
      where === 'cell' ? sheet.styles : where === 'row' ? sheet.rowStyles : sheet.colStyles;
    const before = where === 'sheet' ? sheet.defaultStyle : map.get(index);
    if (styleEquals(before, style) && !!before === !!style) return;
    const id = sheet.id;
    this.rawSetStyle(id, where, index, style);
    this.undo.push({
      label: 'Format',
      undo: () => this.rawSetStyle(id, where, index, before),
      redo: () => this.rawSetStyle(id, where, index, style),
    });
  }

  setCellStyle(sheet: Sheet, row: number, col: number, style: CellStyle | undefined): void {
    this.setStyleAt(sheet, 'cell', cellKey(row, col), style);
  }

  /** Records a change to any sheet property (merges, freeze, filter, charts...). */
  setSheetProp<K extends keyof Sheet>(sheet: Sheet, key: K, value: Sheet[K]): void {
    const before = sheet[key];
    if (before === value) return;
    const id = sheet.id;
    const apply = (v: Sheet[K]) => {
      const s = this.sheetById(id);
      if (!s) return;
      const prev = s[key];
      s[key] = v;
      if (key === 'filterHidden') this.syncFilterRows(s, prev as Set<number>, v as Set<number>);
      this.touch();
    };
    apply(value);
    this.undo.push({ label: 'Change', undo: () => apply(before), redo: () => apply(value) });
  }

  private syncFilterRows(s: Sheet, before: Set<number>, after: Set<number>): void {
    for (const r of before) if (!after.has(r)) s.rows.setHidden(r, false);
    for (const r of after) s.rows.setHidden(r, true);
  }

  private rawAxis(
    id: number,
    axis: 'row' | 'col',
    i: number,
    size: number | undefined,
    hidden: boolean,
  ): void {
    const s = this.sheetById(id);
    if (!s) return;
    const a = axis === 'row' ? s.rows : s.cols;
    a.setSize(i, size);
    a.setHidden(i, hidden);
    this.touch();
  }

  /** Sets a row height / column width in px (undefined = default) and hidden state. */
  setAxisSize(
    sheet: Sheet,
    axis: 'row' | 'col',
    i: number,
    size: number | undefined,
    hidden?: boolean,
  ): void {
    const a = axis === 'row' ? sheet.rows : sheet.cols;
    const before = { size: a.customSize(i), hidden: a.isHidden(i) };
    const after = { size, hidden: hidden ?? (size === 0 ? true : false) };
    if (after.size === 0) after.size = before.size;
    if (before.size === after.size && before.hidden === after.hidden) return;
    const id = sheet.id;
    this.rawAxis(id, axis, i, after.size, after.hidden);
    this.undo.push({
      label: 'Resize',
      undo: () => this.rawAxis(id, axis, i, before.size, before.hidden),
      redo: () => this.rawAxis(id, axis, i, after.size, after.hidden),
    });
  }

  // ---------- Defined names ----------

  private rawSetName(name: string, def: DefinedName | undefined): void {
    const k = name.toUpperCase();
    if (def) {
      this.names.set(k, def);
      try {
        this.engine.defineName(def.name, def.formula);
      } catch {
        // Invalid names evaluate to #NAME?.
      }
    } else {
      this.names.delete(k);
      this.engine.removeName(name);
    }
    this.touch();
  }

  /** Returns an error message for invalid names or formulas. */
  defineName(name: string, formula: string): string | undefined {
    if (
      !/^[A-Za-z_\\][\w.]*$/.test(name) ||
      /^[A-Za-z]{1,3}\d+$/.test(name) ||
      /^[rc]$/i.test(name)
    )
      return 'The name is not valid.';
    const text = formula.startsWith('=') ? formula.slice(1) : formula;
    try {
      parse(text);
    } catch {
      return 'There is a problem with this formula.';
    }
    const before = this.names.get(name.toUpperCase());
    const after = { name, formula: text };
    this.rawSetName(name, after);
    this.undo.push({
      label: 'Define Name',
      undo: () => this.rawSetName(name, before),
      redo: () => this.rawSetName(name, after),
    });
    return undefined;
  }

  removeName(name: string): void {
    const before = this.names.get(name.toUpperCase());
    if (!before) return;
    this.rawSetName(name, undefined);
    this.undo.push({
      label: 'Delete Name',
      undo: () => this.rawSetName(name, before),
      redo: () => this.rawSetName(name, undefined),
    });
  }

  // ---------- High-level edits ----------

  /**
   * Enters typed text into a cell the way Excel does: numbers, dates, percentages and
   * booleans are converted and may set a number format. Returns an error for bad formulas.
   */
  enterText(sheet: Sheet, row: number, col: number, text: string): string | undefined {
    const style = this.getStyle(sheet, row, col);
    const parsed = parseUserInput(text, style.numFmt);
    if (isFormula(parsed.input)) {
      const err = checkFormula(parsed.input);
      if (err) return err;
    }
    this.recorder?.(recordedStatement.set({ top: row, left: col, bottom: row, right: col }, text));
    this.transact('Typing', () => {
      this.setInput(sheet, row, col, parsed.input);
      if (parsed.impliedFormat && (!style.numFmt || /^general$/i.test(style.numFmt))) {
        this.setCellStyle(
          sheet,
          row,
          col,
          patchStyle(sheet.styles.get(cellKey(row, col)), { numFmt: parsed.impliedFormat }),
        );
      }
    });
    return undefined;
  }

  /** Clears contents and/or formats of ranges. */
  clear(sheet: Sheet, ranges: CellRange[], mode: ClearMode = 'contents'): void {
    // shortcut: the recorder writes clearing formats as clearing contents.
    for (const range of ranges) this.recorder?.(recordedStatement.clear(range));
    this.transact(mode === 'formats' ? 'Clear Formats' : 'Clear', () => {
      for (const range of ranges) {
        if (mode !== 'formats') {
          forEachIn(sheet.cells, range, (row, col) => this.setInput(sheet, row, col, null));
        }
        if (mode !== 'contents') {
          forEachIn(sheet.styles, range, (row, col) =>
            this.setCellStyle(sheet, row, col, undefined),
          );
          if (isFullRows(range) && isFullCols(range)) {
            this.setStyleAt(sheet, 'sheet', 0, undefined);
          }
          if (isFullRows(range)) {
            for (const r of [...sheet.rowStyles.keys()])
              if (r >= range.top && r <= range.bottom) this.setStyleAt(sheet, 'row', r, undefined);
          }
          if (isFullCols(range)) {
            for (const c of [...sheet.colStyles.keys()])
              if (c >= range.left && c <= range.right) this.setStyleAt(sheet, 'col', c, undefined);
          }
          const merges = sheet.merges.filter((m) => !rangesIntersect(m, range));
          if (merges.length !== sheet.merges.length) this.setSheetProp(sheet, 'merges', merges);
        }
      }
    });
  }

  /**
   * Applies a style patch to ranges. Whole rows/columns/sheet store the patch on the
   * row/column/sheet style and update the cells that override it.
   */
  applyStyle(
    sheet: Sheet,
    ranges: CellRange[],
    patch: StylePatch | ((pos: { row: number; col: number }) => StylePatch),
  ): void {
    if (typeof patch === 'object') {
      for (const range of ranges) this.recorder?.(recordedStatement.format(range, patch));
    }
    const patchAt = (row: number, col: number): StylePatch =>
      typeof patch === 'function' ? patch({ row, col }) : patch;
    this.transact('Format Cells', () => {
      for (const range of ranges) {
        const rows = isFullRows(range);
        const cols = isFullCols(range);
        if (rows && cols) {
          this.setStyleAt(sheet, 'sheet', 0, patchStyle(sheet.defaultStyle, patchAt(0, 0)));
          for (const [r, s] of [...sheet.rowStyles])
            this.setStyleAt(sheet, 'row', r, patchStyle(s, patchAt(r, 0)));
          for (const [c, s] of [...sheet.colStyles])
            this.setStyleAt(sheet, 'col', c, patchStyle(s, patchAt(0, c)));
          forEachIn(sheet.styles, range, (row, col, s) =>
            this.setCellStyle(sheet, row, col, patchStyle(s, patchAt(row, col))),
          );
          continue;
        }
        if (cols) {
          for (let c = range.left; c <= range.right; c++) {
            this.setStyleAt(sheet, 'col', c, patchStyle(sheet.colStyles.get(c), patchAt(0, c)));
            for (const r of sheet.rowStyles.keys()) {
              const k = cellKey(r, c);
              this.setCellStyle(sheet, r, c, patchStyle(sheet.styles.get(k), patchAt(r, c)));
            }
          }
          forEachIn(sheet.styles, range, (row, col, s) => {
            if (!sheet.rowStyles.has(row))
              this.setCellStyle(sheet, row, col, patchStyle(s, patchAt(row, col)));
          });
          continue;
        }
        if (rows) {
          for (let r = range.top; r <= range.bottom; r++) {
            this.setStyleAt(sheet, 'row', r, patchStyle(sheet.rowStyles.get(r), patchAt(r, 0)));
          }
          forEachIn(sheet.styles, range, (row, col, s) =>
            this.setCellStyle(sheet, row, col, patchStyle(s, patchAt(row, col))),
          );
          continue;
        }
        for (let row = range.top; row <= range.bottom; row++) {
          for (let col = range.left; col <= range.right; col++) {
            this.setCellStyle(
              sheet,
              row,
              col,
              patchStyle(sheet.styles.get(cellKey(row, col)), patchAt(row, col)),
            );
          }
        }
      }
    });
  }

  /** Border presets from the Home tab. */
  applyBorders(sheet: Sheet, ranges: CellRange[], preset: BorderPreset, color?: string): void {
    const side = (style: BorderSide['style']): BorderSide => (color ? { style, color } : { style });
    this.applyStyle(sheet, ranges, ({ row, col }) => {
      const r = ranges.find((x) => inRange(x, row, col))!;
      const top = row === r.top;
      const bottom = row === r.bottom;
      const left = col === r.left;
      const right = col === r.right;
      const thin = side('thin');
      switch (preset) {
        case 'none':
          return { borderTop: null, borderBottom: null, borderLeft: null, borderRight: null };
        case 'all':
          return { borderTop: thin, borderBottom: thin, borderLeft: thin, borderRight: thin };
        case 'outside':
        case 'thickOutside': {
          const s = preset === 'outside' ? thin : side('medium');
          const p: StylePatch = {};
          if (top) p.borderTop = s;
          if (bottom) p.borderBottom = s;
          if (left) p.borderLeft = s;
          if (right) p.borderRight = s;
          return p;
        }
        case 'top':
          return top ? { borderTop: thin } : {};
        case 'bottom':
          return bottom ? { borderBottom: thin } : {};
        case 'left':
          return left ? { borderLeft: thin } : {};
        case 'right':
          return right ? { borderRight: thin } : {};
        case 'bottomDouble':
          return bottom ? { borderBottom: side('double') } : {};
        case 'bottomThick':
          return bottom ? { borderBottom: side('medium') } : {};
        case 'topBottom':
          return { ...(top ? { borderTop: thin } : {}), ...(bottom ? { borderBottom: thin } : {}) };
      }
    });
  }

  // ---------- Merge ----------

  /** The merged area containing a cell, if any. */
  mergeAt(sheet: Sheet, row: number, col: number): CellRange | undefined {
    for (const m of sheet.merges) if (inRange(m, row, col)) return m;
    return undefined;
  }

  /** Grows a range to include every merge it touches. */
  expandToMerges(sheet: Sheet, range: CellRange): CellRange {
    if (!sheet.merges.length) return range;
    let r = { ...range };
    let changed = true;
    while (changed) {
      changed = false;
      for (const m of sheet.merges) {
        if (rangesIntersect(m, r)) {
          const u = {
            top: Math.min(r.top, m.top),
            left: Math.min(r.left, m.left),
            bottom: Math.max(r.bottom, m.bottom),
            right: Math.max(r.right, m.right),
          };
          if (
            u.top !== r.top ||
            u.left !== r.left ||
            u.bottom !== r.bottom ||
            u.right !== r.right
          ) {
            r = u;
            changed = true;
          }
        }
      }
    }
    return r;
  }

  /** Merges a range, keeping only the top-left value. */
  merge(sheet: Sheet, range: CellRange, center = false, across = false): void {
    if (rangeArea(range) < 2) return;
    this.transact(center ? 'Merge & Center' : 'Merge Cells', () => {
      const parts: CellRange[] = across
        ? Array.from({ length: range.bottom - range.top + 1 }, (_, i) => ({
            ...range,
            top: range.top + i,
            bottom: range.top + i,
          }))
        : [range];
      const keep = sheet.merges.filter((m) => !rangesIntersect(m, range));
      const added = parts.filter((p) => p.left !== p.right || p.top !== p.bottom);
      for (const p of added) {
        forEachIn(sheet.cells, p, (row, col) => {
          if (row !== p.top || col !== p.left) this.setInput(sheet, row, col, null);
        });
      }
      this.setSheetProp(sheet, 'merges', [...keep, ...added]);
      if (center) {
        this.applyStyle(sheet, [range], { hAlign: 'center' });
      }
    });
  }

  unmerge(sheet: Sheet, range: CellRange): void {
    const merges = sheet.merges.filter((m) => !rangesIntersect(m, range));
    if (merges.length === sheet.merges.length) return;
    this.transact('Unmerge Cells', () => this.setSheetProp(sheet, 'merges', merges));
  }

  // ---------- Structural changes ----------

  private snapshot(): Snapshot {
    return {
      sheets: this.sheets.map((s) => s.clone()),
      names: new Map(this.names),
    };
  }

  private restore(snap: Snapshot): void {
    this.sheets = snap.sheets.map((s) => s.clone());
    this.names.clear();
    for (const [k, v] of snap.names) this.names.set(k, v);
    this.rebuildEngine();
    this.touch();
  }

  /** Rebuilds the formula engine from the sheets' contents (after renames, deletes...). */
  rebuildEngine(): void {
    const engine = new Workbook({ sheets: this.sheets.map((s) => s.name) });
    for (const def of this.names.values()) {
      try {
        engine.defineName(def.name, def.formula);
      } catch {
        // ignore
      }
    }
    for (const s of this.sheets) {
      for (const [k, v] of s.cells) this.engineSet(engine, s.name, keyRow(k), keyCol(k), v);
    }
    engine.recalculate();
    this.engine = engine;
  }

  /** Records a change that rewrites much of the workbook as one snapshot-based undo step. */
  structural(label: string, fn: () => void): void {
    const before = this.snapshot();
    this.batch(() => {
      fn();
      this.touch();
    });
    const after = this.snapshot();
    this.undo.push({
      label,
      undo: () => this.batch(() => this.restore(before)),
      redo: () => this.batch(() => this.restore(after)),
    });
  }

  private shiftSheet(sheet: Sheet, change: StructuralChange): void {
    const { axis, at, count } = change;
    const max = axis === 'row' ? MAX_ROWS : MAX_COLS;
    const move = (i: number): number | undefined => {
      if (i < at) return i;
      if (count > 0) return i + count < max ? i + count : undefined;
      if (i < at - count) return undefined;
      return i + count;
    };
    const moveKey = (k: number): number | undefined => {
      const r = keyRow(k);
      const c = keyCol(k);
      if (axis === 'row') {
        const nr = move(r);
        return nr === undefined ? undefined : cellKey(nr, c);
      }
      const nc = move(c);
      return nc === undefined ? undefined : cellKey(r, nc);
    };
    const remap = <V>(map: Map<number, V>, fn: (k: number) => number | undefined) => {
      const entries = [...map];
      map.clear();
      for (const [k, v] of entries) {
        const nk = fn(k);
        if (nk !== undefined) map.set(nk, v);
      }
    };
    remap(sheet.cells, moveKey);
    remap(sheet.styles, moveKey);
    if (axis === 'row') {
      remap(sheet.rowStyles, move);
      sheet.rows.shift(at, count);
      sheet.filterHidden = new Set(
        [...sheet.filterHidden].map(move).filter((x) => x !== undefined),
      );
    } else {
      remap(sheet.colStyles, move);
      sheet.cols.shift(at, count);
    }
    const sr = (r: CellRange) => shiftRange(r, axis, at, count);
    sheet.merges = sheet.merges.map(sr).filter((m): m is CellRange => !!m && rangeArea(m) > 1);
    sheet.condFormats = sheet.condFormats
      .map((rule) => ({ ...rule, ranges: rule.ranges.map(sr).filter((x): x is CellRange => !!x) }))
      .filter((rule) => rule.ranges.length > 0);
    if (sheet.filter) {
      const range = sr(sheet.filter.range);
      if (!range) sheet.filter = undefined;
      else {
        const columns: typeof sheet.filter.columns = {};
        for (const [c, f] of Object.entries(sheet.filter.columns)) {
          const nc = axis === 'col' ? move(Number(c)) : Number(c);
          if (nc !== undefined) columns[nc] = f;
        }
        sheet.filter = { range, columns };
      }
    }
    sheet.charts = sheet.charts.flatMap((ch) => {
      const source = sr(ch.source);
      return source ? [{ ...ch, source }] : [];
    });
  }

  /** Re-reads formula text from the engine after it shifted references. */
  private refreshFormulaText(): void {
    for (const s of this.sheets) {
      for (const [k, v] of s.cells) {
        if (!isFormula(v)) continue;
        const f = this.engine.getFormula(s.name, keyRow(k), keyCol(k));
        if (f) s.cells.set(k, f);
      }
    }
  }

  private restructure(sheet: Sheet, change: StructuralChange, label: string): void {
    this.structural(label, () => {
      if (change.axis === 'row') {
        if (change.count > 0) this.engine.insertRows(sheet.name, change.at, change.count);
        else this.engine.deleteRows(sheet.name, change.at, -change.count);
      } else if (change.count > 0) this.engine.insertColumns(sheet.name, change.at, change.count);
      else this.engine.deleteColumns(sheet.name, change.at, -change.count);
      this.shiftSheet(sheet, change);
      this.refreshFormulaText();
      const home = this.sheets[0]!.name;
      for (const [k, def] of this.names) {
        try {
          const formula = formatFormula(shiftReferences(parse(def.formula), change, home));
          this.names.set(k, { ...def, formula });
        } catch {
          // keep
        }
      }
    });
  }

  insertRows(sheet: Sheet, at: number, count = 1): void {
    this.restructure(sheet, { sheet: sheet.name, axis: 'row', at, count }, 'Insert Rows');
  }

  deleteRows(sheet: Sheet, at: number, count = 1): void {
    this.restructure(sheet, { sheet: sheet.name, axis: 'row', at, count: -count }, 'Delete Rows');
  }

  insertColumns(sheet: Sheet, at: number, count = 1): void {
    this.restructure(sheet, { sheet: sheet.name, axis: 'col', at, count }, 'Insert Columns');
  }

  deleteColumns(sheet: Sheet, at: number, count = 1): void {
    this.restructure(
      sheet,
      { sheet: sheet.name, axis: 'col', at, count: -count },
      'Delete Columns',
    );
  }

  /**
   * Inserts cells in a range, shifting cells right or down (within the rows/columns of the
   * range). Implemented by moving contents; references to moved cells are not adjusted.
   */
  insertCells(sheet: Sheet, range: CellRange, shift: 'right' | 'down'): void {
    this.moveBlock(sheet, range, shift, 1);
  }

  deleteCells(sheet: Sheet, range: CellRange, shift: 'left' | 'up'): void {
    this.moveBlock(sheet, range, shift === 'left' ? 'right' : 'down', -1);
  }

  private moveBlock(sheet: Sheet, range: CellRange, dir: 'right' | 'down', sign: 1 | -1): void {
    const n = dir === 'right' ? range.right - range.left + 1 : range.bottom - range.top + 1;
    this.transact(sign > 0 ? 'Insert Cells' : 'Delete Cells', () => {
      const area: CellRange =
        dir === 'right' ? { ...range, right: MAX_COLS - 1 } : { ...range, bottom: MAX_ROWS - 1 };
      const items: { row: number; col: number; input: CellInput | null; style?: CellStyle }[] = [];
      const seen = new Set<number>();
      const collect = (row: number, col: number) => {
        const k = cellKey(row, col);
        if (seen.has(k)) return;
        seen.add(k);
        items.push({ row, col, input: this.getInput(sheet, row, col), style: sheet.styles.get(k) });
      };
      forEachIn(sheet.cells, area, collect);
      forEachIn(sheet.styles, area, collect);
      for (const it of items) {
        this.setInput(sheet, it.row, it.col, null);
        this.setCellStyle(sheet, it.row, it.col, undefined);
      }
      for (const it of items) {
        const delta = sign * n;
        let { row, col } = it;
        if (sign < 0 && (dir === 'right' ? col <= range.right : row <= range.bottom)) continue;
        if (dir === 'right') col += delta;
        else row += delta;
        if (row >= MAX_ROWS || col >= MAX_COLS) continue;
        const input = isFormula(it.input)
          ? translateFormula(it.input, row - it.row, col - it.col)
          : it.input;
        this.setInput(sheet, row, col, input);
        this.setCellStyle(sheet, row, col, it.style);
      }
    });
  }

  addSheet(name = this.uniqueSheetName(), index = this.sheets.length): Sheet {
    const sheet = new Sheet(name);
    this.structural('Insert Sheet', () => {
      this.sheets.splice(index, 0, sheet);
      this.engine.addSheet(name);
    });
    return this.sheets.find((s) => s.id === sheet.id)!;
  }

  renameSheet(sheet: Sheet, name: string): string | undefined {
    const err = this.validateSheetName(name, sheet);
    if (err) return err;
    if (name === sheet.name) return undefined;
    const old = sheet.name;
    this.structural('Rename Sheet', () => {
      for (const s of this.sheets) {
        for (const [k, v] of s.cells) {
          if (isFormula(v)) s.cells.set(k, renameSheetInFormula(v, old, name));
        }
      }
      for (const [k, def] of this.names) {
        this.names.set(k, { ...def, formula: renameSheetInFormula(def.formula, old, name) });
      }
      sheet.name = name;
      this.rebuildEngine();
    });
    return undefined;
  }

  deleteSheet(sheet: Sheet): boolean {
    if (this.sheets.length <= 1) return false;
    this.structural('Delete Sheet', () => {
      this.sheets = this.sheets.filter((s) => s !== sheet);
      this.rebuildEngine();
    });
    return true;
  }

  moveSheet(from: number, to: number): void {
    if (from === to || !this.sheets[from]) return;
    this.structural('Move Sheet', () => {
      const [s] = this.sheets.splice(from, 1);
      this.sheets.splice(Math.max(0, Math.min(this.sheets.length, to)), 0, s!);
      this.rebuildEngine();
    });
  }

  /** Copies a sheet (Move or Copy → Create a copy). */
  duplicateSheet(sheet: Sheet): Sheet {
    const copy = sheet.clone();
    copy.id = new Sheet('').id;
    copy.name = this.uniqueCopyName(sheet.name);
    this.structural('Copy Sheet', () => {
      this.sheets.splice(this.sheets.indexOf(sheet) + 1, 0, copy);
      this.rebuildEngine();
    });
    return this.sheets.find((s) => s.id === copy.id)!;
  }

  private uniqueCopyName(name: string): string {
    for (let i = 2; ; i++) {
      const candidate = `${name.slice(0, 26)} (${i})`;
      if (!this.getSheet(candidate)) return candidate;
    }
  }

  setTabColor(sheet: Sheet, color: string | undefined): void {
    this.transact('Tab Color', () => this.setSheetProp(sheet, 'tabColor', color));
  }

  // ---------- Calculation ----------

  setCalcMode(mode: CalcMode): void {
    this.calcMode = mode;
    if (mode === 'automatic') this.engine.recalculate();
    this.revision++;
    this.changed.emit();
  }

  /** F9: recalculates dirty formulas (all formulas when `full`). */
  calculate(full = false): void {
    if (full) this.engine.recalculateAll();
    else this.engine.recalculate();
    this.revision++;
    this.changed.emit();
  }

  /** Marks the document saved. */
  markSaved(): void {
    this.dirty = false;
    this.changed.emit();
  }

  /** Intersects ranges with what is in use, to keep whole-column operations cheap. */
  clipToUsed(sheet: Sheet, range: CellRange): CellRange | undefined {
    const used = this.usedRange(sheet, true);
    if (!used) return undefined;
    return intersection(range, { ...FULL_SHEET, bottom: used.bottom, right: used.right });
  }
}

export type BorderPreset =
  | 'none'
  | 'all'
  | 'outside'
  | 'thickOutside'
  | 'top'
  | 'bottom'
  | 'left'
  | 'right'
  | 'bottomDouble'
  | 'bottomThick'
  | 'topBottom';
