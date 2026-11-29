import { MAX_COLS, MAX_ROWS, formatAddress, parseAddress } from './address';
import type { Node } from './ast';
import { createContext, evaluate, toCellValue, type EvalContext } from './evaluator';
import { formatFormula } from './format';
import { defaultRegistry, type FunctionRegistry } from './functions';
import { parse } from './parser';
import {
  collectReferences,
  shiftReferences,
  walk,
  type ReferencedArea,
  type StructuralChange,
} from './references';
import { Errors, RangeRef, isMatrix, type CellSource, type Scalar, type Value } from './types';
import { isMulti, toMatrix } from './values';

/** What a cell can be set to. Strings starting with `=` are formulas. */
export type CellInput = number | string | boolean | null;

export interface WorkbookOptions {
  /** Sheets to create up front. Defaults to a single `Sheet1`. */
  sheets?: string[];
  registry?: FunctionRegistry;
  now?: () => Date;
  random?: () => number;
}

export interface RecalcResult {
  /** Number of formulas evaluated. */
  evaluated: number;
  /** Circular references found, each as a list of `Sheet!A1` addresses. */
  cycles: string[][];
}

/** Error shown by cells that are part of a circular reference. */
export const CIRCULAR_ERROR = Errors.REF;

interface SheetData {
  name: string;
  cells: Map<number, Scalar>;
  rows: number;
  cols: number;
}

interface FormulaCell {
  id: string;
  sheetKey: string;
  row: number;
  col: number;
  ast: Node;
  cellDeps: Set<string>;
  areaDeps: ReferencedArea[];
  names: Set<string>;
  volatile: boolean;
  /** References built while evaluating (OFFSET, INDIRECT, A1#), kept as extra precedents. */
  dynamic: ReferencedArea[];
}

/** Where an array formula wants to spill; `blocked` when a non-empty cell is in the way. */
interface Spill extends ReferencedArea {
  sheetKey: string;
  blocked: boolean;
}

interface Loc {
  id: string;
  sheetKey: string;
  row: number;
  col: number;
}

const key = (sheet: string) => sheet.toUpperCase();
const cellKey = (row: number, col: number) => row * MAX_COLS + col;
const cellId = (sheetKey: string, row: number, col: number) =>
  `${sheetKey}\u0000${row}\u0000${col}`;

function overlaps(a: ReferencedArea, b: ReferencedArea): boolean {
  return (
    key(a.sheet) === key(b.sheet) &&
    a.top <= b.bottom &&
    b.top <= a.bottom &&
    a.left <= b.right &&
    b.left <= a.right
  );
}

function contains(a: ReferencedArea, sheetKey: string, row: number, col: number): boolean {
  return (
    key(a.sheet) === sheetKey && row >= a.top && row <= a.bottom && col >= a.left && col <= a.right
  );
}

/**
 * Cells, formulas and defined names with a dependency graph. Changes mark cells dirty;
 * `recalculate` (called automatically by `getValue`) re-evaluates only the formulas that
 * depend on what changed, in dependency order, and reports circular references.
 */
export class Workbook {
  private readonly sheets = new Map<string, SheetData>();
  private readonly formulas = new Map<string, FormulaCell>();
  private readonly cellDependents = new Map<string, Set<string>>();
  private readonly areaFormulas = new Set<string>();
  private readonly nameDependents = new Map<string, Set<string>>();
  private readonly names = new Map<string, string>();
  private readonly changed = new Map<string, Loc>();
  private readonly registry: FunctionRegistry;
  private readonly now: () => Date;
  private readonly random: () => number;
  private circular = new Set<string>();
  /** Array formulas by anchor id, with the area they spill (or would spill) into. */
  private readonly spills = new Map<string, Spill>();
  /** Cells showing a spilled value (not the anchor), mapped to their anchor's id. */
  private readonly spilled = new Map<string, string>();

  /** The read-only view formulas are evaluated against. */
  readonly source: CellSource = {
    getValue: (sheet, row, col) =>
      this.sheets.get(key(sheet))?.cells.get(cellKey(row, col)) ?? null,
    getBounds: (sheet) => {
      const s = this.sheets.get(key(sheet));
      return { rows: s?.rows ?? 0, cols: s?.cols ?? 0 };
    },
    hasSheet: (sheet) => this.sheets.has(key(sheet)),
    getName: (name, sheet) =>
      this.names.get(`${key(sheet)}!${key(name)}`) ?? this.names.get(key(name)),
    getSpill: (sheet, row, col) => {
      const s = this.spills.get(cellId(key(sheet), row, col));
      return s && !s.blocked ? new RangeRef(s.sheet, s.top, s.left, s.bottom, s.right) : undefined;
    },
  };

  constructor(options: WorkbookOptions = {}) {
    this.registry = options.registry ?? defaultRegistry;
    this.now = options.now ?? (() => new Date());
    this.random = options.random ?? Math.random;
    for (const name of options.sheets ?? ['Sheet1']) this.addSheet(name);
  }

  get sheetNames(): string[] {
    return [...this.sheets.values()].map((s) => s.name);
  }

  addSheet(name: string): void {
    if (this.sheets.has(key(name))) throw new Error(`Sheet ${name} already exists`);
    this.sheets.set(key(name), { name, cells: new Map(), rows: 0, cols: 0 });
    // Formulas that pointed at a missing sheet may now resolve.
    for (const f of this.formulas.values()) this.changed.set(f.id, f);
  }

  /** Sets a cell to a literal value, or a formula when the text starts with `=`. */
  setCell(sheet: string, row: number, col: number, input: CellInput): void {
    const ast =
      typeof input === 'string' && input.length > 1 && input.startsWith('=')
        ? parse(input)
        : undefined;
    this.store(sheet, row, col, ast, input);
  }

  /** `setCell` with an address such as `B2` or `Sheet2!B2` (defaults to the first sheet). */
  set(address: string, input: CellInput): void {
    const a = this.address(address);
    this.setCell(a.sheet, a.row, a.col, input);
  }

  /** Current value of a cell, recalculating first if anything is dirty. */
  getValue(sheet: string, row: number, col: number): Scalar {
    if (this.changed.size) this.recalculate();
    return this.source.getValue(sheet, row, col);
  }

  /** `getValue` with an address such as `B2` or `Sheet2!B2`. */
  get(address: string): Scalar {
    const a = this.address(address);
    return this.getValue(a.sheet, a.row, a.col);
  }

  /** Formula text (with `=`) of a cell, or undefined for literal cells. */
  getFormula(sheet: string, row: number, col: number): string | undefined {
    const f = this.formulas.get(cellId(key(sheet), row, col));
    return f ? '=' + formatFormula(f.ast) : undefined;
  }

  /** Defines (or redefines) a workbook name, optionally scoped to one sheet. */
  defineName(name: string, formula: string, scope?: string): void {
    const text = formula.startsWith('=') ? formula.slice(1) : formula;
    parse(text);
    this.names.set(scope ? `${key(scope)}!${key(name)}` : key(name), text);
    this.nameChanged(name);
  }

  removeName(name: string, scope?: string): void {
    this.names.delete(scope ? `${key(scope)}!${key(name)}` : key(name));
    this.nameChanged(name);
  }

  /** Addresses of cells that were part of a circular reference at the last recalculation. */
  get circularCells(): string[] {
    return [...this.circular];
  }

  /** Cells a formula reads directly (single-cell references only), as addresses. */
  getPrecedents(sheet: string, row: number, col: number): string[] {
    const f = this.formulas.get(cellId(key(sheet), row, col));
    if (!f) return [];
    return [...f.cellDeps].map((id) => this.describe(id));
  }

  /** Formulas that read a cell, directly or through a range. */
  getDependents(sheet: string, row: number, col: number): string[] {
    const sk = key(sheet);
    return [...this.dependentsOf({ id: cellId(sk, row, col), sheetKey: sk, row, col })].map((id) =>
      this.describe(id),
    );
  }

  /** Re-evaluates everything, including formulas that are not dirty. */
  recalculateAll(): RecalcResult {
    for (const f of this.formulas.values()) this.changed.set(f.id, f);
    return this.recalculate();
  }

  /** The anchor (formula cell) whose array spills over a cell, as `{ row, col }`. */
  getSpillAnchor(
    sheet: string,
    row: number,
    col: number,
  ): { row: number; col: number } | undefined {
    const anchor = this.spilled.get(cellId(key(sheet), row, col));
    const f = anchor === undefined ? undefined : this.formulas.get(anchor);
    return f && { row: f.row, col: f.col };
  }

  /** Areas that array formulas on a sheet currently spill into, anchors included. */
  getSpills(sheet: string): RangeRef[] {
    const sk = key(sheet);
    return [...this.spills.values()]
      .filter((s) => s.sheetKey === sk && !s.blocked)
      .map((s) => new RangeRef(s.sheet, s.top, s.left, s.bottom, s.right));
  }

  /** Evaluates dirty formulas (and volatile ones) in dependency order. */
  recalculate(): RecalcResult {
    if (!this.changed.size) return { evaluated: 0, cycles: [] };
    for (const f of this.formulas.values()) if (f.volatile) this.changed.set(f.id, f);
    const result = this.pass();
    // Spills that moved and newly found dynamic references leave cells changed; settle them.
    for (let i = 0; this.changed.size && i < 8; i++) {
      const r = this.pass();
      result.evaluated += r.evaluated;
      result.cycles.push(...r.cycles);
    }
    return result;
  }

  private pass(): RecalcResult {
    // Everything downstream of a change is dirty.
    const dirty = new Map<string, FormulaCell>();
    const seen = new Set<string>();
    const queue: Loc[] = [...this.changed.values()];
    this.changed.clear();
    while (queue.length) {
      const loc = queue.pop()!;
      if (seen.has(loc.id)) continue;
      seen.add(loc.id);
      const f = this.formulas.get(loc.id);
      if (f) dirty.set(f.id, f);
      for (const dep of this.dependentsOf(loc)) {
        const df = this.formulas.get(dep);
        if (df && !seen.has(dep)) queue.push(df);
      }
    }

    const order = this.strongComponents(dirty);
    const cycles: string[][] = [];
    let evaluated = 0;
    for (const comp of order) {
      const first = comp[0]!;
      const cyclic = comp.length > 1 || this.precedentsIn(first, dirty).includes(first);
      if (cyclic) {
        cycles.push(comp.map((f) => this.describe(f.id)));
        for (const f of comp) {
          this.circular.add(this.describe(f.id));
          this.place(f, CIRCULAR_ERROR);
        }
        continue;
      }
      this.circular.delete(this.describe(first.id));
      this.place(first, this.evaluateCell(first));
      evaluated++;
    }
    return { evaluated, cycles };
  }

  /** Inserts `count` blank rows before row `at` (0-based), adjusting every formula. */
  insertRows(sheet: string, at: number, count = 1): void {
    this.restructure({ sheet, axis: 'row', at, count });
  }

  deleteRows(sheet: string, at: number, count = 1): void {
    this.restructure({ sheet, axis: 'row', at, count: -count });
  }

  insertColumns(sheet: string, at: number, count = 1): void {
    this.restructure({ sheet, axis: 'col', at, count });
  }

  deleteColumns(sheet: string, at: number, count = 1): void {
    this.restructure({ sheet, axis: 'col', at, count: -count });
  }

  private address(text: string): { sheet: string; row: number; col: number } {
    const a = parseAddress(text);
    if (!a) throw new Error(`Invalid address ${text}`);
    return { sheet: a.sheet ?? this.sheetNames[0]!, row: a.row, col: a.col };
  }

  private describe(id: string): string {
    const [sk, row, col] = id.split('\u0000') as [string, string, string];
    return formatAddress(Number(row), Number(col), this.sheets.get(sk)?.name ?? sk);
  }

  private sheet(name: string): SheetData {
    let s = this.sheets.get(key(name));
    if (!s) {
      this.addSheet(name);
      s = this.sheets.get(key(name))!;
    }
    return s;
  }

  private write(sheetKey: string, row: number, col: number, value: Scalar): void {
    const s = this.sheets.get(sheetKey);
    if (!s) return;
    if (value === null) s.cells.delete(cellKey(row, col));
    else s.cells.set(cellKey(row, col), value);
  }

  private store(
    sheet: string,
    row: number,
    col: number,
    ast: Node | undefined,
    input: CellInput,
  ): void {
    const s = this.sheet(sheet);
    const sk = key(s.name);
    const id = cellId(sk, row, col);
    // Clearing a spilled cell does nothing; typing over one blocks the spill.
    if (this.spilled.has(id) && !ast && (input === null || input === '')) return;
    this.spilled.delete(id);
    this.removeFormula(id);
    s.rows = Math.max(s.rows, row + 1);
    s.cols = Math.max(s.cols, col + 1);
    const loc = { id, sheetKey: sk, row, col };
    if (ast) {
      const f: FormulaCell = {
        ...loc,
        ast,
        cellDeps: new Set(),
        areaDeps: [],
        names: new Set(),
        volatile: false,
        dynamic: [],
      };
      this.formulas.set(id, f);
      this.register(f);
      this.write(sk, row, col, null);
      this.changed.set(id, f);
    } else {
      this.write(sk, row, col, input === '' ? null : input);
      this.changed.set(id, loc);
    }
  }

  private removeFormula(id: string): void {
    const f = this.formulas.get(id);
    if (!f) return;
    for (const [cid] of this.clearSpill(f)) this.changed.set(cid, this.locOf(cid));
    this.spills.delete(id);
    this.unregister(f);
    this.formulas.delete(id);
    this.circular.delete(this.describe(id));
  }

  /** Records a formula's precedents in the dependency index. */
  private register(f: FormulaCell): void {
    const sheetName = this.sheets.get(f.sheetKey)!.name;
    const visitedNames = new Set<string>();
    const addFrom = (ast: Node) => {
      const refs = collectReferences(ast, sheetName);
      for (const a of refs.areas) {
        if (a.top === a.bottom && a.left === a.right) {
          f.cellDeps.add(cellId(key(a.sheet), a.top, a.left));
        } else {
          f.areaDeps.push(a);
        }
      }
      for (const fn of refs.functions) if (this.registry.get(fn)?.volatile) f.volatile = true;
      for (const name of refs.names) {
        const nk = key(name);
        f.names.add(nk);
        if (visitedNames.has(nk)) continue;
        visitedNames.add(nk);
        const text = this.source.getName!(name, sheetName);
        if (text === undefined) continue;
        try {
          addFrom(parse(text));
        } catch {
          // Invalid names evaluate to #NAME?; nothing to depend on.
        }
      }
    };
    addFrom(f.ast);
    for (const a of f.dynamic) {
      if (a.top === a.bottom && a.left === a.right)
        f.cellDeps.add(cellId(key(a.sheet), a.top, a.left));
      else f.areaDeps.push(a);
    }
    for (const id of f.cellDeps) {
      let set = this.cellDependents.get(id);
      if (!set) this.cellDependents.set(id, (set = new Set()));
      set.add(f.id);
    }
    if (f.areaDeps.length) this.areaFormulas.add(f.id);
    for (const nk of f.names) {
      let set = this.nameDependents.get(nk);
      if (!set) this.nameDependents.set(nk, (set = new Set()));
      set.add(f.id);
    }
  }

  private unregister(f: FormulaCell): void {
    for (const id of f.cellDeps) this.cellDependents.get(id)?.delete(f.id);
    this.areaFormulas.delete(f.id);
    for (const nk of f.names) this.nameDependents.get(nk)?.delete(f.id);
    f.cellDeps.clear();
    f.areaDeps = [];
    f.names.clear();
    f.volatile = false;
  }

  private nameChanged(name: string): void {
    const ids = [...(this.nameDependents.get(key(name)) ?? [])];
    for (const id of ids) {
      const f = this.formulas.get(id);
      if (!f) continue;
      this.unregister(f);
      this.register(f);
      this.changed.set(id, f);
    }
  }

  /** Formula ids that read the given cell. */
  private dependentsOf(loc: Loc): Set<string> {
    const out = new Set(this.cellDependents.get(loc.id) ?? []);
    for (const id of this.areaFormulas) {
      const f = this.formulas.get(id)!;
      if (f.areaDeps.some((a) => contains(a, loc.sheetKey, loc.row, loc.col))) out.add(id);
    }
    // An array formula re-spills when a cell in its way is filled or cleared.
    for (const [id, s] of this.spills) {
      if (
        id !== loc.id &&
        this.spilled.get(loc.id) !== id &&
        contains(s, loc.sheetKey, loc.row, loc.col)
      )
        out.add(id);
    }
    return out;
  }

  /** Dirty formulas that `f` reads. */
  private precedentsIn(f: FormulaCell, dirty: Map<string, FormulaCell>): FormulaCell[] {
    const out: FormulaCell[] = [];
    for (const id of f.cellDeps) {
      const d = dirty.get(id) ?? dirty.get(this.spilled.get(id) ?? '');
      if (d) out.push(d);
    }
    // Reading part of a spill depends on its anchor.
    if (f.areaDeps.length) {
      for (const [id, s] of this.spills) {
        const d = dirty.get(id);
        if (d && d !== f && !s.blocked && f.areaDeps.some((a) => overlaps(a, s))) out.push(d);
      }
    }
    if (f.areaDeps.length) {
      for (const d of dirty.values()) {
        if (
          !f.cellDeps.has(d.id) &&
          f.areaDeps.some((a) => contains(a, d.sheetKey, d.row, d.col))
        ) {
          out.push(d);
        }
      }
    }
    return out;
  }

  /**
   * Tarjan's algorithm (iterative). Components come out precedents-first, which is exactly
   * the order they must be evaluated in.
   */
  private strongComponents(dirty: Map<string, FormulaCell>): FormulaCell[][] {
    const index = new Map<string, number>();
    const low = new Map<string, number>();
    const onStack = new Set<string>();
    const stack: FormulaCell[] = [];
    const out: FormulaCell[][] = [];
    let counter = 0;

    for (const root of dirty.values()) {
      if (index.has(root.id)) continue;
      const work: { f: FormulaCell; edges: FormulaCell[]; i: number }[] = [];
      const visit = (f: FormulaCell) => {
        index.set(f.id, counter);
        low.set(f.id, counter);
        counter++;
        stack.push(f);
        onStack.add(f.id);
        work.push({ f, edges: this.precedentsIn(f, dirty), i: 0 });
      };
      visit(root);
      while (work.length) {
        const top = work.at(-1)!;
        if (top.i < top.edges.length) {
          const next = top.edges[top.i++]!;
          if (!index.has(next.id)) visit(next);
          else if (onStack.has(next.id)) {
            low.set(top.f.id, Math.min(low.get(top.f.id)!, index.get(next.id)!));
          }
          continue;
        }
        work.pop();
        const parent = work.at(-1);
        if (parent) low.set(parent.f.id, Math.min(low.get(parent.f.id)!, low.get(top.f.id)!));
        if (low.get(top.f.id) === index.get(top.f.id)) {
          const comp: FormulaCell[] = [];
          let x: FormulaCell;
          do {
            x = stack.pop()!;
            onStack.delete(x.id);
            comp.push(x);
          } while (x !== top.f);
          out.push(comp);
        }
      }
    }
    return out;
  }

  private evaluateCell(f: FormulaCell): Value {
    const dynamic: ReferencedArea[] = [];
    const ctx: EvalContext = createContext(this.source, {
      sheet: this.sheets.get(f.sheetKey)!.name,
      row: f.row,
      col: f.col,
      registry: this.registry,
      now: this.now,
      random: this.random,
      onReference: (r) => dynamic.push(r),
    });
    let v: Value;
    try {
      v = evaluate(f.ast, ctx);
      v = isMulti(v) ? toMatrix(v, ctx) : toCellValue(v, ctx);
    } catch {
      v = Errors.VALUE;
    }
    const sig = (as: ReferencedArea[]) =>
      as.map((a) => `${key(a.sheet)}!${a.top},${a.left},${a.bottom},${a.right}`).join(';');
    if (sig(dynamic) !== sig(f.dynamic)) {
      // New precedents: re-register and evaluate again next pass, now in the right order.
      this.unregister(f);
      f.dynamic = dynamic;
      this.register(f);
      this.changed.set(f.id, f);
    }
    return v;
  }

  private locOf(id: string): Loc {
    const [sheetKey, row, col] = id.split('\u0000') as [string, string, string];
    return { id, sheetKey, row: Number(row), col: Number(col) };
  }

  /** Writes a formula's result: a value at the anchor, or an array spilled from it. */
  private place(f: FormulaCell, v: Value): void {
    const before = this.clearSpill(f);
    const s = this.sheets.get(f.sheetKey)!;
    if (!isMatrix(v)) {
      this.spills.delete(f.id);
      this.write(f.sheetKey, f.row, f.col, v as Scalar);
    } else {
      const spill: Spill = {
        sheet: s.name,
        sheetKey: f.sheetKey,
        top: f.row,
        left: f.col,
        bottom: f.row + v.length - 1,
        right: f.col + (v[0]?.length ?? 1) - 1,
        blocked: false,
      };
      spill.blocked =
        spill.bottom >= MAX_ROWS || spill.right >= MAX_COLS || this.inTheWay(spill, f.id);
      this.spills.set(f.id, spill);
      if (spill.blocked) {
        this.write(f.sheetKey, f.row, f.col, Errors.SPILL);
      } else {
        v.forEach((row, r) =>
          row.forEach((x, c) => {
            const id = cellId(f.sheetKey, f.row + r, f.col + c);
            if (id !== f.id) this.spilled.set(id, f.id);
            this.write(f.sheetKey, f.row + r, f.col + c, x ?? 0);
          }),
        );
        s.rows = Math.max(s.rows, spill.bottom + 1);
        s.cols = Math.max(s.cols, spill.right + 1);
      }
    }
    // Cells whose spilled value changed must recalculate their own dependents.
    const ids = new Set(before.keys());
    const after = this.spills.get(f.id);
    if (after && !after.blocked) {
      for (let r = after.top; r <= after.bottom; r++)
        for (let c = after.left; c <= after.right; c++) ids.add(cellId(f.sheetKey, r, c));
    }
    ids.delete(f.id);
    for (const id of ids) {
      const loc = this.locOf(id);
      if ((before.get(id) ?? null) !== (s.cells.get(cellKey(loc.row, loc.col)) ?? null))
        this.changed.set(id, loc);
    }
  }

  /** True when a cell of the spill area (other than the anchor) holds anything. */
  private inTheWay(s: Spill, anchor: string): boolean {
    const cells = this.sheets.get(s.sheetKey)!.cells;
    for (let r = s.top; r <= s.bottom; r++) {
      for (let c = s.left; c <= s.right; c++) {
        const id = cellId(s.sheetKey, r, c);
        if (id !== anchor && (cells.has(cellKey(r, c)) || this.formulas.has(id))) return true;
      }
    }
    return false;
  }

  /** Removes the values a formula spilled, returning them by cell id. */
  private clearSpill(f: FormulaCell): Map<string, Scalar> {
    const out = new Map<string, Scalar>();
    const s = this.spills.get(f.id);
    if (!s || s.blocked) return out;
    const cells = this.sheets.get(f.sheetKey)?.cells;
    for (let r = s.top; r <= s.bottom; r++) {
      for (let c = s.left; c <= s.right; c++) {
        const id = cellId(f.sheetKey, r, c);
        if (this.spilled.get(id) !== f.id) continue;
        this.spilled.delete(id);
        out.set(id, cells?.get(cellKey(r, c)) ?? null);
        cells?.delete(cellKey(r, c));
      }
    }
    return out;
  }

  private restructure(change: StructuralChange): void {
    const target = key(change.sheet);
    if (!this.sheets.has(target)) throw new Error(`Unknown sheet ${change.sheet}`);
    const { axis, at, count } = change;
    const move = (row: number, col: number): [number, number] | undefined => {
      const p = axis === 'row' ? row : col;
      let np = p;
      if (count > 0 && p >= at) np = p + count;
      if (count < 0) {
        if (p >= at && p < at - count) return undefined;
        if (p >= at - count) np = p + count;
      }
      return axis === 'row' ? [np, col] : [row, np];
    };

    // Snapshot every cell, then rebuild with moved positions and shifted formulas.
    const snapshot: { sheet: string; row: number; col: number; ast?: Node; value: Scalar }[] = [];
    for (const [sk, s] of this.sheets) {
      for (const [k, value] of s.cells) {
        const row = Math.floor(k / MAX_COLS);
        const col = k % MAX_COLS;
        const id = cellId(sk, row, col);
        if (!this.formulas.has(id) && !this.spilled.has(id))
          snapshot.push({ sheet: s.name, row, col, value });
      }
    }
    for (const f of this.formulas.values()) {
      const s = this.sheets.get(f.sheetKey)!;
      snapshot.push({ sheet: s.name, row: f.row, col: f.col, ast: f.ast, value: null });
    }
    for (const [nk, text] of this.names) {
      const scope = nk.includes('!') ? nk.slice(0, nk.indexOf('!')) : undefined;
      const home = scope ? (this.sheets.get(scope)?.name ?? scope) : this.sheetNames[0]!;
      this.names.set(nk, formatFormula(shiftReferences(parse(text), change, home)));
    }

    for (const f of [...this.formulas.values()]) this.removeFormula(f.id);
    for (const s of this.sheets.values()) {
      s.cells.clear();
      s.rows = 0;
      s.cols = 0;
    }
    this.changed.clear();
    for (const c of snapshot) {
      let { row, col } = c;
      if (key(c.sheet) === target) {
        const m = move(row, col);
        if (!m) continue;
        [row, col] = m;
      }
      const ast = c.ast ? shiftReferences(c.ast, change, c.sheet) : undefined;
      this.store(c.sheet, row, col, ast, c.value as CellInput);
    }
  }
}

/** True when a formula contains a call to a volatile function. */
export function isVolatile(ast: Node, registry: FunctionRegistry = defaultRegistry): boolean {
  let v = false;
  walk(ast, (n) => {
    if (n.type === 'call' && registry.get(n.name)?.volatile) v = true;
  });
  return v;
}
