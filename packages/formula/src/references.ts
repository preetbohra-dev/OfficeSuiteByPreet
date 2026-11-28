import { MAX_COLS, MAX_ROWS } from './address';
import type { Node, NodeOf, RefPart } from './ast';

/** Rows or columns inserted (`count > 0`) or deleted (`count < 0`) at `at` on `sheet`. */
export interface StructuralChange {
  sheet: string;
  axis: 'row' | 'col';
  at: number;
  count: number;
}

const REF_ERROR: Node = { type: 'error', code: '#REF!' };

/** Rebuilds a tree bottom-up, replacing nodes with whatever `fn` returns. */
export function mapNodes(node: Node, fn: (n: Node) => Node): Node {
  switch (node.type) {
    case 'call':
      return fn({ ...node, args: node.args.map((a) => mapNodes(a, fn)) });
    case 'unary':
    case 'percent':
      return fn({ ...node, operand: mapNodes(node.operand, fn) });
    case 'binary':
      return fn({ ...node, left: mapNodes(node.left, fn), right: mapNodes(node.right, fn) });
    case 'paren':
      return fn({ ...node, expr: mapNodes(node.expr, fn) });
    case 'array':
      return fn({ ...node, rows: node.rows.map((r) => r.map((c) => mapNodes(c, fn))) });
    default:
      return fn(node);
  }
}

/** Visits every node in a tree. */
export function walk(node: Node, fn: (n: Node) => void): void {
  mapNodes(node, (n) => {
    fn(n);
    return n;
  });
}

function sameSheet(a: string | undefined, b: string): boolean {
  return a !== undefined && a.toUpperCase() === b.toUpperCase();
}

function shiftIndex(p: RefPart, at: number, count: number): RefPart | undefined {
  if (count > 0) return p.index >= at ? { ...p, index: p.index + count } : p;
  const n = -count;
  if (p.index < at) return p;
  if (p.index >= at + n) return { ...p, index: p.index - n };
  return undefined;
}

function shiftPair(
  pair: [RefPart, RefPart],
  at: number,
  count: number,
): [RefPart, RefPart] | undefined {
  const [s, e] = pair;
  if (count > 0) {
    return [
      s.index >= at ? { ...s, index: s.index + count } : s,
      e.index >= at ? { ...e, index: e.index + count } : e,
    ];
  }
  const n = -count;
  const ns = s.index < at ? s.index : s.index >= at + n ? s.index - n : at;
  const ne = e.index < at ? e.index : e.index >= at + n ? e.index - n : at - 1;
  if (ne < ns) return undefined;
  return [
    { ...s, index: ns },
    { ...e, index: ne },
  ];
}

/**
 * Adjusts references after rows/columns are inserted or deleted, the way Excel does:
 * references past the change move, ranges grow or shrink, and references to deleted cells
 * become #REF!. `formulaSheet` is the sheet the formula lives on.
 */
export function shiftReferences(node: Node, change: StructuralChange, formulaSheet: string): Node {
  const { axis, at, count } = change;
  if (count === 0) return node;
  return mapNodes(node, (n) => {
    if (n.type !== 'ref' && n.type !== 'range') return n;
    if (!sameSheet(n.sheet ?? formulaSheet, change.sheet)) return n;
    if (n.type === 'ref') {
      const key = axis === 'row' ? 'row' : 'col';
      const p = shiftIndex(n[key], at, count);
      return p ? { ...n, [key]: p } : REF_ERROR;
    }
    const key = axis === 'row' ? 'rows' : 'cols';
    const pair = n[key];
    if (!pair) return n;
    const shifted = shiftPair(pair, at, count);
    return shifted ? { ...n, [key]: shifted } : REF_ERROR;
  });
}

function movePart(p: RefPart, delta: number, max: number): RefPart | undefined {
  if (p.abs || delta === 0) return p;
  const index = p.index + delta;
  return index >= 0 && index < max ? { ...p, index } : undefined;
}

/**
 * Re-targets relative references for a formula copied `rows` down and `cols` across
 * (fill/copy-paste). Absolute (`$`) parts stay put; references pushed off the grid become #REF!.
 */
export function translateReferences(node: Node, rows: number, cols: number): Node {
  return mapNodes(node, (n) => {
    if (n.type === 'ref') {
      const row = movePart(n.row, rows, MAX_ROWS);
      const col = movePart(n.col, cols, MAX_COLS);
      return row && col ? { ...n, row, col } : REF_ERROR;
    }
    if (n.type === 'range') {
      const out: NodeOf<'range'> = { ...n };
      if (n.rows) {
        const a = movePart(n.rows[0], rows, MAX_ROWS);
        const b = movePart(n.rows[1], rows, MAX_ROWS);
        if (!a || !b) return REF_ERROR;
        out.rows = [a, b];
      }
      if (n.cols) {
        const a = movePart(n.cols[0], cols, MAX_COLS);
        const b = movePart(n.cols[1], cols, MAX_COLS);
        if (!a || !b) return REF_ERROR;
        out.cols = [a, b];
      }
      return out;
    }
    return n;
  });
}

/** A reference found in a formula, resolved to a sheet. Bounds are 0-based and inclusive. */
export interface ReferencedArea {
  sheet: string;
  top: number;
  left: number;
  bottom: number;
  right: number;
}

/** Static references and defined names used by a formula. */
export function collectReferences(
  node: Node,
  formulaSheet: string,
): { areas: ReferencedArea[]; names: string[]; functions: string[] } {
  const areas: ReferencedArea[] = [];
  const names: string[] = [];
  const functions: string[] = [];
  walk(node, (n) => {
    if (n.type === 'ref') {
      const sheet = n.sheet ?? formulaSheet;
      areas.push({
        sheet,
        top: n.row.index,
        left: n.col.index,
        bottom: n.row.index,
        right: n.col.index,
      });
    } else if (n.type === 'range') {
      areas.push({
        sheet: n.sheet ?? formulaSheet,
        top: n.rows?.[0].index ?? 0,
        bottom: n.rows?.[1].index ?? MAX_ROWS - 1,
        left: n.cols?.[0].index ?? 0,
        right: n.cols?.[1].index ?? MAX_COLS - 1,
      });
    } else if (n.type === 'name') {
      names.push(n.name);
    } else if (n.type === 'call') {
      functions.push(n.name);
    }
  });
  return { areas, names, functions };
}
