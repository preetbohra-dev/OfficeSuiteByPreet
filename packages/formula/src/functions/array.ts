import { MAX_COLS, MAX_ROWS } from '../address';
import type { Node } from '../ast';
import { compareScalars, toBoolean, toNumber } from '../coerce';
import { parse } from '../parser';
import { Errors, RangeRef, isError, type Matrix, type Scalar, type Value } from '../types';
import { toMatrix, toScalar, type FnContext } from '../values';
import type { FunctionRegistry, LazyContext } from './registry';

/** Largest array the dynamic array functions build, so a typo cannot exhaust memory. */
const MAX_CELLS = 10_000_000;

function num(v: Value | undefined, ctx: FnContext, fallback: number): number | typeof Errors.VALUE {
  if (v === undefined || v === null) return fallback;
  const n = toNumber(toScalar(v, ctx));
  return isError(n) ? Errors.VALUE : Math.trunc(n);
}

function transpose(m: Matrix): Matrix {
  return (m[0] ?? []).map((_, c) => m.map((row) => row[c] ?? null));
}

function rangeOrUndefined(top: number, left: number, bottom: number, right: number, sheet: string) {
  return top < 0 || left < 0 || bottom >= MAX_ROWS || right >= MAX_COLS
    ? undefined
    : new RangeRef(sheet, top, left, bottom, right);
}

/** `R1C1`, `R[-1]C`, `Sheet!R2C3:R4C5`; relative parts count from the formula's cell. */
function r1c1(text: string, ctx: FnContext): RangeRef | undefined {
  const part = String.raw`R(\[-?\d+\]|\d+)?C(\[-?\d+\]|\d+)?`;
  const m = new RegExp(
    String.raw`^(?:(?:'((?:[^']|'')+)'|([^'!]+))!)?${part}(?::${part})?$`,
    'i',
  ).exec(text.trim());
  if (!m) return undefined;
  const at = (p: string | undefined, here: number) =>
    p === undefined ? here : p.startsWith('[') ? here + Number(p.slice(1, -1)) : Number(p) - 1;
  const sheet = m[1]?.replace(/''/g, "'") ?? m[2] ?? ctx.sheet;
  const r1 = at(m[3], ctx.row);
  const c1 = at(m[4], ctx.col);
  const range = text.includes(':');
  const r2 = range ? at(m[5], ctx.row) : r1;
  const c2 = range ? at(m[6], ctx.col) : c1;
  return rangeOrUndefined(
    Math.min(r1, r2),
    Math.min(c1, c2),
    Math.max(r1, r2),
    Math.max(c1, c2),
    sheet,
  );
}

function indirect(args: Node[], ctx: LazyContext): Value {
  const text = toScalar(ctx.evaluate(args[0]!), ctx);
  if (isError(text)) return text;
  let a1: boolean | typeof Errors.VALUE = true;
  if (args[1] && args[1].type !== 'missing') {
    const b = toBoolean(toScalar(ctx.evaluate(args[1]), ctx));
    if (isError(b)) return b;
    a1 = b;
  }
  if (typeof text !== 'string' || !text.trim()) return Errors.REF;
  let ref: Value | undefined;
  if (a1) {
    try {
      const node = parse(text.trim());
      // Only references and names that resolve to one; INDIRECT("1+1") is not a reference.
      if (
        ['ref', 'range', 'name'].includes(node.type) ||
        (node.type === 'binary' && node.op === ':')
      )
        ref = ctx.evaluate(node);
    } catch {
      ref = undefined;
    }
  } else {
    ref = r1c1(text, ctx);
  }
  if (!(ref instanceof RangeRef)) return Errors.REF;
  ctx.onReference?.(ref);
  return ref;
}

function sortRows(m: Matrix, index: number, order: number): Matrix {
  return m
    .map((row, i) => ({ row, i }))
    .sort((a, b) => {
      const x = a.row[index] ?? null;
      const y = b.row[index] ?? null;
      // Blanks sort last either way, as in Excel.
      if (x === null || y === null) return x === y ? a.i - b.i : x === null ? 1 : -1;
      return compareScalars(x, y) * order || a.i - b.i;
    })
    .map((r) => r.row);
}

function uniqueKey(row: Scalar[]): string {
  return row
    .map((v) => (typeof v === 'string' ? 's' + v.toLowerCase() : `${typeof v}${String(v)}`))
    .join('\u0000');
}

/** Reference-building and dynamic array functions. */
export function registerArray(reg: FunctionRegistry): void {
  reg.register('OFFSET', {
    category: 'lookup',
    description: 'Reference moved by a number of rows and columns from a starting reference.',
    signature: 'reference, rows, cols, [height], [width]',
    volatile: true,
    call: (args, ctx) => {
      const base = args[0]!;
      if (isError(base)) return base;
      if (!(base instanceof RangeRef)) return Errors.VALUE;
      const rows = num(args[1], ctx, 0);
      const cols = num(args[2], ctx, 0);
      const height = num(args[3], ctx, base.height);
      const width = num(args[4], ctx, base.width);
      if (isError(rows) || isError(cols) || isError(height) || isError(width)) return Errors.VALUE;
      if (height < 1 || width < 1) return Errors.REF;
      const top = base.top + rows;
      const left = base.left + cols;
      const ref = rangeOrUndefined(top, left, top + height - 1, left + width - 1, base.sheet);
      if (!ref) return Errors.REF;
      ctx.onReference?.(ref);
      return ref;
    },
  });

  reg.register('INDIRECT', {
    category: 'lookup',
    description: 'Reference given by text, such as "B2" or "Sheet2!A1:A10".',
    signature: 'ref_text, [a1]',
    volatile: true,
    lazy: indirect,
  });

  reg.register('ANCHORARRAY', {
    category: 'lookup',
    description: 'The whole array spilled from a cell (written A1#).',
    signature: 'reference',
    call: ([r], ctx) => {
      if (isError(r)) return r;
      if (!(r instanceof RangeRef)) return Errors.VALUE;
      const spill = ctx.source.getSpill?.(r.sheet, r.top, r.left);
      if (!spill) return Errors.REF;
      ctx.onReference?.(spill);
      return spill;
    },
  });

  reg.register('SEQUENCE', {
    category: 'math',
    description: 'Array of sequential numbers.',
    signature: 'rows, [columns], [start], [step]',
    call: (args, ctx) => {
      const rows = num(args[0], ctx, 1);
      const cols = num(args[1], ctx, 1);
      if (isError(rows) || isError(cols)) return Errors.VALUE;
      const start = args[2] == null ? 1 : toNumber(toScalar(args[2], ctx));
      const step = args[3] == null ? 1 : toNumber(toScalar(args[3], ctx));
      if (isError(start)) return start;
      if (isError(step)) return step;
      if (rows < 1 || cols < 1) return Errors.CALC;
      if (rows * cols > MAX_CELLS) return Errors.NUM;
      return Array.from({ length: rows }, (_, r) =>
        Array.from({ length: cols }, (_, c) => start + (r * cols + c) * step),
      );
    },
  });

  reg.register('TRANSPOSE', {
    category: 'lookup',
    description: 'Array with rows and columns swapped.',
    signature: 'array',
    call: ([a], ctx) => (isError(a) ? a : transpose(toMatrix(a!, ctx))),
  });

  reg.register('SORT', {
    category: 'lookup',
    description: 'Array sorted by one of its columns (or rows).',
    signature: 'array, [sort_index], [sort_order], [by_col]',
    call: (args, ctx) => {
      if (isError(args[0])) return args[0];
      const byCol = args[3] == null ? false : toBoolean(toScalar(args[3], ctx));
      if (isError(byCol)) return byCol;
      let m = toMatrix(args[0]!, ctx);
      if (byCol) m = transpose(m);
      const index = num(args[1], ctx, 1);
      const order = num(args[2], ctx, 1);
      if (isError(index) || isError(order)) return Errors.VALUE;
      if (index < 1 || index > (m[0]?.length ?? 0) || (order !== 1 && order !== -1))
        return Errors.VALUE;
      const sorted = sortRows(m, index - 1, order);
      return byCol ? transpose(sorted) : sorted;
    },
  });

  reg.register('FILTER', {
    category: 'lookup',
    description: 'Rows (or columns) of an array where the include array is TRUE.',
    signature: 'array, include, [if_empty]',
    call: (args, ctx) => {
      if (isError(args[0])) return args[0];
      const m = toMatrix(args[0]!, ctx);
      const inc = toMatrix(args[1]!, ctx);
      const height = m.length;
      const width = m[0]?.length ?? 0;
      let byRow: boolean;
      if (inc.length === height && inc[0]?.length === 1) byRow = true;
      else if (inc.length === 1 && inc[0]?.length === width) byRow = false;
      else return Errors.VALUE;
      const flags: boolean[] = [];
      for (const v of inc.flat()) {
        const b = toBoolean(v);
        if (isError(b)) return b;
        flags.push(b);
      }
      const out = byRow
        ? m.filter((_, r) => flags[r])
        : m.map((row) => row.filter((_, c) => flags[c]));
      if (!out.length || !out[0]!.length) return args[2] === undefined ? Errors.CALC : args[2];
      return out;
    },
  });

  reg.register('UNIQUE', {
    category: 'lookup',
    description: 'Distinct rows (or columns) of an array.',
    signature: 'array, [by_col], [exactly_once]',
    call: (args, ctx) => {
      if (isError(args[0])) return args[0];
      const byCol = args[1] == null ? false : toBoolean(toScalar(args[1], ctx));
      const once = args[2] == null ? false : toBoolean(toScalar(args[2], ctx));
      if (isError(byCol)) return byCol;
      if (isError(once)) return once;
      let m = toMatrix(args[0]!, ctx);
      if (byCol) m = transpose(m);
      const counts = new Map<string, number>();
      for (const row of m) counts.set(uniqueKey(row), (counts.get(uniqueKey(row)) ?? 0) + 1);
      const seen = new Set<string>();
      const out = m.filter((row) => {
        const k = uniqueKey(row);
        if (seen.has(k) || (once && counts.get(k)! > 1)) return false;
        seen.add(k);
        return true;
      });
      if (!out.length) return Errors.CALC;
      return byCol ? transpose(out) : out;
    },
  });
}
