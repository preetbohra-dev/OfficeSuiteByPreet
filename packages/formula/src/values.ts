import {
  Errors,
  RangeRef,
  isMatrix,
  type CellSource,
  type Matrix,
  type Scalar,
  type Value,
} from './types';

/** What a function implementation can see about where it is being evaluated. */
export interface FnContext {
  source: CellSource;
  /** Sheet, row and column (0-based) of the formula being evaluated. */
  sheet: string;
  row: number;
  col: number;
  now(): Date;
  random(): number;
  /** Told about references built at run time (OFFSET, INDIRECT, A1#) so they become dependencies. */
  onReference?(ref: RangeRef): void;
}

/** Reads a range's values, clipping whole rows/columns to the sheet's used area. */
export function readRange(ctx: FnContext, ref: RangeRef): Matrix {
  const { source } = ctx;
  if (source.hasSheet && !source.hasSheet(ref.sheet)) return [[Errors.REF]];
  let { bottom, right } = ref;
  const bounds = source.getBounds?.(ref.sheet);
  if (bounds) {
    bottom = Math.max(ref.top, Math.min(bottom, bounds.rows - 1));
    right = Math.max(ref.left, Math.min(right, bounds.cols - 1));
  }
  const clipped =
    bottom === ref.bottom && right === ref.right
      ? ref
      : new RangeRef(ref.sheet, ref.top, ref.left, bottom, right);
  if (source.getRange) return source.getRange(clipped);
  const out: Matrix = [];
  for (let r = clipped.top; r <= clipped.bottom; r++) {
    const row: Scalar[] = [];
    for (let c = clipped.left; c <= clipped.right; c++) row.push(source.getValue(ref.sheet, r, c));
    out.push(row);
  }
  return out;
}

/** Any value as a 2D matrix. */
export function toMatrix(v: Value, ctx: FnContext): Matrix {
  if (v instanceof RangeRef) return readRange(ctx, v);
  if (isMatrix(v)) return v;
  return [[v]];
}

/** Any value as one scalar: single cells are read, larger areas give their top-left. */
export function toScalar(v: Value, ctx: FnContext): Scalar {
  if (v instanceof RangeRef) {
    if (ctx.source.hasSheet && !ctx.source.hasSheet(v.sheet)) return Errors.REF;
    return ctx.source.getValue(v.sheet, v.top, v.left);
  }
  if (isMatrix(v)) return v[0]?.[0] ?? null;
  return v;
}

/** True for ranges and arrays with more than one cell. */
export function isMulti(v: Value | undefined): v is Matrix | RangeRef {
  if (v instanceof RangeRef) return !v.isCell;
  if (isMatrix(v)) return v.length > 1 || (v[0]?.length ?? 0) > 1;
  return false;
}

/** Flattens values in row-major order. */
export function flatten(m: Matrix): Scalar[] {
  return m.flat();
}

/**
 * Applies a scalar function element-wise. Single rows/columns broadcast across the other
 * operands; positions outside a smaller operand give #N/A, as in Excel.
 */
export function broadcast(args: Value[], ctx: FnContext, fn: (xs: Scalar[]) => Scalar): Value {
  if (!args.some(isMulti)) return fn(args.map((a) => toScalar(a, ctx)));
  const mats = args.map((a) => toMatrix(a, ctx));
  const rows = Math.max(...mats.map((m) => m.length));
  const cols = Math.max(...mats.map((m) => m[0]?.length ?? 0));
  const out: Matrix = [];
  for (let r = 0; r < rows; r++) {
    const row: Scalar[] = [];
    for (let c = 0; c < cols; c++) {
      const xs = mats.map((m) => {
        const rr = m.length === 1 ? 0 : r;
        const cc = (m[0]?.length ?? 0) === 1 ? 0 : c;
        const v = m[rr]?.[cc];
        return v === undefined ? Errors.NA : v;
      });
      row.push(fn(xs));
    }
    out.push(row);
  }
  return out;
}
