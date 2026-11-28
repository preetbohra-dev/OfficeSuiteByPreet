import { toBoolean, toNumber, toText } from '../coerce';
import {
  Errors,
  FormulaError,
  RangeRef,
  isError,
  isMatrix,
  type Scalar,
  type Value,
} from '../types';
import { broadcast, toMatrix, toScalar, type FnContext } from '../values';

/** Wraps a scalar implementation so array/range arguments are applied element-wise. */
export function scalarFn(
  impl: (xs: Scalar[], ctx: FnContext) => Scalar,
): (args: Value[], ctx: FnContext) => Value {
  return (args, ctx) => broadcast(args, ctx, (xs) => impl(xs, ctx));
}

/** Coerces one argument (possibly omitted) to a number, using `fallback` when omitted. */
export function argNumber(v: Scalar | undefined, fallback?: number): number | FormulaError {
  if (v === undefined) return fallback ?? Errors.VALUE;
  return toNumber(v);
}

export function argText(v: Scalar | undefined, fallback = ''): string | FormulaError {
  return v === undefined ? fallback : toText(v);
}

export function argBool(v: Scalar | undefined, fallback: boolean): boolean | FormulaError {
  return v === undefined ? fallback : toBoolean(v);
}

/** Returns the first error among the given values, if any. */
export function firstError(...vs: unknown[]): FormulaError | undefined {
  return vs.find(isError) as FormulaError | undefined;
}

/** True when the value came from a reference or array (aggregates then skip text/booleans). */
export function isAreaValue(v: Value): boolean {
  return v instanceof RangeRef || isMatrix(v);
}

/**
 * Collects numbers the way SUM/AVERAGE/MIN/MAX do: direct arguments are coerced (booleans,
 * numeric text), while references and arrays contribute only their numbers. Errors propagate.
 */
export function collectNumbers(args: Value[], ctx: FnContext): number[] | FormulaError {
  const out: number[] = [];
  for (const a of args) {
    if (isAreaValue(a)) {
      for (const row of toMatrix(a, ctx)) {
        for (const v of row) {
          if (typeof v === 'number') out.push(v);
          else if (isError(v)) return v;
        }
      }
    } else if (a !== null) {
      const n = toNumber(a as Scalar);
      if (isError(n)) return n;
      out.push(n);
    }
  }
  return out;
}

/** Every scalar in the arguments, flattened, with whether it came directly or from an area. */
export function eachValue(
  args: Value[],
  ctx: FnContext,
  fn: (v: Scalar, direct: boolean) => void,
): void {
  for (const a of args) {
    if (isAreaValue(a)) {
      for (const row of toMatrix(a, ctx)) for (const v of row) fn(v, false);
    } else {
      fn(a as Scalar, true);
    }
  }
}

/** Shorthand: first argument as a scalar. */
export function scalarArg(args: Value[], i: number, ctx: FnContext): Scalar | undefined {
  const v = args[i];
  return v === undefined ? undefined : toScalar(v, ctx);
}

/** Rounds away from zero at `digits` decimals, correcting binary float noise first. */
export function roundTo(
  n: number,
  digits: number,
  mode: 'round' | 'up' | 'down' = 'round',
): number {
  const d = Math.trunc(digits);
  const f = 10 ** Math.abs(d);
  const scaled = d >= 0 ? Math.abs(n) * f : Math.abs(n) / f;
  const clean = Number(scaled.toPrecision(15));
  const r =
    mode === 'round' ? Math.round(clean) : mode === 'up' ? Math.ceil(clean) : Math.floor(clean);
  const back = d >= 0 ? r / f : r * f;
  return Math.sign(n) * back || 0;
}
