import { toNumber } from '../coerce';
import { parseCriteria } from '../criteria';
import {
  Errors,
  RangeRef,
  isError,
  type FormulaError,
  type Matrix,
  type Scalar,
  type Value,
} from '../types';
import { toMatrix, toScalar, type FnContext } from '../values';
import { collectNumbers, eachValue } from './helpers';
import type { FunctionRegistry } from './registry';

function withNumbers(fn: (nums: number[]) => Scalar) {
  return (args: Value[], ctx: FnContext): Scalar => {
    const nums = collectNumbers(args, ctx);
    return isError(nums) ? nums : fn(nums);
  };
}

function mean(nums: number[]): number {
  return nums.reduce((s, n) => s + n, 0) / nums.length;
}

function variance(nums: number[], sample: boolean): Scalar {
  const n = nums.length;
  if (n < (sample ? 2 : 1)) return Errors.DIV0;
  const m = mean(nums);
  const ss = nums.reduce((s, x) => s + (x - m) ** 2, 0);
  return ss / (sample ? n - 1 : n);
}

function median(nums: number[]): Scalar {
  if (!nums.length) return Errors.NUM;
  const s = [...nums].sort((a, b) => a - b);
  const mid = s.length >> 1;
  return s.length % 2 ? s[mid]! : (s[mid - 1]! + s[mid]!) / 2;
}

function mode(nums: number[]): Scalar {
  const counts = new Map<number, number>();
  let best: number | undefined;
  let bestCount = 1;
  for (const n of nums) {
    const c = (counts.get(n) ?? 0) + 1;
    counts.set(n, c);
    if (c > bestCount) {
      bestCount = c;
      best = n;
    }
  }
  if (best === undefined) return Errors.NA;
  // Ties go to the value that appears first.
  for (const n of nums) if (counts.get(n) === bestCount) return n;
  return best;
}

/** Resizes a sum/average range to the shape of the criteria range, like Excel does. */
function resizeLike(v: Value, rows: number, cols: number, ctx: FnContext): Matrix {
  if (v instanceof RangeRef) {
    return toMatrix(new RangeRef(v.sheet, v.top, v.left, v.top + rows - 1, v.left + cols - 1), ctx);
  }
  return toMatrix(v, ctx);
}

/**
 * Evaluates criteria pairs and returns, for each cell, whether every criterion matched.
 * Returns #VALUE! when the ranges have different shapes.
 */
function matchMask(pairs: [Value, Value][], ctx: FnContext): boolean[][] | FormulaError {
  let mask: boolean[][] | undefined;
  for (const [range, crit] of pairs) {
    const m = toMatrix(range, ctx);
    const test = parseCriteria(toScalar(crit, ctx));
    if (mask && (mask.length !== m.length || mask[0]!.length !== m[0]!.length)) return Errors.VALUE;
    const prev = mask;
    mask = m.map((row, r) => row.map((v, c) => (prev ? prev[r]![c]! : true) && test(v)));
  }
  return mask ?? Errors.VALUE;
}

function pairsFrom(args: Value[], start: number): [Value, Value][] | FormulaError {
  if ((args.length - start) % 2 !== 0) return Errors.VALUE;
  const pairs: [Value, Value][] = [];
  for (let i = start; i < args.length; i += 2) pairs.push([args[i]!, args[i + 1]!]);
  return pairs;
}

/** Numbers from `values` where `mask` is true; errors in matched cells propagate. */
function maskedNumbers(mask: boolean[][], values: Matrix): number[] | FormulaError {
  const out: number[] = [];
  for (let r = 0; r < mask.length; r++) {
    for (let c = 0; c < mask[r]!.length; c++) {
      if (!mask[r]![c]) continue;
      const v = values[r]?.[c];
      if (typeof v === 'number') out.push(v);
      else if (isError(v)) return v;
    }
  }
  return out;
}

type Reducer = (nums: number[], matched: number) => Scalar;

const sum: Reducer = (nums) => nums.reduce((s, n) => s + n, 0);
const average: Reducer = (nums) => (nums.length ? mean(nums) : Errors.DIV0);
const min: Reducer = (nums) => (nums.length ? Math.min(...nums) : 0);
const max: Reducer = (nums) => (nums.length ? Math.max(...nums) : 0);

/** SUMIF/AVERAGEIF: (range, criteria, [value_range]). */
function singleCriterion(reduce: Reducer) {
  return (args: Value[], ctx: FnContext): Scalar => {
    const [range, crit, target] = args as [Value, Value, Value?];
    const mask = matchMask([[range, crit]], ctx);
    if (isError(mask)) return mask;
    const values =
      target === undefined || target === null
        ? toMatrix(range, ctx)
        : resizeLike(target, mask.length, mask[0]!.length, ctx);
    const nums = maskedNumbers(mask, values);
    return isError(nums) ? nums : reduce(nums, nums.length);
  };
}

/** SUMIFS/AVERAGEIFS/MINIFS/MAXIFS: (value_range, range1, criteria1, ...). */
function multiCriteria(reduce: Reducer) {
  return (args: Value[], ctx: FnContext): Scalar => {
    const pairs = pairsFrom(args, 1);
    if (isError(pairs)) return pairs;
    const mask = matchMask(pairs, ctx);
    if (isError(mask)) return mask;
    const values = toMatrix(args[0]!, ctx);
    if (values.length !== mask.length || values[0]!.length !== mask[0]!.length) return Errors.VALUE;
    const nums = maskedNumbers(mask, values);
    return isError(nums) ? nums : reduce(nums, nums.length);
  };
}

function kth(largest: boolean) {
  return (args: Value[], ctx: FnContext): Scalar => {
    const nums = collectNumbers([args[0]!], ctx);
    if (isError(nums)) return nums;
    const k = toNumber(toScalar(args[1]!, ctx));
    if (isError(k)) return k;
    const i = Math.ceil(k);
    if (i < 1 || i > nums.length) return Errors.NUM;
    const s = [...nums].sort((a, b) => (largest ? b - a : a - b));
    return s[i - 1]!;
  };
}

export function registerStats(reg: FunctionRegistry): void {
  reg.register('AVERAGE', {
    category: 'statistical',
    description: 'Arithmetic mean of the arguments.',
    signature: 'number1, [number2], ...',
    call: withNumbers((n) => (n.length ? mean(n) : Errors.DIV0)),
  });

  reg.register('MIN', {
    category: 'statistical',
    description: 'Smallest number in the arguments.',
    signature: 'number1, [number2], ...',
    call: withNumbers((n) => (n.length ? Math.min(...n) : 0)),
  });

  reg.register('MAX', {
    category: 'statistical',
    description: 'Largest number in the arguments.',
    signature: 'number1, [number2], ...',
    call: withNumbers((n) => (n.length ? Math.max(...n) : 0)),
  });

  reg.register('MEDIAN', {
    category: 'statistical',
    description: 'Median of the numbers.',
    signature: 'number1, [number2], ...',
    call: withNumbers(median),
  });

  reg.register('MODE.SNGL', {
    category: 'statistical',
    description: 'Most frequently occurring number.',
    signature: 'number1, [number2], ...',
    call: withNumbers(mode),
  });
  reg.alias('MODE', 'MODE.SNGL');

  reg.register('STDEV.S', {
    category: 'statistical',
    description: 'Standard deviation of a sample.',
    signature: 'number1, [number2], ...',
    call: withNumbers((n) => {
      const v = variance(n, true);
      return isError(v) ? v : Math.sqrt(v as number);
    }),
  });
  reg.alias('STDEV', 'STDEV.S');

  reg.register('STDEV.P', {
    category: 'statistical',
    description: 'Standard deviation of a whole population.',
    signature: 'number1, [number2], ...',
    call: withNumbers((n) => {
      const v = variance(n, false);
      return isError(v) ? v : Math.sqrt(v as number);
    }),
  });
  reg.alias('STDEVP', 'STDEV.P');

  reg.register('VAR.S', {
    category: 'statistical',
    description: 'Variance of a sample.',
    signature: 'number1, [number2], ...',
    call: withNumbers((n) => variance(n, true)),
  });
  reg.alias('VAR', 'VAR.S');

  reg.register('VAR.P', {
    category: 'statistical',
    description: 'Variance of a whole population.',
    signature: 'number1, [number2], ...',
    call: withNumbers((n) => variance(n, false)),
  });
  reg.alias('VARP', 'VAR.P');

  reg.register('LARGE', {
    category: 'statistical',
    description: 'The k-th largest value.',
    signature: 'array, k',
    call: kth(true),
  });

  reg.register('SMALL', {
    category: 'statistical',
    description: 'The k-th smallest value.',
    signature: 'array, k',
    call: kth(false),
  });

  reg.register('COUNT', {
    category: 'statistical',
    description: 'Counts numbers.',
    signature: 'value1, [value2], ...',
    call: (args, ctx) => {
      let n = 0;
      eachValue(args, ctx, (v, direct) => {
        if (typeof v === 'number') n++;
        else if (direct && v !== null && !isError(v) && !isError(toNumber(v))) n++;
      });
      return n;
    },
  });

  reg.register('COUNTA', {
    category: 'statistical',
    description: 'Counts non-empty values.',
    signature: 'value1, [value2], ...',
    call: (args, ctx) => {
      let n = 0;
      eachValue(args, ctx, (v) => {
        if (v !== null) n++;
      });
      return n;
    },
  });

  reg.register('COUNTBLANK', {
    category: 'statistical',
    description: 'Counts empty cells (including empty text) in a range.',
    signature: 'range',
    call: (args, ctx) => {
      let n = 0;
      for (const row of toMatrix(args[0]!, ctx))
        for (const v of row) if (v === null || v === '') n++;
      return n;
    },
  });

  reg.register('COUNTIF', {
    category: 'statistical',
    description: 'Counts cells that meet a criterion.',
    signature: 'range, criteria',
    call: (args, ctx) => {
      const mask = matchMask([[args[0]!, args[1]!]], ctx);
      return isError(mask) ? mask : mask.flat().filter(Boolean).length;
    },
  });

  reg.register('COUNTIFS', {
    category: 'statistical',
    description: 'Counts cells that meet all criteria.',
    signature: 'criteria_range1, criteria1, [criteria_range2, criteria2], ...',
    call: (args, ctx) => {
      const pairs = pairsFrom(args, 0);
      if (isError(pairs)) return pairs;
      const mask = matchMask(pairs, ctx);
      return isError(mask) ? mask : mask.flat().filter(Boolean).length;
    },
  });

  reg.register('SUMIF', {
    category: 'math',
    description: 'Adds cells that meet a criterion.',
    signature: 'range, criteria, [sum_range]',
    call: singleCriterion(sum),
  });

  reg.register('SUMIFS', {
    category: 'math',
    description: 'Adds cells that meet all criteria.',
    signature: 'sum_range, criteria_range1, criteria1, [criteria_range2, criteria2], ...',
    call: multiCriteria(sum),
  });

  reg.register('AVERAGEIF', {
    category: 'statistical',
    description: 'Average of cells that meet a criterion.',
    signature: 'range, criteria, [average_range]',
    call: singleCriterion(average),
  });

  reg.register('AVERAGEIFS', {
    category: 'statistical',
    description: 'Average of cells that meet all criteria.',
    signature: 'average_range, criteria_range1, criteria1, [criteria_range2, criteria2], ...',
    call: multiCriteria(average),
  });

  reg.register('MINIFS', {
    category: 'statistical',
    description: 'Smallest value among cells that meet all criteria.',
    signature: 'min_range, criteria_range1, criteria1, [criteria_range2, criteria2], ...',
    call: multiCriteria(min),
  });

  reg.register('MAXIFS', {
    category: 'statistical',
    description: 'Largest value among cells that meet all criteria.',
    signature: 'max_range, criteria_range1, criteria1, [criteria_range2, criteria2], ...',
    call: multiCriteria(max),
  });
}
