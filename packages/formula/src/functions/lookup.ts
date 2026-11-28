import { compareScalars, toBoolean, toNumber } from '../coerce';
import { wildcardRegExp } from '../criteria';
import {
  Errors,
  RangeRef,
  isError,
  isMatrix,
  type Matrix,
  type Scalar,
  type Value,
} from '../types';
import { toMatrix, type FnContext } from '../values';
import { scalarArg } from './helpers';
import type { FunctionRegistry } from './registry';

function typeOf(v: Scalar): string {
  return v === null ? 'blank' : typeof v;
}

function sameType(a: Scalar, b: Scalar): boolean {
  return typeOf(a) === typeOf(b);
}

/** Exact-match predicate, with optional wildcard support for text lookups. */
function exactMatcher(lookup: Scalar, wildcards: boolean): (v: Scalar) => boolean {
  if (typeof lookup === 'string' && wildcards) {
    const re = wildcardRegExp(lookup);
    return (v) => typeof v === 'string' && re.test(v);
  }
  return (v) => sameType(v, lookup) && compareScalars(v, lookup) === 0;
}

/** Position of the last value <= lookup in ascending data (-1 if none). */
function approxAscending(list: Scalar[], lookup: Scalar): number {
  let found = -1;
  for (let i = 0; i < list.length; i++) {
    const v = list[i]!;
    if (!sameType(v, lookup)) continue;
    if (compareScalars(v, lookup) <= 0) found = i;
    else break;
  }
  return found;
}

/** Position of the last value >= lookup in descending data (-1 if none). */
function approxDescending(list: Scalar[], lookup: Scalar): number {
  let found = -1;
  for (let i = 0; i < list.length; i++) {
    const v = list[i]!;
    if (!sameType(v, lookup)) continue;
    if (compareScalars(v, lookup) >= 0) found = i;
    else break;
  }
  return found;
}

/** XLOOKUP/XMATCH matching: mode 0 exact, -1 exact or next smaller, 1 exact or next larger, 2 wildcard. */
function xmatch(list: Scalar[], lookup: Scalar, mode: number, search: number): number {
  const order = list.map((_, i) => i);
  if (search < 0) order.reverse();
  const exact = exactMatcher(lookup, mode === 2);
  for (const i of order) if (exact(list[i]!)) return i;
  if (mode !== -1 && mode !== 1) return -1;
  let best = -1;
  for (const i of order) {
    const v = list[i]!;
    if (!sameType(v, lookup)) continue;
    const c = compareScalars(v, lookup);
    if (mode === -1 ? c >= 0 : c <= 0) continue;
    if (best < 0) best = i;
    else {
      const d = compareScalars(v, list[best]!);
      if (mode === -1 ? d > 0 : d < 0) best = i;
    }
  }
  return best;
}

/** A 1-row or 1-column matrix as a flat list; undefined for 2D data. */
function vector(m: Matrix): { list: Scalar[]; vertical: boolean } | undefined {
  if (m.length === 1) return { list: m[0]!, vertical: false };
  if (m.every((r) => r.length === 1)) return { list: m.map((r) => r[0]!), vertical: true };
  return undefined;
}

/** Row `i` (or column) of a value, keeping references as references. */
function slice(v: Value, i: number, vertical: boolean, ctx: FnContext): Value {
  if (v instanceof RangeRef) {
    return vertical
      ? new RangeRef(v.sheet, v.top + i, v.left, v.top + i, v.right)
      : new RangeRef(v.sheet, v.top, v.left + i, v.bottom, v.left + i);
  }
  const m = toMatrix(v, ctx);
  return vertical ? [m[i]!] : m.map((r) => [r[i]!]);
}

function tableLookup(vertical: boolean) {
  return (args: Value[], ctx: FnContext): Value => {
    const lookup = scalarArg(args, 0, ctx)!;
    if (isError(lookup)) return lookup;
    const table = toMatrix(args[1]!, ctx);
    const idx = toNumber(scalarArg(args, 2, ctx) ?? null);
    if (isError(idx)) return idx;
    const approx = args.length > 3 ? toBoolean(scalarArg(args, 3, ctx) ?? null) : true;
    if (isError(approx)) return approx;
    const k = Math.trunc(idx);
    const size = vertical ? (table[0]?.length ?? 0) : table.length;
    if (k < 1) return Errors.VALUE;
    if (k > size) return Errors.REF;
    const keys = vertical ? table.map((r) => r[0]!) : table[0]!;
    const pos = approx ? approxAscending(keys, lookup) : keys.findIndex(exactMatcher(lookup, true));
    if (pos < 0) return Errors.NA;
    return (vertical ? table[pos]![k - 1] : table[k - 1]![pos]) ?? null;
  };
}

function index(args: Value[], ctx: FnContext): Value {
  const arr = args[0]!;
  const r = toNumber(scalarArg(args, 1, ctx) ?? 0);
  if (isError(r)) return r;
  const c = toNumber(scalarArg(args, 2, ctx) ?? 0);
  if (isError(c)) return c;
  let row = Math.trunc(r);
  let col = Math.trunc(c);
  const height = arr instanceof RangeRef ? arr.height : isMatrix(arr) ? arr.length : 1;
  const width = arr instanceof RangeRef ? arr.width : isMatrix(arr) ? (arr[0]?.length ?? 1) : 1;
  if (height === 1 && args.length < 3) {
    col = row;
    row = 1;
  }
  if (row < 0 || col < 0 || row > height || col > width) return Errors.REF;
  if (arr instanceof RangeRef) {
    const top = row ? arr.top + row - 1 : arr.top;
    const bottom = row ? top : arr.bottom;
    const left = col ? arr.left + col - 1 : arr.left;
    const right = col ? left : arr.right;
    return new RangeRef(arr.sheet, top, left, bottom, right);
  }
  const m = toMatrix(arr, ctx);
  const rows = row ? [m[row - 1]!] : m;
  return rows.map((rr) => (col ? [rr[col - 1]!] : rr));
}

function rowOrColumn(rows: boolean) {
  return (args: Value[], ctx: FnContext): Value => {
    const ref = args[0];
    if (ref === undefined || ref === null) return (rows ? ctx.row : ctx.col) + 1;
    if (!(ref instanceof RangeRef)) return isError(ref) ? ref : Errors.VALUE;
    const start = rows ? ref.top : ref.left;
    const n = rows ? ref.height : ref.width;
    if (n === 1) return start + 1;
    const nums = Array.from({ length: n }, (_, i) => start + i + 1);
    return rows ? nums.map((x) => [x]) : [nums];
  };
}

export function registerLookup(reg: FunctionRegistry): void {
  reg.register('VLOOKUP', {
    category: 'lookup',
    description:
      'Looks up a value in the first column of a table and returns a value from that row.',
    signature: 'lookup_value, table_array, col_index_num, [range_lookup]',
    call: tableLookup(true),
  });

  reg.register('HLOOKUP', {
    category: 'lookup',
    description:
      'Looks up a value in the first row of a table and returns a value from that column.',
    signature: 'lookup_value, table_array, row_index_num, [range_lookup]',
    call: tableLookup(false),
  });

  reg.register('INDEX', {
    category: 'lookup',
    description: 'Value or reference at a row and column of a range or array.',
    signature: 'array, row_num, [column_num]',
    call: index,
  });

  reg.register('MATCH', {
    category: 'lookup',
    description: 'Relative position of a value in a row or column.',
    signature: 'lookup_value, lookup_array, [match_type]',
    call: (args, ctx) => {
      const lookup = scalarArg(args, 0, ctx)!;
      if (isError(lookup)) return lookup;
      const vec = vector(toMatrix(args[1]!, ctx));
      if (!vec) return Errors.NA;
      const t = args.length > 2 ? toNumber(scalarArg(args, 2, ctx) ?? null) : 1;
      if (isError(t)) return t;
      const pos =
        t === 0
          ? vec.list.findIndex(exactMatcher(lookup, true))
          : t > 0
            ? approxAscending(vec.list, lookup)
            : approxDescending(vec.list, lookup);
      return pos < 0 ? Errors.NA : pos + 1;
    },
  });

  reg.register('XLOOKUP', {
    category: 'lookup',
    description: 'Searches a range and returns the matching item from another range.',
    signature:
      'lookup_value, lookup_array, return_array, [if_not_found], [match_mode], [search_mode]',
    call: (args, ctx) => {
      const lookup = scalarArg(args, 0, ctx)!;
      if (isError(lookup)) return lookup;
      const vec = vector(toMatrix(args[1]!, ctx));
      if (!vec) return Errors.VALUE;
      const mode = toNumber(scalarArg(args, 4, ctx) ?? 0);
      if (isError(mode)) return mode;
      const search = toNumber(scalarArg(args, 5, ctx) ?? 1);
      if (isError(search)) return search;
      if (![0, -1, 1, 2].includes(mode) || ![1, -1, 2, -2].includes(search)) return Errors.VALUE;
      const ret = args[2]!;
      const retM = toMatrix(ret, ctx);
      const retLen = vec.vertical ? retM.length : (retM[0]?.length ?? 0);
      if (retLen !== vec.list.length) return Errors.VALUE;
      const pos = xmatch(vec.list, lookup, mode, search);
      if (pos < 0) {
        const nf = args[3];
        return nf === undefined || nf === null ? Errors.NA : nf;
      }
      return slice(ret, pos, vec.vertical, ctx);
    },
  });

  reg.register('XMATCH', {
    category: 'lookup',
    description: 'Relative position of an item in an array, with flexible matching.',
    signature: 'lookup_value, lookup_array, [match_mode], [search_mode]',
    call: (args, ctx) => {
      const lookup = scalarArg(args, 0, ctx)!;
      if (isError(lookup)) return lookup;
      const vec = vector(toMatrix(args[1]!, ctx));
      if (!vec) return Errors.VALUE;
      const mode = toNumber(scalarArg(args, 2, ctx) ?? 0);
      if (isError(mode)) return mode;
      const search = toNumber(scalarArg(args, 3, ctx) ?? 1);
      if (isError(search)) return search;
      if (![0, -1, 1, 2].includes(mode) || ![1, -1, 2, -2].includes(search)) return Errors.VALUE;
      const pos = xmatch(vec.list, lookup, mode, search);
      return pos < 0 ? Errors.NA : pos + 1;
    },
  });

  reg.register('LOOKUP', {
    category: 'lookup',
    description: 'Approximate lookup in a sorted vector or the first row/column of an array.',
    signature: 'lookup_value, lookup_vector, [result_vector]',
    call: (args, ctx) => {
      const lookup = scalarArg(args, 0, ctx)!;
      if (isError(lookup)) return lookup;
      const m = toMatrix(args[1]!, ctx);
      let keys: Scalar[];
      let results: Scalar[];
      if (args.length > 2) {
        const vec = vector(m);
        const res = vector(toMatrix(args[2]!, ctx));
        if (!vec || !res) return Errors.NA;
        keys = vec.list;
        results = res.list;
      } else {
        const wide = (m[0]?.length ?? 0) > m.length;
        keys = wide ? m[0]! : m.map((r) => r[0]!);
        results = wide ? m.at(-1)! : m.map((r) => r.at(-1)!);
      }
      const pos = approxAscending(keys, lookup);
      if (pos < 0) return Errors.NA;
      return results[pos] ?? Errors.NA;
    },
  });

  reg.register('ROW', {
    category: 'lookup',
    description: 'Row number of a reference (or of the current cell).',
    signature: '[reference]',
    call: rowOrColumn(true),
  });

  reg.register('COLUMN', {
    category: 'lookup',
    description: 'Column number of a reference (or of the current cell).',
    signature: '[reference]',
    call: rowOrColumn(false),
  });

  reg.register('ROWS', {
    category: 'lookup',
    description: 'Number of rows in a reference or array.',
    signature: 'array',
    call: ([a]) => (a instanceof RangeRef ? a.height : isMatrix(a) ? a.length : isError(a) ? a : 1),
  });

  reg.register('COLUMNS', {
    category: 'lookup',
    description: 'Number of columns in a reference or array.',
    signature: 'array',
    call: ([a]) =>
      a instanceof RangeRef ? a.width : isMatrix(a) ? (a[0]?.length ?? 0) : isError(a) ? a : 1,
  });
}
