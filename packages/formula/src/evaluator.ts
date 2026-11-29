import { MAX_COLS, MAX_ROWS } from './address';
import type { Node } from './ast';
import { toNumber } from './coerce';
import { defaultRegistry } from './functions';
import type { FunctionRegistry, LazyContext } from './functions/registry';
import { parse } from './parser';
import { binaryScalar } from './operators';
import {
  Errors,
  FormulaError,
  RangeRef,
  isError,
  type CellSource,
  type Scalar,
  type Value,
} from './types';
import { broadcast, isMulti, toScalar, type FnContext } from './values';

/** Everything needed to evaluate one formula. */
export interface EvalContext extends FnContext {
  registry: FunctionRegistry;
  locals?: Map<string, Value>;
  /** Names currently being expanded, to stop self-referencing names. */
  names?: Set<string>;
}

export interface EvalOptions {
  sheet?: string;
  row?: number;
  col?: number;
  registry?: FunctionRegistry;
  now?: () => Date;
  random?: () => number;
  onReference?: (ref: RangeRef) => void;
}

/** Builds an evaluation context with defaults for anything not given. */
export function createContext(source: CellSource, options: EvalOptions = {}): EvalContext {
  return {
    source,
    sheet: options.sheet ?? 'Sheet1',
    row: options.row ?? 0,
    col: options.col ?? 0,
    registry: options.registry ?? defaultRegistry,
    now: options.now ?? (() => new Date()),
    random: options.random ?? Math.random,
    onReference: options.onReference,
  };
}

const nameCache = new Map<string, Node | null>();

function parseName(text: string): Node | null {
  let node = nameCache.get(text);
  if (node === undefined) {
    try {
      node = parse(text);
    } catch {
      node = null;
    }
    nameCache.set(text, node);
  }
  return node;
}

function rangeOf(node: Node & { type: 'range' }, ctx: EvalContext): RangeRef {
  const sheet = node.sheet ?? ctx.sheet;
  const top = node.rows?.[0].index ?? 0;
  const bottom = node.rows?.[1].index ?? MAX_ROWS - 1;
  const left = node.cols?.[0].index ?? 0;
  const right = node.cols?.[1].index ?? MAX_COLS - 1;
  return new RangeRef(sheet, top, left, bottom, right);
}

function sheetMissing(ctx: EvalContext, sheet: string): boolean {
  return ctx.source.hasSheet ? !ctx.source.hasSheet(sheet) : false;
}

function evalCall(node: Node & { type: 'call' }, ctx: EvalContext): Value {
  const def = ctx.registry.get(node.name);
  if (!def) return Errors.NAME;
  if (node.args.length < def.minArgs || node.args.length > def.maxArgs) return Errors.VALUE;
  if (def.lazy) {
    const lazyCtx: LazyContext = {
      ...ctx,
      evaluate: (n) => evaluate(n, ctx),
      evaluateWith: (n, locals) => {
        const merged = new Map(ctx.locals ?? []);
        for (const [k, v] of locals) merged.set(k.toUpperCase(), v);
        return evaluate(n, { ...ctx, locals: merged });
      },
    };
    return def.lazy(node.args, lazyCtx);
  }
  const args = node.args.map((a) => evaluate(a, ctx));
  return def.call ? def.call(args, ctx) : Errors.NAME;
}

/** Evaluates an AST node. The result may be a scalar, an array or a reference. */
export function evaluate(node: Node, ctx: EvalContext): Value {
  switch (node.type) {
    case 'number':
    case 'string':
    case 'boolean':
      return node.value;
    case 'error':
      return FormulaError.of(node.code);
    case 'missing':
      return null;
    case 'paren':
      return evaluate(node.expr, ctx);
    case 'ref': {
      const sheet = node.sheet ?? ctx.sheet;
      if (sheetMissing(ctx, sheet)) return Errors.REF;
      return new RangeRef(sheet, node.row.index, node.col.index, node.row.index, node.col.index);
    }
    case 'range': {
      const ref = rangeOf(node, ctx);
      return sheetMissing(ctx, ref.sheet) ? Errors.REF : ref;
    }
    case 'name': {
      const key = node.name.toUpperCase();
      const local = ctx.locals?.get(key);
      if (local !== undefined) return local;
      if (ctx.names?.has(key)) return Errors.NAME;
      const text = ctx.source.getName?.(node.name, ctx.sheet);
      if (text === undefined) return Errors.NAME;
      const ast = parseName(text);
      if (!ast) return Errors.NAME;
      return evaluate(ast, {
        ...ctx,
        locals: undefined,
        names: new Set([...(ctx.names ?? []), key]),
      });
    }
    case 'call':
      return evalCall(node, ctx);
    case 'array':
      return node.rows.map((r) => r.map((c) => toScalar(evaluate(c, ctx), ctx)));
    case 'unary': {
      const v = evaluate(node.operand, ctx);
      if (node.op === '+') return v;
      return broadcast([v], ctx, ([x]) => {
        const n = toNumber(x ?? null);
        return isError(n) ? n : -n;
      });
    }
    case 'percent': {
      const v = evaluate(node.operand, ctx);
      return broadcast([v], ctx, ([x]) => {
        const n = toNumber(x ?? null);
        return isError(n) ? n : n / 100;
      });
    }
    case 'binary': {
      const left = evaluate(node.left, ctx);
      const right = evaluate(node.right, ctx);
      if (node.op === ':') {
        if (isError(left)) return left;
        if (isError(right)) return right;
        if (!(left instanceof RangeRef) || !(right instanceof RangeRef)) return Errors.VALUE;
        if (left.sheet.toUpperCase() !== right.sheet.toUpperCase()) return Errors.VALUE;
        return new RangeRef(
          left.sheet,
          Math.min(left.top, right.top),
          Math.min(left.left, right.left),
          Math.max(left.bottom, right.bottom),
          Math.max(left.right, right.right),
        );
      }
      const op = node.op;
      if (!isMulti(left) && !isMulti(right)) {
        return binaryScalar(op, toScalar(left, ctx), toScalar(right, ctx));
      }
      return broadcast([left, right], ctx, ([a, b]) => binaryScalar(op, a ?? null, b ?? null));
    }
  }
}

/**
 * Turns an evaluation result into one value: references are read, arrays give their top-left
 * value and blanks become 0. Workbook cells spill arrays instead.
 */
export function toCellValue(v: Value, ctx: FnContext): Scalar {
  const s = toScalar(v, ctx);
  return s === null ? 0 : s;
}

/** Parses and evaluates formula text against a cell source. */
export function evaluateFormula(
  formula: string,
  source: CellSource,
  options?: EvalOptions,
): Scalar {
  const ctx = createContext(source, options);
  return toCellValue(evaluate(parse(formula), ctx), ctx);
}
