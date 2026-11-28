import type { Node } from '../ast';
import { compareScalars, toBoolean, toNumber } from '../coerce';
import { Errors, isError, type FormulaError, type Scalar, type Value } from '../types';
import { broadcast, isMulti, toScalar, type FnContext } from '../values';
import { eachValue, scalarFn } from './helpers';
import type { FunctionRegistry, LazyContext } from './registry';

/** Collects logical values for AND/OR/XOR. */
function logicals(args: Value[], ctx: FnContext): boolean[] | FormulaError {
  const out: boolean[] = [];
  let err: FormulaError | undefined;
  eachValue(args, ctx, (v, direct) => {
    if (err) return;
    if (isError(v)) err = v;
    else if (typeof v === 'boolean') out.push(v);
    else if (typeof v === 'number') out.push(v !== 0);
    else if (direct && typeof v === 'string') {
      const b = toBoolean(v);
      if (isError(b)) err = b;
      else out.push(b);
    }
  });
  if (err) return err;
  return out.length ? out : Errors.VALUE;
}

export function registerLogical(reg: FunctionRegistry): void {
  reg.register('IF', {
    category: 'logical',
    description: 'Returns one value if a condition is true and another if it is false.',
    signature: 'logical_test, [value_if_true], [value_if_false]',
    lazy: (args, ctx) => {
      const cond = ctx.evaluate(args[0]!);
      const branch = (i: number): Value => {
        const n = args[i];
        if (n) return ctx.evaluate(n);
        return i === 1 ? true : false;
      };
      if (isMulti(cond)) {
        return broadcast([cond, branch(1), branch(2)], ctx, ([c, t, f]) => {
          const b = toBoolean(c ?? null);
          return isError(b) ? b : b ? (t ?? null) : (f ?? null);
        });
      }
      const b = toBoolean(toScalar(cond, ctx));
      if (isError(b)) return b;
      return branch(b ? 1 : 2);
    },
  });

  reg.register('IFS', {
    category: 'logical',
    description: 'Returns the value for the first true condition.',
    signature: 'logical_test1, value_if_true1, [logical_test2, value_if_true2], ...',
    lazy: (args, ctx) => {
      if (args.length % 2 !== 0) return Errors.VALUE;
      for (let i = 0; i < args.length; i += 2) {
        const b = toBoolean(toScalar(ctx.evaluate(args[i]!), ctx));
        if (isError(b)) return b;
        if (b) return ctx.evaluate(args[i + 1]!);
      }
      return Errors.NA;
    },
  });

  const onError = (test: (e: FormulaError) => boolean) => ({
    lazy: (args: Node[], ctx: LazyContext) => {
      const v = ctx.evaluate(args[0]!);
      const isHit = (s: Scalar) => isError(s) && test(s);
      if (isMulti(v)) {
        const alt = ctx.evaluate(args[1]!);
        return broadcast([v, alt], ctx, ([x, a]) => (isHit(x ?? null) ? (a ?? null) : (x ?? null)));
      }
      return isHit(toScalar(v, ctx)) ? ctx.evaluate(args[1]!) : v;
    },
  });

  reg.register('IFERROR', {
    category: 'logical',
    description: 'Returns a fallback if the value is an error.',
    signature: 'value, value_if_error',
    ...onError(() => true),
  });

  reg.register('IFNA', {
    category: 'logical',
    description: 'Returns a fallback if the value is #N/A.',
    signature: 'value, value_if_na',
    ...onError((e) => e === Errors.NA),
  });

  reg.register('AND', {
    category: 'logical',
    description: 'TRUE if all arguments are true.',
    signature: 'logical1, [logical2], ...',
    call: (args, ctx) => {
      const bs = logicals(args, ctx);
      return isError(bs) ? bs : bs.every(Boolean);
    },
  });

  reg.register('OR', {
    category: 'logical',
    description: 'TRUE if any argument is true.',
    signature: 'logical1, [logical2], ...',
    call: (args, ctx) => {
      const bs = logicals(args, ctx);
      return isError(bs) ? bs : bs.some(Boolean);
    },
  });

  reg.register('XOR', {
    category: 'logical',
    description: 'TRUE if an odd number of arguments are true.',
    signature: 'logical1, [logical2], ...',
    call: (args, ctx) => {
      const bs = logicals(args, ctx);
      return isError(bs) ? bs : bs.filter(Boolean).length % 2 === 1;
    },
  });

  reg.register('NOT', {
    category: 'logical',
    description: 'Reverses a logical value.',
    signature: 'logical',
    call: scalarFn(([v]) => {
      const b = toBoolean(v ?? null);
      return isError(b) ? b : !b;
    }),
  });

  reg.register('TRUE', {
    category: 'logical',
    description: 'The logical value TRUE.',
    signature: '',
    call: () => true,
  });

  reg.register('FALSE', {
    category: 'logical',
    description: 'The logical value FALSE.',
    signature: '',
    call: () => false,
  });

  reg.register('SWITCH', {
    category: 'logical',
    description: 'Compares a value against a list and returns the matching result.',
    signature: 'expression, value1, result1, [default_or_value2, result2], ...',
    lazy: (args, ctx) => {
      const x = toScalar(ctx.evaluate(args[0]!), ctx);
      if (isError(x)) return x;
      let i = 1;
      for (; i + 1 < args.length; i += 2) {
        const v = toScalar(ctx.evaluate(args[i]!), ctx);
        if (isError(v)) return v;
        if (compareScalars(x, v) === 0) return ctx.evaluate(args[i + 1]!);
      }
      return i < args.length ? ctx.evaluate(args[i]!) : Errors.NA;
    },
  });

  reg.register('CHOOSE', {
    category: 'lookup',
    description: 'Picks a value from a list by index.',
    signature: 'index_num, value1, [value2], ...',
    lazy: (args, ctx) => {
      const n = toNumber(toScalar(ctx.evaluate(args[0]!), ctx));
      if (isError(n)) return n;
      const i = Math.trunc(n);
      if (i < 1 || i >= args.length) return Errors.VALUE;
      return ctx.evaluate(args[i]!);
    },
  });

  reg.register('LET', {
    category: 'logical',
    description: 'Assigns names to calculation results for use in a final expression.',
    signature: 'name1, value1, [name2, value2], ..., calculation',
    lazy: (args, ctx) => {
      if (args.length < 3 || args.length % 2 === 0) return Errors.VALUE;
      const locals = new Map<string, Value>();
      for (let i = 0; i + 1 < args.length; i += 2) {
        const n = args[i]!;
        if (n.type !== 'name') return Errors.VALUE;
        locals.set(n.name.toUpperCase(), ctx.evaluateWith(args[i + 1]!, locals));
      }
      return ctx.evaluateWith(args.at(-1)!, locals);
    },
  });
}
