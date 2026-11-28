import { toNumber } from '../coerce';
import { checkNumber, power } from '../operators';
import { Errors, isError, type Scalar } from '../types';
import { toMatrix } from '../values';
import { argNumber, collectNumbers, roundTo, scalarFn } from './helpers';
import type { FunctionRegistry } from './registry';

/** A scalar numeric function of one argument. */
function unary(fn: (x: number) => Scalar) {
  return scalarFn(([a]) => {
    const x = argNumber(a);
    return isError(x) ? x : fn(x);
  });
}

/** A scalar numeric function of two arguments; `fallback` fills an omitted second one. */
function binary(fn: (x: number, y: number) => Scalar, fallback?: number) {
  return scalarFn(([a, b]) => {
    const x = argNumber(a);
    if (isError(x)) return x;
    const y = argNumber(b, fallback);
    return isError(y) ? y : fn(x, y);
  });
}

function nearMultiple(n: number, sig: number, mode: 'ceil' | 'floor'): number {
  const q = Number((n / sig).toPrecision(15));
  const r = mode === 'ceil' ? Math.ceil(q) : Math.floor(q);
  return Number((r * sig).toPrecision(15));
}

export function registerMath(reg: FunctionRegistry): void {
  reg.register('SUM', {
    category: 'math',
    description: 'Adds its arguments.',
    signature: 'number1, [number2], ...',
    call: (args, ctx) => {
      const nums = collectNumbers(args, ctx);
      return isError(nums) ? nums : nums.reduce((s, n) => s + n, 0);
    },
  });

  reg.register('PRODUCT', {
    category: 'math',
    description: 'Multiplies its arguments.',
    signature: 'number1, [number2], ...',
    call: (args, ctx) => {
      const nums = collectNumbers(args, ctx);
      if (isError(nums)) return nums;
      return nums.length ? checkNumber(nums.reduce((p, n) => p * n, 1)) : 0;
    },
  });

  reg.register('SUMPRODUCT', {
    category: 'math',
    description: 'Multiplies corresponding array elements and returns the sum of the products.',
    signature: 'array1, [array2], ...',
    call: (args, ctx) => {
      const mats = args.map((a) => toMatrix(a, ctx));
      const rows = mats[0]!.length;
      const cols = mats[0]![0]?.length ?? 0;
      if (mats.some((m) => m.length !== rows || (m[0]?.length ?? 0) !== cols)) return Errors.VALUE;
      let sum = 0;
      for (let r = 0; r < rows; r++) {
        for (let c = 0; c < cols; c++) {
          let p = 1;
          for (const m of mats) {
            const v = m[r]![c]!;
            if (isError(v)) return v;
            p *= typeof v === 'number' ? v : 0;
          }
          sum += p;
        }
      }
      return checkNumber(sum);
    },
  });

  reg.register('ABS', {
    category: 'math',
    description: 'Absolute value of a number.',
    signature: 'number',
    call: unary(Math.abs),
  });

  reg.register('SIGN', {
    category: 'math',
    description: 'Sign of a number: 1, 0 or -1.',
    signature: 'number',
    call: unary((x) => Math.sign(x)),
  });

  reg.register('INT', {
    category: 'math',
    description: 'Rounds a number down to the nearest integer.',
    signature: 'number',
    call: unary(Math.floor),
  });

  reg.register('TRUNC', {
    category: 'math',
    description: 'Truncates a number to a given number of digits.',
    signature: 'number, [num_digits]',
    call: binary((x, d) => roundTo(x, d, 'down'), 0),
  });

  reg.register('ROUND', {
    category: 'math',
    description: 'Rounds a number to a given number of digits (half away from zero).',
    signature: 'number, num_digits',
    call: binary((x, d) => roundTo(x, d)),
  });

  reg.register('ROUNDUP', {
    category: 'math',
    description: 'Rounds a number away from zero.',
    signature: 'number, num_digits',
    call: binary((x, d) => roundTo(x, d, 'up')),
  });

  reg.register('ROUNDDOWN', {
    category: 'math',
    description: 'Rounds a number toward zero.',
    signature: 'number, num_digits',
    call: binary((x, d) => roundTo(x, d, 'down')),
  });

  reg.register('MOD', {
    category: 'math',
    description: 'Remainder after division; takes the sign of the divisor.',
    signature: 'number, divisor',
    call: binary((n, d) => {
      if (d === 0) return Errors.DIV0;
      const r = n - d * Math.floor(n / d);
      return Number(r.toPrecision(15));
    }),
  });

  reg.register('POWER', {
    category: 'math',
    description: 'A number raised to a power.',
    signature: 'number, power',
    call: binary(power),
  });

  reg.register('SQRT', {
    category: 'math',
    description: 'Positive square root.',
    signature: 'number',
    call: unary((x) => (x < 0 ? Errors.NUM : Math.sqrt(x))),
  });

  reg.register('EXP', {
    category: 'math',
    description: 'e raised to a power.',
    signature: 'number',
    call: unary((x) => checkNumber(Math.exp(x))),
  });

  reg.register('LN', {
    category: 'math',
    description: 'Natural logarithm.',
    signature: 'number',
    call: unary((x) => (x <= 0 ? Errors.NUM : Math.log(x))),
  });

  reg.register('LOG10', {
    category: 'math',
    description: 'Base-10 logarithm.',
    signature: 'number',
    call: unary((x) => (x <= 0 ? Errors.NUM : Math.log10(x))),
  });

  reg.register('LOG', {
    category: 'math',
    description: 'Logarithm to a given base (default 10).',
    signature: 'number, [base]',
    call: binary((x, b) => {
      if (x <= 0 || b <= 0) return Errors.NUM;
      if (b === 1) return Errors.DIV0;
      return b === 10 ? Math.log10(x) : Math.log(x) / Math.log(b);
    }, 10),
  });

  reg.register('PI', {
    category: 'math',
    description: 'The value of pi.',
    signature: '',
    call: () => Math.PI,
  });

  reg.register('CEILING', {
    category: 'math',
    description: 'Rounds a number up to the nearest multiple of significance.',
    signature: 'number, significance',
    call: binary((n, s) => {
      if (s === 0 || n === 0) return 0;
      if (n > 0 && s < 0) return Errors.NUM;
      return nearMultiple(n, s, 'ceil');
    }),
  });

  reg.register('FLOOR', {
    category: 'math',
    description: 'Rounds a number down to the nearest multiple of significance.',
    signature: 'number, significance',
    call: binary((n, s) => {
      if (n === 0) return 0;
      if (s === 0) return Errors.DIV0;
      if (n > 0 && s < 0) return Errors.NUM;
      return nearMultiple(n, s, 'floor');
    }),
  });

  reg.register('RAND', {
    category: 'math',
    description: 'A random number between 0 and 1.',
    signature: '',
    volatile: true,
    call: (_args, ctx) => ctx.random(),
  });

  reg.register('RANDBETWEEN', {
    category: 'math',
    description: 'A random integer between two numbers, inclusive.',
    signature: 'bottom, top',
    volatile: true,
    call: (args, ctx) =>
      scalarFn(([a, b]) => {
        const lo = toNumber(a ?? null);
        if (isError(lo)) return lo;
        const hi = toNumber(b ?? null);
        if (isError(hi)) return hi;
        const l = Math.ceil(lo);
        const h = Math.floor(hi);
        if (l > h) return Errors.NUM;
        return l + Math.floor(ctx.random() * (h - l + 1));
      })(args, ctx),
  });
}
