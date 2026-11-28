import type { BinaryOp } from './ast';
import { compareScalars, toNumber, toText } from './coerce';
import { Errors, isError, type Scalar } from './types';

export function checkNumber(n: number): Scalar {
  return Number.isFinite(n) ? n : Errors.NUM;
}

function arithmetic(op: BinaryOp, a: Scalar, b: Scalar): Scalar {
  const x = toNumber(a);
  if (isError(x)) return x;
  const y = toNumber(b);
  if (isError(y)) return y;
  switch (op) {
    case '+':
      return checkNumber(x + y);
    case '-':
      return checkNumber(x - y);
    case '*':
      return checkNumber(x * y);
    case '/':
      return y === 0 ? Errors.DIV0 : checkNumber(x / y);
    default:
      return power(x, y);
  }
}

/** Excel's `^`: 0^0 and 0^negative are errors, as are fractional roots of negatives. */
export function power(x: number, y: number): Scalar {
  if (x === 0 && y === 0) return Errors.NUM;
  if (x === 0 && y < 0) return Errors.DIV0;
  const r = Math.pow(x, y);
  if (Number.isNaN(r) && x < 0) {
    // Odd roots of negatives, e.g. (-8)^(1/3).
    const inv = 1 / y;
    if (Number.isInteger(Math.round(inv)) && Math.abs(inv - Math.round(inv)) < 1e-10) {
      const n = Math.round(inv);
      if (n % 2 !== 0) return -Math.pow(-x, y);
    }
  }
  return checkNumber(r);
}

/** Applies a binary operator to two scalars with Excel coercion and error rules. */
export function binaryScalar(op: BinaryOp, a: Scalar, b: Scalar): Scalar {
  if (isError(a)) return a;
  if (isError(b)) return b;
  switch (op) {
    case '&': {
      const s = (toText(a) as string) + (toText(b) as string);
      return s.length > 32767 ? Errors.VALUE : s;
    }
    case '=':
      return compareScalars(a, b) === 0;
    case '<>':
      return compareScalars(a, b) !== 0;
    case '<':
      return compareScalars(a, b) < 0;
    case '>':
      return compareScalars(a, b) > 0;
    case '<=':
      return compareScalars(a, b) <= 0;
    case '>=':
      return compareScalars(a, b) >= 0;
    default:
      return arithmetic(op, a, b);
  }
}
