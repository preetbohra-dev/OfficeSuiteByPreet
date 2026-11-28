import { parseDateText } from './dates';
import { Errors, FormulaError, isError, type Scalar } from './types';

/**
 * Parses text the way Excel coerces it to a number: plain numbers, thousands separators,
 * a leading `$`, trailing `%`, `(negative)` and date/time text.
 */
export function parseNumberText(text: string): number | undefined {
  let s = text.trim();
  if (!s) return undefined;
  let scale = 1;
  let sign = 1;
  if (s.endsWith('%')) {
    scale = 0.01;
    s = s.slice(0, -1).trim();
  }
  if (s.startsWith('(') && s.endsWith(')')) {
    sign = -1;
    s = s.slice(1, -1).trim();
  }
  if (s.startsWith('-')) {
    sign = -sign;
    s = s.slice(1).trim();
  } else if (s.startsWith('+')) {
    s = s.slice(1).trim();
  }
  if (s.startsWith('$')) s = s.slice(1).trim();
  if (/^(?:\d{1,3}(?:,\d{3})+|\d*)(?:\.\d*)?(?:[eE][+-]?\d+)?$/.test(s) && /\d/.test(s)) {
    const n = Number(s.replace(/,/g, ''));
    return Number.isFinite(n) ? sign * n * scale : undefined;
  }
  if (scale !== 1 || sign !== 1) return undefined;
  return parseDateText(s);
}

/** Excel's number-to-text conversion (General format, up to 15 significant digits). */
export function formatGeneral(n: number): string {
  if (n === 0 || !Number.isFinite(n)) return '0';
  const p = Number(n.toPrecision(15));
  const a = Math.abs(p);
  if (a >= 1e15 || a < 1e-9) {
    const [mant, exp] = p.toExponential().split('e') as [string, string];
    const e = Number(exp);
    return `${mant}E${e < 0 ? '-' : '+'}${String(Math.abs(e)).padStart(2, '0')}`;
  }
  if (Number.isInteger(p)) return String(p);
  const digits = Math.min(20, Math.max(0, 14 - Math.floor(Math.log10(a))));
  return p.toFixed(digits).replace(/\.?0+$/, '');
}

/** Coerces a scalar to a number. Text that does not look numeric gives #VALUE!. */
export function toNumber(v: Scalar): number | FormulaError {
  if (typeof v === 'number') return v;
  if (v === null) return 0;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (isError(v)) return v;
  const n = parseNumberText(v);
  return n === undefined ? Errors.VALUE : n;
}

/** Coerces a scalar to text. */
export function toText(v: Scalar): string | FormulaError {
  if (typeof v === 'string') return v;
  if (v === null) return '';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (typeof v === 'number') return formatGeneral(v);
  return v;
}

/** Coerces a scalar to a boolean. Text other than TRUE/FALSE gives #VALUE!. */
export function toBoolean(v: Scalar): boolean | FormulaError {
  if (typeof v === 'boolean') return v;
  if (v === null) return false;
  if (typeof v === 'number') return v !== 0;
  if (isError(v)) return v;
  const u = v.toUpperCase();
  if (u === 'TRUE') return true;
  if (u === 'FALSE') return false;
  return Errors.VALUE;
}

function typeRank(v: number | string | boolean): number {
  return typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2;
}

/** Case-insensitive string ordering used by comparisons and sorting. */
export function compareText(a: string, b: string): number {
  const x = a.toLowerCase();
  const y = b.toLowerCase();
  return x < y ? -1 : x > y ? 1 : 0;
}

/**
 * Compares two non-error scalars with Excel ordering: numbers < text < booleans, text is
 * case-insensitive, and blank acts as 0, "" or FALSE depending on the other side.
 */
export function compareScalars(a: Scalar, b: Scalar): number {
  if (a === null && b === null) return 0;
  if (a === null) a = blankLike(b);
  if (b === null) b = blankLike(a);
  if (isError(a) || isError(b)) return 0;
  const ra = typeRank(a as number | string | boolean);
  const rb = typeRank(b as number | string | boolean);
  if (ra !== rb) return ra - rb < 0 ? -1 : 1;
  if (typeof a === 'string') return compareText(a, b as string);
  const x = Number(a);
  const y = Number(b);
  return x < y ? -1 : x > y ? 1 : 0;
}

function blankLike(other: Scalar): Scalar {
  if (typeof other === 'string') return '';
  if (typeof other === 'boolean') return false;
  return 0;
}
