import { compareText, parseNumberText } from './coerce';
import { isError, type Scalar } from './types';

/** True when text contains `*` or `?` wildcards (not escaped with `~`). */
export function hasWildcards(text: string): boolean {
  return /(^|[^~])[*?]/.test(text);
}

/** Builds a case-insensitive whole-string matcher for Excel wildcards (`*`, `?`, `~`). */
export function wildcardRegExp(pattern: string): RegExp {
  let re = '';
  for (let i = 0; i < pattern.length; i++) {
    const ch = pattern[i]!;
    if (ch === '~' && i + 1 < pattern.length && '*?~'.includes(pattern[i + 1]!)) {
      re += '\\' + pattern[++i];
    } else if (ch === '*') re += '[\\s\\S]*';
    else if (ch === '?') re += '[\\s\\S]';
    else re += ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  }
  return new RegExp(`^${re}$`, 'i');
}

function relation(op: string, c: number): boolean {
  switch (op) {
    case '<':
      return c < 0;
    case '<=':
      return c <= 0;
    case '>':
      return c > 0;
    case '>=':
      return c >= 0;
    case '<>':
      return c !== 0;
    default:
      return c === 0;
  }
}

function asNumber(v: Scalar): number | undefined {
  if (typeof v === 'number') return v;
  if (typeof v === 'string') return parseNumberText(v);
  return undefined;
}

/** Compiles a COUNTIF-style criterion (`5`, `">=5"`, `"<>"`, `"a*"`, `TRUE`) to a predicate. */
export function parseCriteria(criterion: Scalar): (v: Scalar) => boolean {
  if (criterion === null) criterion = 0;
  if (typeof criterion === 'number') {
    const n = criterion;
    return (v) => asNumber(v) === n;
  }
  if (typeof criterion === 'boolean') {
    const b = criterion;
    return (v) => v === b;
  }
  if (isError(criterion)) {
    const e = criterion;
    return (v) => v === e;
  }
  const m = /^(<=|>=|<>|<|>|=)?([\s\S]*)$/.exec(criterion)!;
  const op = m[1] ?? '=';
  const rest = m[2]!;
  const isNot = op === '<>';

  if (rest === '') {
    if (op === '=') return (v) => v === null || v === '';
    if (isNot) return (v) => v !== null && v !== '';
    return () => false;
  }

  const num = parseNumberText(rest);
  if (num !== undefined) {
    if (op === '=' || isNot) return (v) => (asNumber(v) === num) !== isNot;
    return (v) => typeof v === 'number' && relation(op, v - num);
  }

  const upper = rest.toUpperCase();
  if (upper === 'TRUE' || upper === 'FALSE') {
    const b = upper === 'TRUE';
    return (v) => (typeof v === 'boolean' ? relation(op, Number(v) - Number(b)) : isNot);
  }

  if (upper.startsWith('#')) {
    const code = upper;
    return (v) => (isError(v) && v.code === code) !== isNot;
  }

  if (op === '=' || isNot) {
    const re = wildcardRegExp(rest);
    return (v) => (typeof v === 'string' && re.test(v)) !== isNot;
  }
  return (v) => typeof v === 'string' && relation(op, compareText(v, rest));
}
