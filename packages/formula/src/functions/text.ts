import { parseNumberText, toBoolean, toNumber, toText } from '../coerce';
import { wildcardRegExp } from '../criteria';
import { formatNumber, formatText } from '../numfmt';
import { Errors, isError, type Scalar } from '../types';
import { toScalar } from '../values';
import { argNumber, argText, eachValue, scalarFn } from './helpers';
import type { FunctionRegistry } from './registry';

const MAX_TEXT = 32767;

function checkLength(s: string): Scalar {
  return s.length > MAX_TEXT ? Errors.VALUE : s;
}

/** A scalar text function: first argument as text, the rest raw. */
function textFn(fn: (text: string, rest: Scalar[]) => Scalar) {
  return scalarFn(([a, ...rest]) => {
    const t = toText(a ?? null);
    return isError(t) ? t : fn(t, rest);
  });
}

/** Coerces an optional count argument; negative counts give #VALUE!. */
function count(v: Scalar | undefined, fallback: number): number | typeof Errors.VALUE {
  const n = argNumber(v, fallback);
  if (isError(n)) return Errors.VALUE;
  return n < 0 ? Errors.VALUE : Math.trunc(n);
}

export function registerText(reg: FunctionRegistry): void {
  reg.register('CONCAT', {
    category: 'text',
    description: 'Joins text from values and ranges.',
    signature: 'text1, [text2], ...',
    call: (args, ctx) => {
      let out = '';
      let err: Scalar | undefined;
      eachValue(args, ctx, (v) => {
        if (err !== undefined) return;
        const t = toText(v);
        if (isError(t)) err = t;
        else out += t;
      });
      return err ?? checkLength(out);
    },
  });

  reg.register('CONCATENATE', {
    category: 'text',
    description: 'Joins text values.',
    signature: 'text1, [text2], ...',
    call: scalarFn((xs) => {
      let out = '';
      for (const x of xs) {
        const t = toText(x);
        if (isError(t)) return t;
        out += t;
      }
      return checkLength(out);
    }),
  });

  reg.register('TEXTJOIN', {
    category: 'text',
    description: 'Joins text with a delimiter, optionally skipping empty values.',
    signature: 'delimiter, ignore_empty, text1, [text2], ...',
    call: (args, ctx) => {
      const [delimArg, ignoreArg, ...rest] = args;
      const delims: string[] = [];
      let err: Scalar | undefined;
      eachValue([delimArg ?? null], ctx, (v) => {
        const t = toText(v);
        if (isError(t)) err = t;
        else delims.push(t);
      });
      if (err !== undefined) return err;
      const ignore = toBoolean(ignoreArg === undefined ? null : toScalar(ignoreArg, ctx));
      if (isError(ignore)) return ignore;
      const parts: string[] = [];
      eachValue(rest, ctx, (v) => {
        if (err !== undefined) return;
        const t = toText(v);
        if (isError(t)) err = t;
        else if (!(ignore && t === '')) parts.push(t);
      });
      if (err !== undefined) return err;
      let out = parts[0] ?? '';
      for (let i = 1; i < parts.length; i++)
        out += (delims[(i - 1) % delims.length] ?? '') + parts[i];
      return checkLength(out);
    },
  });

  reg.register('LEFT', {
    category: 'text',
    description: 'Leftmost characters of a text.',
    signature: 'text, [num_chars]',
    call: textFn((t, [n]) => {
      const k = count(n, 1);
      return isError(k) ? k : t.slice(0, k);
    }),
  });

  reg.register('RIGHT', {
    category: 'text',
    description: 'Rightmost characters of a text.',
    signature: 'text, [num_chars]',
    call: textFn((t, [n]) => {
      const k = count(n, 1);
      return isError(k) ? k : k === 0 ? '' : t.slice(-k);
    }),
  });

  reg.register('MID', {
    category: 'text',
    description: 'Characters from the middle of a text.',
    signature: 'text, start_num, num_chars',
    call: textFn((t, [s, n]) => {
      const start = argNumber(s);
      if (isError(start)) return start;
      if (start < 1) return Errors.VALUE;
      const k = count(n, 0);
      return isError(k) ? k : t.slice(Math.trunc(start) - 1, Math.trunc(start) - 1 + k);
    }),
  });

  reg.register('LEN', {
    category: 'text',
    description: 'Number of characters in a text.',
    signature: 'text',
    call: textFn((t) => t.length),
  });

  reg.register('LOWER', {
    category: 'text',
    description: 'Converts text to lowercase.',
    signature: 'text',
    call: textFn((t) => t.toLowerCase()),
  });

  reg.register('UPPER', {
    category: 'text',
    description: 'Converts text to uppercase.',
    signature: 'text',
    call: textFn((t) => t.toUpperCase()),
  });

  reg.register('PROPER', {
    category: 'text',
    description: 'Capitalises the first letter of each word.',
    signature: 'text',
    call: textFn((t) =>
      t
        .toLowerCase()
        .replace(/(^|[^\p{L}])(\p{L})/gu, (_m, pre: string, ch: string) => pre + ch.toUpperCase()),
    ),
  });

  reg.register('TRIM', {
    category: 'text',
    description: 'Removes leading/trailing spaces and collapses inner runs of spaces.',
    signature: 'text',
    call: textFn((t) => t.replace(/ +/g, ' ').replace(/^ | $/g, '')),
  });

  reg.register('SUBSTITUTE', {
    category: 'text',
    description: 'Replaces occurrences of a text with another.',
    signature: 'text, old_text, new_text, [instance_num]',
    call: textFn((t, [o, n, inst]) => {
      const old = argText(o);
      const rep = argText(n);
      if (isError(old)) return old;
      if (isError(rep)) return rep;
      if (old === '') return t;
      if (inst === undefined) return checkLength(t.split(old).join(rep));
      const k = argNumber(inst);
      if (isError(k)) return k;
      if (k < 1) return Errors.VALUE;
      let idx = -1;
      for (let i = 0; i < Math.trunc(k); i++) {
        idx = t.indexOf(old, idx + 1);
        if (idx < 0) return t;
      }
      return checkLength(t.slice(0, idx) + rep + t.slice(idx + old.length));
    }),
  });

  reg.register('REPLACE', {
    category: 'text',
    description: 'Replaces part of a text by position.',
    signature: 'old_text, start_num, num_chars, new_text',
    call: textFn((t, [s, n, r]) => {
      const start = argNumber(s);
      if (isError(start)) return start;
      if (start < 1) return Errors.VALUE;
      const k = count(n, 0);
      if (isError(k)) return k;
      const rep = argText(r);
      if (isError(rep)) return rep;
      const i = Math.trunc(start) - 1;
      return checkLength(t.slice(0, i) + rep + t.slice(i + k));
    }),
  });

  const finder = (caseSensitive: boolean) =>
    scalarFn(([f, w, s]) => {
      const find = argText(f);
      const within = argText(w);
      if (isError(find)) return find;
      if (isError(within)) return within;
      const start = argNumber(s, 1);
      if (isError(start)) return start;
      const from = Math.trunc(start) - 1;
      if (from < 0 || from > within.length) return Errors.VALUE;
      if (caseSensitive) {
        const i = within.indexOf(find, from);
        return i < 0 ? Errors.VALUE : i + 1;
      }
      if (find === '') return from + 1;
      // SEARCH supports wildcards; find the earliest position where a prefix matches.
      const re = wildcardRegExp(find);
      const prefix = new RegExp(re.source.slice(0, -1), 'i');
      for (let i = from; i < within.length; i++) {
        if (prefix.test(within.slice(i))) return i + 1;
      }
      return Errors.VALUE;
    });

  reg.register('FIND', {
    category: 'text',
    description: 'Position of one text inside another (case-sensitive).',
    signature: 'find_text, within_text, [start_num]',
    call: finder(true),
  });

  reg.register('SEARCH', {
    category: 'text',
    description: 'Position of one text inside another (case-insensitive, wildcards allowed).',
    signature: 'find_text, within_text, [start_num]',
    call: finder(false),
  });

  reg.register('REPT', {
    category: 'text',
    description: 'Repeats text a number of times.',
    signature: 'text, number_times',
    call: textFn((t, [n]) => {
      const k = count(n, 0);
      if (isError(k)) return k;
      return t.length * k > MAX_TEXT ? Errors.VALUE : t.repeat(k);
    }),
  });

  reg.register('TEXT', {
    category: 'text',
    description: 'Formats a number as text using a format code.',
    signature: 'value, format_text',
    call: scalarFn(([v, f]) => {
      const fmt = argText(f);
      if (isError(fmt)) return fmt;
      const x = v ?? null;
      if (isError(x)) return x;
      if (typeof x === 'boolean') return x ? 'TRUE' : 'FALSE';
      const n = typeof x === 'string' ? parseNumberText(x) : (x ?? 0);
      if (n === undefined) return formatText(x as string, fmt);
      return formatNumber(n, fmt);
    }),
  });

  reg.register('VALUE', {
    category: 'text',
    description: 'Converts text that looks like a number to a number.',
    signature: 'text',
    call: scalarFn(([v]) => {
      const x = v ?? null;
      if (typeof x === 'boolean') return Errors.VALUE;
      return toNumber(x);
    }),
  });

  reg.register('EXACT', {
    category: 'text',
    description: 'TRUE if two texts are identical, including case.',
    signature: 'text1, text2',
    call: scalarFn(([a, b]) => {
      const x = toText(a ?? null);
      if (isError(x)) return x;
      const y = toText(b ?? null);
      return isError(y) ? y : x === y;
    }),
  });
}
