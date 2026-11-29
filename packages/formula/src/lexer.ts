import { MAX_COLS, MAX_ROWS, lettersToColumn } from './address';
import type { NodeOf, RefPart } from './ast';
import { ERROR_CODES, type ErrorCode } from './types';

export type Token =
  | { type: 'number'; pos: number; value: number }
  | { type: 'string'; pos: number; value: string }
  | { type: 'error'; pos: number; code: ErrorCode }
  | { type: 'ref'; pos: number; node: NodeOf<'ref'> | NodeOf<'range'> | NodeOf<'error'> }
  | { type: 'func'; pos: number; name: string }
  | { type: 'ident'; pos: number; name: string }
  | { type: 'op'; pos: number; op: string }
  | { type: '(' | ')' | ',' | ';' | '{' | '}' | 'eof'; pos: number };

/** Thrown for malformed formulas. `pos` is the offset in the source text. */
export class FormulaParseError extends Error {
  constructor(
    message: string,
    readonly pos: number,
  ) {
    super(message);
    this.name = 'FormulaParseError';
  }
}

const CELL = /(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?::(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7}))?/y;
const COLS = /(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})/y;
const ROWS = /(\$?)(\d{1,7}):(\$?)(\d{1,7})/y;
const NUMBER = /(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?/y;
const IDENT = /[A-Za-z_\\À-￿][\w.À-￿]*/y;
const QUOTED_SHEET = /'((?:[^']|'')+)'!/y;
const PLAIN_SHEET = /([\w.À-￿]+)!/y;
const OPS = ['<=', '>=', '<>', '+', '-', '*', '/', '^', '&', '=', '<', '>', '%', ':'];
const ERRORS_BY_LENGTH = [...ERROR_CODES].sort((a, b) => b.length - a.length);

function match(re: RegExp, src: string, pos: number): RegExpExecArray | null {
  re.lastIndex = pos;
  return re.exec(src);
}

/** A reference must not run straight into more identifier characters or a call. */
function boundaryOk(src: string, end: number): boolean {
  const ch = src[end];
  return ch === undefined || !/[\w.(!À-￿]/.test(ch);
}

function part(dollar: string | undefined, index: number): RefPart {
  return { index, abs: dollar === '$' };
}

function pair(a: RefPart, b: RefPart): [RefPart, RefPart] {
  return a.index <= b.index ? [a, b] : [b, a];
}

function col(letters: string | undefined): number {
  const c = lettersToColumn(letters ?? '');
  return c >= 0 && c < MAX_COLS ? c : -1;
}

function row(digits: string | undefined): number {
  const r = Number(digits) - 1;
  return r >= 0 && r < MAX_ROWS ? r : -1;
}

/** Tries to read a reference (cell, range, whole rows/columns) at `pos`. */
function readReference(
  src: string,
  pos: number,
  sheet: string | undefined,
): { node: NodeOf<'ref'> | NodeOf<'range'>; end: number } | undefined {
  const withSheet = <T extends object>(n: T): T => (sheet === undefined ? n : { ...n, sheet });
  let m = match(CELL, src, pos);
  if (m && boundaryOk(src, CELL.lastIndex)) {
    const c1 = col(m[2]);
    const r1 = row(m[4]);
    if (c1 >= 0 && r1 >= 0) {
      if (m[6] === undefined) {
        const node = withSheet({ type: 'ref' as const, row: part(m[3], r1), col: part(m[1], c1) });
        return { node, end: CELL.lastIndex };
      }
      const c2 = col(m[6]);
      const r2 = row(m[8]);
      if (c2 >= 0 && r2 >= 0) {
        const node = withSheet({
          type: 'range' as const,
          rows: pair(part(m[3], r1), part(m[7], r2)),
          cols: pair(part(m[1], c1), part(m[5], c2)),
        });
        return { node, end: CELL.lastIndex };
      }
    }
  }
  m = match(COLS, src, pos);
  if (m && boundaryOk(src, COLS.lastIndex)) {
    const c1 = col(m[2]);
    const c2 = col(m[4]);
    if (c1 >= 0 && c2 >= 0) {
      const node = withSheet({
        type: 'range' as const,
        cols: pair(part(m[1], c1), part(m[3], c2)),
      });
      return { node, end: COLS.lastIndex };
    }
  }
  m = match(ROWS, src, pos);
  if (m && boundaryOk(src, ROWS.lastIndex)) {
    const r1 = row(m[2]);
    const r2 = row(m[4]);
    if (r1 >= 0 && r2 >= 0) {
      const node = withSheet({
        type: 'range' as const,
        rows: pair(part(m[1], r1), part(m[3], r2)),
      });
      return { node, end: ROWS.lastIndex };
    }
  }
  return undefined;
}

function readError(src: string, pos: number): { code: ErrorCode; end: number } | undefined {
  const upper = src.slice(pos, pos + 8).toUpperCase();
  const code = ERRORS_BY_LENGTH.find((c) => upper.startsWith(c));
  return code ? { code, end: pos + code.length } : undefined;
}

/** Splits formula text (without the leading `=`) into tokens. */
export function tokenize(src: string): Token[] {
  const tokens: Token[] = [];
  let pos = 0;
  while (pos < src.length) {
    const ch = src[pos]!;
    if (/\s/.test(ch)) {
      pos++;
      continue;
    }
    const start = pos;

    if (ch === '"') {
      let value = '';
      pos++;
      for (;;) {
        if (pos >= src.length) throw new FormulaParseError('Unterminated string', start);
        const c = src[pos]!;
        if (c === '"') {
          if (src[pos + 1] === '"') {
            value += '"';
            pos += 2;
            continue;
          }
          pos++;
          break;
        }
        value += c;
        pos++;
      }
      tokens.push({ type: 'string', pos: start, value });
      continue;
    }

    if (ch === '#') {
      const e = readError(src, pos);
      const prev = tokens.at(-1);
      if (!e && prev?.type === 'ref' && prev.node.type === 'ref') {
        // Spill range operator: A1# is the whole array spilled from A1.
        tokens.push({ type: 'op', pos, op: '#' });
        pos++;
        continue;
      }
      if (!e) throw new FormulaParseError('Unknown error literal', pos);
      tokens.push({ type: 'error', pos, code: e.code });
      pos = e.end;
      continue;
    }

    // Sheet-qualified reference: Sheet1!A1, 'My Sheet'!A1:B2, Sheet1!#REF!
    const sheetMatch =
      ch === "'"
        ? match(QUOTED_SHEET, src, pos)
        : /[\w.À-￿]/.test(ch) && match(PLAIN_SHEET, src, pos);
    if (sheetMatch) {
      const sheet = (sheetMatch[1] ?? '').replace(/''/g, "'");
      const after = sheetMatch.index + sheetMatch[0].length;
      const ref = readReference(src, after, sheet);
      if (ref) {
        tokens.push({ type: 'ref', pos, node: ref.node });
        pos = ref.end;
        continue;
      }
      const e = src[after] === '#' ? readError(src, after) : undefined;
      if (e?.code === '#REF!') {
        tokens.push({ type: 'ref', pos, node: { type: 'error', code: '#REF!' } });
        pos = e.end;
        continue;
      }
      throw new FormulaParseError('Expected a reference after sheet name', after);
    }
    if (ch === "'") throw new FormulaParseError('Unexpected quote', pos);

    const ref = readReference(src, pos, undefined);
    if (ref) {
      tokens.push({ type: 'ref', pos, node: ref.node });
      pos = ref.end;
      continue;
    }

    const num = /[\d.]/.test(ch) ? match(NUMBER, src, pos) : null;
    if (num) {
      tokens.push({ type: 'number', pos, value: Number(num[0]) });
      pos = NUMBER.lastIndex;
      continue;
    }

    const ident = match(IDENT, src, pos);
    if (ident) {
      pos = IDENT.lastIndex;
      const name = ident[0];
      if (src[pos] === '(') tokens.push({ type: 'func', pos: start, name });
      else tokens.push({ type: 'ident', pos: start, name });
      continue;
    }

    if ('(),;{}'.includes(ch)) {
      tokens.push({ type: ch as '(' | ')' | ',' | ';' | '{' | '}', pos });
      pos++;
      continue;
    }

    const op = OPS.find((o) => src.startsWith(o, pos));
    if (op) {
      tokens.push({ type: 'op', pos, op });
      pos += op.length;
      continue;
    }
    throw new FormulaParseError(`Unexpected character '${ch}'`, pos);
  }
  tokens.push({ type: 'eof', pos });
  return tokens;
}
