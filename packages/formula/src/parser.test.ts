import { describe, expect, it } from 'vitest';
import { formatFormula } from './format';
import { tokenize } from './lexer';
import { FormulaParseError, parse } from './parser';
import { calcShow as c } from './testing';

describe('tokenize', () => {
  it('reads literals, operators and punctuation', () => {
    const types = tokenize('1.5e3+"a""b"&TRUE<>#N/A').map((t) => t.type);
    expect(types).toEqual(['number', 'op', 'string', 'op', 'ident', 'op', 'error', 'eof']);
    const str = tokenize('"a""b"')[0];
    expect(str).toMatchObject({ type: 'string', value: 'a"b' });
  });

  it('distinguishes functions from names and cell-like function names', () => {
    expect(tokenize('LOG10(1)')[0]).toMatchObject({ type: 'func', name: 'LOG10' });
    expect(tokenize('LOG10')[0]).toMatchObject({ type: 'ref' });
    expect(tokenize('Sales')[0]).toMatchObject({ type: 'ident', name: 'Sales' });
    expect(tokenize('STDEV.S(1)')[0]).toMatchObject({ type: 'func', name: 'STDEV.S' });
    expect(tokenize('R2D2')[0]).toMatchObject({ type: 'ident' });
  });

  it('rejects malformed input', () => {
    expect(() => tokenize('"abc')).toThrow(FormulaParseError);
    expect(() => tokenize('#FOO')).toThrow(FormulaParseError);
    expect(() => tokenize('1 ~ 2')).toThrow(FormulaParseError);
  });
});

describe('parse', () => {
  it('parses cell references with anchors', () => {
    expect(parse('$A$1')).toEqual({
      type: 'ref',
      row: { index: 0, abs: true },
      col: { index: 0, abs: true },
    });
    expect(parse('b$7')).toEqual({
      type: 'ref',
      row: { index: 6, abs: true },
      col: { index: 1, abs: false },
    });
  });

  it('parses ranges, whole columns and whole rows, normalising order', () => {
    expect(parse('B5:A1')).toMatchObject({
      type: 'range',
      rows: [{ index: 0 }, { index: 4 }],
      cols: [{ index: 0 }, { index: 1 }],
    });
    expect(parse('A:C')).toEqual({
      type: 'range',
      cols: [
        { index: 0, abs: false },
        { index: 2, abs: false },
      ],
    });
    expect(parse('$2:3')).toEqual({
      type: 'range',
      rows: [
        { index: 1, abs: true },
        { index: 2, abs: false },
      ],
    });
  });

  it('parses sheet-qualified references', () => {
    expect(parse('Sheet1!A1')).toMatchObject({ type: 'ref', sheet: 'Sheet1' });
    expect(parse("'My Sheet'!A1:B2")).toMatchObject({ type: 'range', sheet: 'My Sheet' });
    expect(parse("'It''s'!C3")).toMatchObject({ type: 'ref', sheet: "It's" });
    expect(parse('Data!A:A')).toMatchObject({ type: 'range', sheet: 'Data' });
    expect(parse('Sheet1!#REF!')).toEqual({ type: 'error', code: '#REF!' });
  });

  it('parses every error literal', () => {
    for (const code of [
      '#DIV/0!',
      '#N/A',
      '#NAME?',
      '#NULL!',
      '#NUM!',
      '#REF!',
      '#VALUE!',
      '#SPILL!',
      '#CALC!',
    ]) {
      expect(parse(code)).toEqual({ type: 'error', code });
    }
  });

  it('parses function calls including empty and missing arguments', () => {
    expect(parse('PI()')).toEqual({ type: 'call', name: 'PI', args: [] });
    expect(parse('IF(A1,,2)')).toMatchObject({
      type: 'call',
      args: [{ type: 'ref' }, { type: 'missing' }, { type: 'number', value: 2 }],
    });
    expect(parse('SUM(1,)').type).toBe('call');
  });

  it('parses array constants', () => {
    expect(parse('{1,2;3,-4}')).toEqual({
      type: 'array',
      rows: [
        [
          { type: 'number', value: 1 },
          { type: 'number', value: 2 },
        ],
        [
          { type: 'number', value: 3 },
          { type: 'number', value: -4 },
        ],
      ],
    });
    expect(() => parse('{1,2;3}')).toThrow(FormulaParseError);
    expect(() => parse('{A1}')).toThrow(FormulaParseError);
  });

  it('parses names and booleans', () => {
    expect(parse('TaxRate')).toEqual({ type: 'name', name: 'TaxRate' });
    expect(parse('true')).toEqual({ type: 'boolean', value: true });
  });

  it('accepts an optional leading =', () => {
    expect(parse('=1+2')).toEqual(parse('1+2'));
  });

  it('reports syntax errors with positions', () => {
    expect(() => parse('1+')).toThrow(/end of formula/);
    expect(() => parse('(1')).toThrow(FormulaParseError);
    expect(() => parse('SUM(1 2)')).toThrow(FormulaParseError);
    try {
      parse('1+)');
    } catch (e) {
      expect((e as FormulaParseError).pos).toBe(2);
    }
  });
});

describe('precedence', () => {
  it('binds unary minus tighter than ^', () => {
    expect(c('-2^2')).toBe(4);
    expect(c('0-2^2')).toBe(-4);
    expect(c('2^-1')).toBe(0.5);
  });

  it('evaluates ^ left to right', () => {
    expect(c('2^3^2')).toBe(64);
  });

  it('applies % before ^ and after unary minus', () => {
    expect(c('2^200%')).toBe(4);
    expect(c('-50%')).toBe(-0.5);
    expect(c('10%%')).toBeCloseTo(0.001);
  });

  it('orders arithmetic, concatenation and comparison', () => {
    expect(c('1+2*3')).toBe(7);
    expect(c('(1+2)*3')).toBe(9);
    expect(c('10-4-3')).toBe(3);
    expect(c('12/3/2')).toBe(2);
    expect(c('1+2&3')).toBe('33');
    expect(c('"a"&1+1')).toBe('a2');
    expect(c('1+1=2')).toBe(true);
    expect(c('"x"&"y"="XY"')).toBe(true);
    expect(c('1=1=TRUE')).toBe(true);
  });
});

describe('formatFormula', () => {
  const roundTrip = (f: string) => formatFormula(parse(f));

  it('round-trips formulas', () => {
    for (const f of [
      'SUM(A1:B5,$C$1)',
      "'My Sheet'!A1+Sheet2!$B2",
      'IF(A1>0,"yes","no ""quoted""")',
      '-2^2',
      '(1+2)*3',
      'A:A',
      '3:$5',
      '{1,2;3,4}',
      'IF(A1,,1)',
      '10%',
      'TaxRate*2',
      '#N/A',
      '1E+21',
      'A1:INDEX(B:B,3)',
    ]) {
      expect(roundTrip(f)).toBe(f);
    }
  });

  it('adds parentheses needed by hand-built trees', () => {
    expect(
      formatFormula({
        type: 'binary',
        op: '*',
        left: {
          type: 'binary',
          op: '+',
          left: { type: 'number', value: 1 },
          right: { type: 'number', value: 2 },
        },
        right: { type: 'number', value: 3 },
      }),
    ).toBe('(1+2)*3');
    expect(
      formatFormula({
        type: 'binary',
        op: '-',
        left: { type: 'number', value: 1 },
        right: {
          type: 'binary',
          op: '-',
          left: { type: 'number', value: 2 },
          right: { type: 'number', value: 3 },
        },
      }),
    ).toBe('1-(2-3)');
  });

  it('quotes sheet names that need it', () => {
    expect(roundTrip("'A1'!B2")).toBe("'A1'!B2");
    expect(roundTrip("'2024'!B2")).toBe("'2024'!B2");
    expect(roundTrip("'plain'!B2")).toBe('plain!B2');
  });
});
