import { describe, expect, it } from 'vitest';
import { createContext, evaluate, evaluateFormula } from './evaluator';
import { parse } from './parser';
import { calcShow as c } from './testing';
import { Errors, RangeRef, type CellSource, type Scalar } from './types';

/** A minimal CellSource backed by a plain object, to show the engine has no Workbook dependency. */
function objectSource(
  cells: Record<string, Scalar>,
  names: Record<string, string> = {},
): CellSource {
  return {
    getValue: (sheet, row, col) => cells[`${sheet}!${row},${col}`] ?? null,
    hasSheet: (sheet) => sheet === 'Sheet1' || sheet === 'Other',
    getName: (name) => names[name.toUpperCase()],
  };
}

describe('evaluate over a custom CellSource', () => {
  const source = objectSource(
    { 'Sheet1!0,0': 2, 'Sheet1!1,0': 3, 'Other!0,0': 'hi' },
    { TWO: 'Sheet1!$A$1' },
  );

  it('reads cells, other sheets and names', () => {
    expect(evaluateFormula('=A1*A2', source)).toBe(6);
    expect(evaluateFormula('=Other!A1&"!"', source)).toBe('hi!');
    expect(evaluateFormula('=TWO+1', source)).toBe(3);
    expect(evaluateFormula('=Missing!A1', source)).toBe(Errors.REF);
    expect(evaluateFormula('=Nope', source)).toBe(Errors.NAME);
  });

  it('returns references from evaluate() so callers can inspect them', () => {
    const v = evaluate(parse('A1:B3'), createContext(source));
    expect(v).toBeInstanceOf(RangeRef);
    expect((v as RangeRef).height).toBe(3);
    const joined = evaluate(parse('A1:INDEX(C1:C10,4)'), createContext(source));
    expect(joined).toMatchObject({ top: 0, left: 0, bottom: 3, right: 2 });
  });

  it('reads ranges without getRange or getBounds', () => {
    expect(evaluateFormula('=SUM(A1:A5)', source)).toBe(5);
  });

  it('uses the current cell from the context', () => {
    expect(evaluateFormula('=ROW()*100+COLUMN()', source, { row: 4, col: 2 })).toBe(503);
  });
});

describe('arithmetic and coercion', () => {
  it('coerces text, booleans and blanks in arithmetic', () => {
    expect(c('"3"+4')).toBe(7);
    expect(c('TRUE+TRUE')).toBe(2);
    expect(c('A1+1')).toBe(1);
    expect(c('"1/1/2024"+0')).toBe(45292);
    expect(c('"abc"+1')).toBe('#VALUE!');
    expect(c('+"abc"')).toBe('abc');
    expect(c('-"2"')).toBe(-2);
  });

  it('produces Excel errors for bad maths', () => {
    expect(c('1/0')).toBe('#DIV/0!');
    expect(c('0^0')).toBe('#NUM!');
    expect(c('0^-1')).toBe('#DIV/0!');
    expect(c('(-8)^(1/3)')).toBeCloseTo(-2);
    expect(c('(-4)^0.5')).toBe('#NUM!');
    expect(c('10^400')).toBe('#NUM!');
  });

  it('concatenates with text conversion', () => {
    expect(c('"a"&1.5&TRUE&A1')).toBe('a1.5TRUE');
    expect(c('1/3&""')).toBe('0.333333333333333');
  });
});

describe('comparison', () => {
  it('compares text case-insensitively', () => {
    expect(c('"abc"="ABC"')).toBe(true);
    expect(c('"a"<"B"')).toBe(true);
  });

  it('orders number < text < boolean', () => {
    expect(c('1<"a"')).toBe(true);
    expect(c('"z"<FALSE')).toBe(true);
    expect(c('TRUE>99999')).toBe(true);
    expect(c('"1"=1')).toBe(false);
  });

  it('treats blanks as zero or empty text', () => {
    expect(c('A1=0')).toBe(true);
    expect(c('A1=""')).toBe(true);
    expect(c('A1=FALSE')).toBe(true);
    expect(c('A1<1')).toBe(true);
  });
});

describe('errors', () => {
  it('propagates the left-most error', () => {
    expect(c('#N/A+#DIV/0!')).toBe('#N/A');
    expect(c('1+A1', { A1: '=1/0' })).toBe('#DIV/0!');
    expect(c('"x"&NA()')).toBe('#N/A');
    expect(c('NA()=1')).toBe('#N/A');
  });

  it('gives #NAME? for unknown functions and names', () => {
    expect(c('NOSUCHFN(1)')).toBe('#NAME?');
    expect(c('undefined_name')).toBe('#NAME?');
  });

  it('gives #VALUE! for the wrong number of arguments', () => {
    expect(c('ABS()')).toBe('#VALUE!');
    expect(c('ABS(1,2)')).toBe('#VALUE!');
  });

  it('ignores OOXML function prefixes', () => {
    expect(c('_xlfn.CONCAT("a","b")')).toBe('ab');
  });
});

describe('arrays and ranges', () => {
  it('broadcasts operators over arrays and ranges', () => {
    expect(c('SUM({1,2,3}*2)')).toBe(12);
    expect(c('SUM(A1:A3*B1:B3)', { A1: 1, A2: 2, A3: 3, B1: 4, B2: 5, B3: 6 })).toBe(32);
    expect(c('SUM({1;2}*{10,20})')).toBe(90);
    expect(c('SUM(-{1,2})')).toBe(-3);
    expect(c('SUM({10,20}%)')).toBeCloseTo(0.3);
  });

  it('fills mismatched shapes with #N/A', () => {
    expect(c('SUM({1,2,3}+{1,2})')).toBe('#N/A');
  });

  it('shows the top-left value of an array result', () => {
    expect(c('{7,8;9,10}')).toBe(7);
    expect(c('A1:A2', { A1: 'x', A2: 'y' })).toBe('x');
  });

  it('supports whole column and row references', () => {
    const cells = { A1: 1, A2: 2, A9: 3, C1: 10, D1: 20 };
    expect(c('SUM(A:A)', cells)).toBe(6);
    expect(c('SUM(1:1)', cells)).toBe(31);
  });

  it('evaluates array constants with mixed types', () => {
    expect(c('COUNTA({1,"a";TRUE,#N/A})')).toBe(4);
    expect(c('ROWS({1,2;3,4;5,6})')).toBe(3);
  });
});
