import { describe, expect, it } from 'vitest';
import {
  compareScalars,
  formatGeneral,
  parseNumberText,
  toBoolean,
  toNumber,
  toText,
} from './coerce';
import { parseCriteria } from './criteria';
import { Errors } from './types';

describe('parseNumberText', () => {
  it('parses plain, grouped, currency, percent and negative forms', () => {
    expect(parseNumberText(' 42 ')).toBe(42);
    expect(parseNumberText('1,234.5')).toBe(1234.5);
    expect(parseNumberText('$1,000')).toBe(1000);
    expect(parseNumberText('-$5')).toBe(-5);
    expect(parseNumberText('(12)')).toBe(-12);
    expect(parseNumberText('50%')).toBe(0.5);
    expect(parseNumberText('1e3')).toBe(1000);
    expect(parseNumberText('.5')).toBe(0.5);
  });

  it('parses dates and times', () => {
    expect(parseNumberText('2024-03-05')).toBe(45356);
    expect(parseNumberText('3/5/2024')).toBe(45356);
    expect(parseNumberText('5-Mar-2024')).toBe(45356);
    expect(parseNumberText('March 5, 2024')).toBe(45356);
    expect(parseNumberText('12:00')).toBe(0.5);
    expect(parseNumberText('6:00 PM')).toBe(0.75);
    expect(parseNumberText('2024-03-05 06:00')).toBe(45356.25);
  });

  it('rejects non-numbers', () => {
    for (const s of ['', 'abc', '1,23', '1.2.3', '2024-02-30', '$', '12:75']) {
      expect(parseNumberText(s)).toBeUndefined();
    }
  });
});

describe('coercion', () => {
  it('converts to numbers', () => {
    expect(toNumber(null)).toBe(0);
    expect(toNumber(true)).toBe(1);
    expect(toNumber('3')).toBe(3);
    expect(toNumber('x')).toBe(Errors.VALUE);
    expect(toNumber(Errors.NA)).toBe(Errors.NA);
  });

  it('converts to text', () => {
    expect(toText(null)).toBe('');
    expect(toText(false)).toBe('FALSE');
    expect(toText(0.1 + 0.2)).toBe('0.3');
    expect(toText(Errors.DIV0)).toBe(Errors.DIV0);
  });

  it('converts to booleans', () => {
    expect(toBoolean(0)).toBe(false);
    expect(toBoolean(-2)).toBe(true);
    expect(toBoolean('true')).toBe(true);
    expect(toBoolean('FALSE')).toBe(false);
    expect(toBoolean('yes')).toBe(Errors.VALUE);
    expect(toBoolean(null)).toBe(false);
  });

  it('formats numbers like General format', () => {
    expect(formatGeneral(123)).toBe('123');
    expect(formatGeneral(-1.5)).toBe('-1.5');
    expect(formatGeneral(1 / 3)).toBe('0.333333333333333');
    expect(formatGeneral(123456789012345)).toBe('123456789012345');
    expect(formatGeneral(1e15)).toBe('1E+15');
    expect(formatGeneral(1.5e-10)).toBe('1.5E-10');
    expect(formatGeneral(0.00001)).toBe('0.00001');
  });
});

describe('compareScalars', () => {
  it('orders numbers < text < booleans', () => {
    expect(compareScalars(999, 'a')).toBe(-1);
    expect(compareScalars('z', true)).toBe(-1);
    expect(compareScalars(false, 0)).toBe(1);
  });

  it('compares text case-insensitively', () => {
    expect(compareScalars('abc', 'ABC')).toBe(0);
    expect(compareScalars('apple', 'Banana')).toBe(-1);
  });

  it('treats blank as the other side’s empty value', () => {
    expect(compareScalars(null, 0)).toBe(0);
    expect(compareScalars(null, '')).toBe(0);
    expect(compareScalars(null, false)).toBe(0);
    expect(compareScalars(null, -1)).toBe(1);
    expect(compareScalars(null, null)).toBe(0);
  });
});

describe('parseCriteria', () => {
  const test = (
    c: Parameters<typeof parseCriteria>[0],
    values: Parameters<ReturnType<typeof parseCriteria>>[0][],
  ) => values.map(parseCriteria(c));

  it('matches numbers, including numeric text', () => {
    expect(test(5, [5, '5', 6, null])).toEqual([true, true, false, false]);
    expect(test('>=5', [4, 5, 6, '7'])).toEqual([false, true, true, false]);
    expect(test('<>5', [5, 4, 'a', null])).toEqual([false, true, true, true]);
  });

  it('matches text with wildcards, case-insensitively', () => {
    expect(test('a*', ['apple', 'Avocado', 'banana', 1])).toEqual([true, true, false, false]);
    expect(test('?b', ['ab', 'abc'])).toEqual([true, false]);
    expect(test('~*', ['*', 'x'])).toEqual([true, false]);
    expect(test('<>a*', ['apple', 'pear', null])).toEqual([false, true, true]);
    expect(test('>m', ['n', 'a', 5])).toEqual([true, false, false]);
  });

  it('matches blanks, booleans and errors', () => {
    expect(test('', [null, '', 'x'])).toEqual([true, true, false]);
    expect(test('<>', [null, '', 'x'])).toEqual([false, false, true]);
    expect(test(true, [true, 1, false])).toEqual([true, false, false]);
    expect(test('=FALSE', [false, 0])).toEqual([true, false]);
    expect(test('#N/A', [Errors.NA, Errors.REF])).toEqual([true, false]);
  });
});
