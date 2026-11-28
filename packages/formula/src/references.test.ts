import { describe, expect, it } from 'vitest';
import { formatFormula } from './format';
import { parse } from './parser';
import {
  collectReferences,
  shiftReferences,
  translateReferences,
  type StructuralChange,
} from './references';

const shift = (f: string, change: StructuralChange, sheet = 'Sheet1') =>
  formatFormula(shiftReferences(parse(f), change, sheet));

const rows = (at: number, count: number, sheet = 'Sheet1'): StructuralChange => ({
  sheet,
  axis: 'row',
  at,
  count,
});
const cols = (at: number, count: number): StructuralChange => ({
  sheet: 'Sheet1',
  axis: 'col',
  at,
  count,
});

describe('shiftReferences', () => {
  it('moves references at or below inserted rows, absolute or not', () => {
    expect(shift('A1+A5+$A$5', rows(2, 2))).toBe('A1+A7+$A$7');
    expect(shift('A3', rows(2, 1))).toBe('A4');
  });

  it('grows ranges that span the insertion point', () => {
    expect(shift('SUM(A1:A10)', rows(4, 3))).toBe('SUM(A1:A13)');
    expect(shift('SUM(A5:A10)', rows(4, 3))).toBe('SUM(A8:A13)');
    expect(shift('SUM(A1:A4)', rows(4, 3))).toBe('SUM(A1:A4)');
  });

  it('turns references to deleted rows into #REF!', () => {
    expect(shift('A3*2', rows(2, -1))).toBe('#REF!*2');
    expect(shift('A5', rows(2, -2))).toBe('A3');
  });

  it('shrinks ranges when part of them is deleted', () => {
    expect(shift('SUM(A1:A10)', rows(2, -3))).toBe('SUM(A1:A7)');
    expect(shift('SUM(A3:A10)', rows(0, -4))).toBe('SUM(A1:A6)');
    expect(shift('SUM(A3:A4)', rows(2, -2))).toBe('SUM(#REF!)');
  });

  it('handles columns and leaves whole-column refs alone for row changes', () => {
    expect(shift('B1+C:C', cols(1, 1))).toBe('C1+D:D');
    expect(shift('SUM(A:A)+SUM(2:3)', rows(0, 1))).toBe('SUM(A:A)+SUM(3:4)');
    expect(shift('D1', cols(1, -2))).toBe('B1');
  });

  it('only touches references to the changed sheet', () => {
    expect(shift('A5+Other!A5', rows(0, 1))).toBe('A6+Other!A5');
    expect(shift('A5+Sheet1!A5', rows(0, 1), 'Other')).toBe('A5+Sheet1!A6');
    expect(shift('sheet1!A5', rows(0, 1))).toBe('sheet1!A6');
  });
});

describe('translateReferences', () => {
  const move = (f: string, r: number, c: number) =>
    formatFormula(translateReferences(parse(f), r, c));

  it('moves relative parts and keeps absolute ones', () => {
    expect(move('A1+$B$2+C$3+$D4', 1, 1)).toBe('B2+$B$2+D$3+$D5');
    expect(move('SUM(A1:A3)', 2, 0)).toBe('SUM(A3:A5)');
    expect(move('SUM(A:A)', 5, 1)).toBe('SUM(B:B)');
  });

  it('gives #REF! when pushed off the grid', () => {
    expect(move('A1', -1, 0)).toBe('#REF!');
  });
});

describe('collectReferences', () => {
  it('finds areas, names and functions', () => {
    const refs = collectReferences(parse('SUM(A1:B2,Other!C3)+Rate+A:A'), 'Main');
    expect(refs.areas).toEqual([
      { sheet: 'Main', top: 0, left: 0, bottom: 1, right: 1 },
      { sheet: 'Other', top: 2, left: 2, bottom: 2, right: 2 },
      { sheet: 'Main', top: 0, left: 0, bottom: 1_048_575, right: 0 },
    ]);
    expect(refs.names).toEqual(['Rate']);
    expect(refs.functions).toEqual(['SUM']);
  });
});
