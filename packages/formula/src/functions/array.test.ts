import { describe, expect, it } from 'vitest';
import { formatFormula } from '../format';
import { parse } from '../parser';
import { calcShow as c, testWorkbook } from '../testing';
import type { Workbook } from '../workbook';

/** Values of a rectangle, errors as their codes. */
function grid(wb: Workbook, top: string, rows: number, cols: number): unknown[][] {
  const a = /^([A-Z]+)(\d+)$/.exec(top)!;
  const col0 = a[1]!.charCodeAt(0) - 65;
  const row0 = Number(a[2]) - 1;
  return Array.from({ length: rows }, (_, r) =>
    Array.from({ length: cols }, (_, k) => {
      const v = wb.getValue('Sheet1', row0 + r, col0 + k);
      return v !== null && typeof v === 'object' ? v.code : v;
    }),
  );
}

describe('spilling', () => {
  it('spills an array formula into the cells below and beside it', () => {
    const wb = testWorkbook({ A1: '=SEQUENCE(2,3)' });
    expect(grid(wb, 'A1', 3, 4)).toEqual([
      [1, 2, 3, null],
      [4, 5, 6, null],
      [null, null, null, null],
    ]);
    expect(wb.getSpillAnchor('Sheet1', 1, 2)).toEqual({ row: 0, col: 0 });
    expect(wb.getSpillAnchor('Sheet1', 0, 0)).toBeUndefined();
    expect(wb.getFormula('Sheet1', 1, 1)).toBeUndefined();
  });

  it('spills ranges and array arithmetic, with blanks as 0', () => {
    const wb = testWorkbook({ A1: 1, A3: 3, B1: '=A1:A3*10', C1: '={1,2;3,4}' });
    expect(grid(wb, 'B1', 3, 1)).toEqual([[10], [0], [30]]);
    expect(grid(wb, 'C1', 2, 2)).toEqual([
      [1, 2],
      [3, 4],
    ]);
  });

  it('shows #SPILL! while a cell is in the way, and spills again once it is cleared', () => {
    const wb = testWorkbook({ A1: '=SEQUENCE(3)', A3: 'x' });
    expect(grid(wb, 'A1', 3, 1)).toEqual([['#SPILL!'], [null], ['x']]);
    wb.set('A3', null);
    expect(grid(wb, 'A1', 3, 1)).toEqual([[1], [2], [3]]);
    wb.set('A2', 'typed');
    expect(grid(wb, 'A1', 3, 1)).toEqual([['#SPILL!'], ['typed'], [null]]);
    wb.set('A2', '=1+1');
    expect(wb.get('A1')).toMatchObject({ code: '#SPILL!' });
  });

  it('ignores clearing a spilled cell, and removes the spill with its formula', () => {
    const wb = testWorkbook({ A1: '=SEQUENCE(3)' });
    wb.set('A2', null);
    expect(grid(wb, 'A1', 3, 1)).toEqual([[1], [2], [3]]);
    wb.set('A1', 5);
    expect(grid(wb, 'A1', 3, 1)).toEqual([[5], [null], [null]]);
  });

  it('grows and shrinks with its inputs, updating formulas that read the spill', () => {
    const wb = testWorkbook({ B1: 2, A1: '=SEQUENCE(B1)', C1: '=SUM(A1:A5)', D1: '=A2' });
    expect(wb.get('C1')).toBe(3);
    wb.set('B1', 4);
    expect(wb.get('C1')).toBe(10);
    expect(wb.get('D1')).toBe(2);
    wb.set('B1', 1);
    expect(grid(wb, 'A1', 4, 1)).toEqual([[1], [null], [null], [null]]);
    expect(wb.get('C1')).toBe(1);
    expect(wb.get('D1')).toBe(0);
  });

  it('refers to the whole spill with A1#, following it as it resizes', () => {
    const wb = testWorkbook({ B1: 3, A1: '=SEQUENCE(B1)', C1: '=SUM(A1#)', D1: '=ROWS(A1#)' });
    expect([wb.get('C1'), wb.get('D1')]).toEqual([6, 3]);
    wb.set('B1', 5);
    expect([wb.get('C1'), wb.get('D1')]).toEqual([15, 5]);
    wb.set('E1', '=ROWS(ANCHORARRAY(A1))');
    expect(wb.get('E1')).toBe(5);
    expect(c('SUM(A1#)', { A1: 4 })).toBe('#REF!');
    expect(formatFormula(parse('SUM(A1#)'))).toBe('SUM(A1#)');
    expect(formatFormula(parse('Sheet2!$B$3#'))).toBe('Sheet2!$B$3#');
  });

  it('blocks a spill that would run off the sheet, and keeps spills through row inserts', () => {
    const wb = testWorkbook();
    wb.setCell('Sheet1', 1_048_575, 0, '=SEQUENCE(2)');
    expect(wb.getValue('Sheet1', 1_048_575, 0)).toMatchObject({ code: '#SPILL!' });
    const wb2 = testWorkbook({ A1: '=SEQUENCE(2)' });
    wb2.insertRows('Sheet1', 0);
    expect(grid(wb2, 'A1', 3, 1)).toEqual([[null], [1], [2]]);
  });
});

describe('OFFSET and INDIRECT', () => {
  const data = { A1: 1, A2: 2, A3: 3, B1: 10, B2: 20, B3: 30 };

  it('OFFSET moves and resizes a reference', () => {
    expect(c('OFFSET(A1,1,1)', data)).toBe(20);
    expect(c('SUM(OFFSET(A1,0,0,3))', data)).toBe(6);
    expect(c('SUM(OFFSET(A1,1,0,2,2))', data)).toBe(55);
    expect(c('SUM(OFFSET(B3,-2,-1,1,2))', data)).toBe(11);
  });

  it('OFFSET rejects non-references and areas off the sheet', () => {
    expect(c('OFFSET(5,1,1)', data)).toBe('#VALUE!');
    expect(c('OFFSET(A1,-1,0)', data)).toBe('#REF!');
    expect(c('OFFSET(A1,0,0,0)', data)).toBe('#REF!');
    expect(c('OFFSET(A1,"x",0)', data)).toBe('#VALUE!');
  });

  it('INDIRECT reads A1 and R1C1 text, names and other sheets', () => {
    expect(c('INDIRECT("B2")', data)).toBe(20);
    expect(c('INDIRECT("A"&3)', data)).toBe(3);
    expect(c('SUM(INDIRECT("A1:B2"))', data)).toBe(33);
    expect(c('INDIRECT("R2C2",FALSE)', data)).toBe(20);
    expect(c('SUM(INDIRECT("R1C1:R3C1",FALSE))', data)).toBe(6);
    expect(c('INDIRECT("R[-1]C",FALSE)', data, 'A3')).toBe(2);
    const wb = testWorkbook({ ...data, 'Sheet2!C5': 'far' });
    wb.defineName('Tens', 'Sheet1!$B$1:$B$3');
    wb.set('D1', '=INDIRECT("Sheet2!C5")');
    wb.set('D2', '=SUM(INDIRECT("Tens"))');
    expect([wb.get('D1'), wb.get('D2')]).toEqual(['far', 60]);
  });

  it('INDIRECT gives #REF! for text that is not a reference', () => {
    expect(c('INDIRECT("1+1")', data)).toBe('#REF!');
    expect(c('INDIRECT("")', data)).toBe('#REF!');
    expect(c('INDIRECT("nope!!")', data)).toBe('#REF!');
    expect(c('INDIRECT("NoSuchSheet!A1")', data)).toBe('#REF!');
    expect(c('INDIRECT(42)', data)).toBe('#REF!');
    expect(c('INDIRECT("ZZZZ1")', data)).toBe('#REF!');
  });

  it('recalculates when a cell reached through OFFSET or INDIRECT changes', () => {
    const wb = testWorkbook({ A1: 1, A2: 2, B1: '=A1*5', C1: '=INDIRECT("B1")+OFFSET(A1,1,0)' });
    expect(wb.get('C1')).toBe(7);
    wb.set('A1', 10);
    expect(wb.get('C1')).toBe(52);
    wb.set('A2', 0);
    expect(wb.get('C1')).toBe(50);
  });

  it('reports a circular reference built at run time', () => {
    const wb = testWorkbook({ A1: '=INDIRECT("A1")+1' });
    expect(wb.get('A1')).toMatchObject({ code: '#REF!' });
    expect(wb.circularCells).toEqual(['Sheet1!A1']);
  });
});

describe('dynamic array functions', () => {
  const fruit = { A1: 'pear', A2: 'Apple', A3: 'fig', A4: 'apple', B1: 3, B2: 1, B3: 2, B4: 5 };

  it('SEQUENCE counts with a start and step, and rejects empty or huge sizes', () => {
    const wb = testWorkbook({ A1: '=SEQUENCE(1,4,10,-2)' });
    expect(grid(wb, 'A1', 1, 4)).toEqual([[10, 8, 6, 4]]);
    expect(c('SEQUENCE(0)')).toBe('#CALC!');
    expect(c('SEQUENCE(-1,2)')).toBe('#CALC!');
    expect(c('SEQUENCE(100000,1000)')).toBe('#NUM!');
    expect(c('SEQUENCE("a")')).toBe('#VALUE!');
  });

  it('TRANSPOSE swaps rows and columns', () => {
    const wb = testWorkbook({ A1: 1, B1: 2, C1: 3, A2: '=TRANSPOSE(A1:C1)' });
    expect(grid(wb, 'A2', 3, 1)).toEqual([[1], [2], [3]]);
  });

  it('SORT orders rows by a column, either way, stably', () => {
    const wb = testWorkbook({ ...fruit, D1: '=SORT(A1:B4)', G1: '=SORT(A1:B4,2,-1)' });
    expect(grid(wb, 'D1', 4, 2)).toEqual([
      ['Apple', 1],
      ['apple', 5],
      ['fig', 2],
      ['pear', 3],
    ]);
    expect(grid(wb, 'G1', 4, 1)).toEqual([['apple'], ['pear'], ['fig'], ['Apple']]);
    expect(c('SORT(A1:B4,3)', fruit)).toBe('#VALUE!');
    expect(c('SORT(A1:B4,1,0)', fruit)).toBe('#VALUE!');
  });

  it('FILTER keeps matching rows, with a fallback when none match', () => {
    const wb = testWorkbook({ ...fruit, D1: '=FILTER(A1:A4,B1:B4>2)' });
    expect(grid(wb, 'D1', 3, 1)).toEqual([['pear'], ['apple'], [null]]);
    expect(c('FILTER(A1:A4,B1:B4>9,"none")', fruit)).toBe('none');
    expect(c('FILTER(A1:A4,B1:B4>9)', fruit)).toBe('#CALC!');
    expect(c('FILTER(A1:A4,B1:B2>1)', fruit)).toBe('#VALUE!');
    expect(c('FILTER(A1:A4,A1:A4)', fruit)).toBe('#VALUE!');
  });

  it('UNIQUE drops repeats case-insensitively, or keeps values seen once', () => {
    const wb = testWorkbook({ ...fruit, D1: '=UNIQUE(A1:A4)', E1: '=UNIQUE(A1:A4,,TRUE)' });
    expect(grid(wb, 'D1', 4, 1)).toEqual([['pear'], ['Apple'], ['fig'], [null]]);
    expect(grid(wb, 'E1', 3, 1)).toEqual([['pear'], ['fig'], [null]]);
    expect(c('UNIQUE({1;1},,TRUE)')).toBe('#CALC!');
  });
});
