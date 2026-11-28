import { describe, expect, it } from 'vitest';
import { calcShow as c } from '../testing';

const nums = { A1: 2, A2: 4, A3: 4, A4: 4, A5: 5, A6: 5, A7: 7, A8: 9, A9: 'x', A10: null };

const sales = {
  A1: 'Region',
  B1: 'Rep',
  C1: 'Amount',
  A2: 'East',
  B2: 'Ann',
  C2: 100,
  A3: 'West',
  B3: 'Bob',
  C3: 200,
  A4: 'East',
  B4: 'Bob',
  C4: 300,
  A5: 'east',
  B5: 'Cy',
  C5: 400,
  A6: 'North',
  B6: 'Ann',
  C6: 'n/a',
};

describe('averages and extremes', () => {
  it('AVERAGE ignores text in ranges and divides by count', () => {
    expect(c('AVERAGE(A1:A10)', nums)).toBe(5);
    expect(c('AVERAGE(1,"3",TRUE)')).toBeCloseTo(5 / 3);
    expect(c('AVERAGE(A9:A10)', nums)).toBe('#DIV/0!');
  });

  it('MIN and MAX return 0 when there are no numbers', () => {
    expect(c('MIN(A1:A10)', nums)).toBe(2);
    expect(c('MAX(A1:A10,10)', nums)).toBe(10);
    expect(c('MIN(A9:A10)', nums)).toBe(0);
    expect(c('MAX(-1,-5)')).toBe(-1);
  });

  it('MEDIAN and MODE', () => {
    expect(c('MEDIAN(A1:A8)', nums)).toBe(4.5);
    expect(c('MEDIAN(3,1,2)')).toBe(2);
    expect(c('MODE(A1:A8)', nums)).toBe(4);
    expect(c('MODE.SNGL(1,2,2,3,3)')).toBe(2);
    expect(c('MODE(1,2,3)')).toBe('#N/A');
  });

  it('LARGE and SMALL', () => {
    expect(c('LARGE(A1:A8,2)', nums)).toBe(7);
    expect(c('SMALL(A1:A8,1)', nums)).toBe(2);
    expect(c('SMALL(A1:A8,20)', nums)).toBe('#NUM!');
  });
});

describe('spread', () => {
  it('population and sample standard deviation', () => {
    expect(c('STDEV.P(A1:A8)', nums)).toBe(2);
    expect(c('STDEVP(A1:A8)', nums)).toBe(2);
    expect(c('STDEV.S(A1:A8)', nums)).toBeCloseTo(2.13809, 4);
    expect(c('STDEV(A1:A8)', nums)).toBeCloseTo(2.13809, 4);
    expect(c('STDEV.S(1)')).toBe('#DIV/0!');
  });

  it('population and sample variance', () => {
    expect(c('VAR.P(A1:A8)', nums)).toBe(4);
    expect(c('VARP(A1:A8)', nums)).toBe(4);
    expect(c('VAR.S(A1:A8)', nums)).toBeCloseTo(32 / 7);
    expect(c('VAR(1,2,3,4)')).toBeCloseTo(1.666667, 5);
  });
});

describe('counting', () => {
  it('COUNT counts numbers; direct numeric text and booleans count too', () => {
    expect(c('COUNT(A1:A10)', nums)).toBe(8);
    expect(c('COUNT(1,"2","x",TRUE,#N/A)')).toBe(3);
    expect(c('COUNT(B1:B3)', { B1: true, B2: '5', B3: '=1/0' })).toBe(0);
  });

  it('COUNTA counts everything non-empty', () => {
    expect(c('COUNTA(A1:A10)', nums)).toBe(9);
    expect(c('COUNTA(B1:B3)', { B1: '=""', B2: '=1/0' })).toBe(2);
  });

  it('COUNTBLANK counts empty cells and empty text', () => {
    expect(c('COUNTBLANK(A1:A10)', nums)).toBe(1);
    expect(c('COUNTBLANK(B1:B3)', { B1: '=""', B2: 0 })).toBe(2);
  });
});

describe('conditional aggregates', () => {
  it('COUNTIF and COUNTIFS', () => {
    expect(c('COUNTIF(A2:A6,"east")', sales)).toBe(3);
    expect(c('COUNTIF(C2:C6,">150")', sales)).toBe(3);
    expect(c('COUNTIF(B2:B6,"?o?")', sales)).toBe(2);
    expect(c('COUNTIFS(A2:A6,"East",B2:B6,"Bob")', sales)).toBe(1);
    expect(c('COUNTIFS(A2:A6,"East",B2:B3,"Bob")', sales)).toBe('#VALUE!');
    expect(c('COUNTIFS(A2:A6,"East",B2:B6)', sales)).toBe('#VALUE!');
  });

  it('SUMIF with and without a separate sum range', () => {
    expect(c('SUMIF(A2:A6,"East",C2:C6)', sales)).toBe(800);
    expect(c('SUMIF(C2:C6,">=200")', sales)).toBe(900);
    expect(c('SUMIF(A2:A6,"East",C2)', sales)).toBe(800);
    expect(c('SUMIF(A2:A6,"North",C2:C6)', sales)).toBe(0);
    expect(c('SUMIF(A2:A3,A3,C2:C3)', sales)).toBe(200);
  });

  it('SUMIFS requires every criterion', () => {
    expect(c('SUMIFS(C2:C6,A2:A6,"East",C2:C6,">150")', sales)).toBe(700);
    expect(c('SUMIFS(C2:C6,A2:A6,"<>East")', sales)).toBe(200);
    expect(c('SUMIFS(C2:C5,A2:A6,"East")', sales)).toBe('#VALUE!');
  });

  it('AVERAGEIF and AVERAGEIFS', () => {
    expect(c('AVERAGEIF(A2:A6,"East",C2:C6)', sales)).toBe(800 / 3);
    expect(c('AVERAGEIF(A2:A6,"South",C2:C6)', sales)).toBe('#DIV/0!');
    expect(c('AVERAGEIFS(C2:C6,B2:B6,"Bob")', sales)).toBe(250);
  });

  it('MINIFS and MAXIFS', () => {
    expect(c('MINIFS(C2:C6,A2:A6,"East")', sales)).toBe(100);
    expect(c('MAXIFS(C2:C6,A2:A6,"East")', sales)).toBe(400);
    expect(c('MAXIFS(C2:C6,A2:A6,"South")', sales)).toBe(0);
  });

  it('propagates errors from matched cells only', () => {
    const cells = { A1: 'a', A2: 'b', B1: 1, B2: '=1/0' };
    expect(c('SUMIF(A1:A2,"a",B1:B2)', cells)).toBe(1);
    expect(c('SUMIF(A1:A2,"b",B1:B2)', cells)).toBe('#DIV/0!');
  });
});
