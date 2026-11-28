import { describe, expect, it } from 'vitest';
import { calcShow as c } from '../testing';

const data = { A1: 1, A2: 2, A3: 3, A4: 'text', A5: true, A6: null };

describe('SUM / PRODUCT / SUMPRODUCT', () => {
  it('SUM coerces direct arguments but only adds numbers from ranges', () => {
    expect(c('SUM(1,2,3)')).toBe(6);
    expect(c('SUM(A1:A6)', data)).toBe(6);
    expect(c('SUM("4",TRUE)')).toBe(5);
    expect(c('SUM(A4)', data)).toBe(0);
    expect(c('SUM("x")')).toBe('#VALUE!');
    expect(c('SUM(A1:A2,#N/A)', data)).toBe('#N/A');
    expect(c('SUM({1,TRUE,"2"})')).toBe(1);
    expect(c('SUM()')).toBe('#VALUE!');
  });

  it('PRODUCT multiplies', () => {
    expect(c('PRODUCT(A1:A3,4)', data)).toBe(24);
    expect(c('PRODUCT(A4)', data)).toBe(0);
  });

  it('SUMPRODUCT multiplies matching arrays, treating non-numbers as 0', () => {
    expect(c('SUMPRODUCT({1,2,3},{4,5,6})')).toBe(32);
    expect(c('SUMPRODUCT(A1:A4,A1:A4)', data)).toBe(14);
    expect(c('SUMPRODUCT({1,2},{1,2,3})')).toBe('#VALUE!');
    expect(c('SUMPRODUCT((A1:A3>1)*1,A1:A3)', data)).toBe(5);
  });
});

describe('rounding', () => {
  it('ROUND rounds half away from zero, also at negative digits', () => {
    expect(c('ROUND(2.5,0)')).toBe(3);
    expect(c('ROUND(-2.5,0)')).toBe(-3);
    expect(c('ROUND(1.005,2)')).toBe(1.01);
    expect(c('ROUND(1234.5678,-2)')).toBe(1200);
    expect(c('ROUND(2.345,1)')).toBe(2.3);
  });

  it('ROUNDUP and ROUNDDOWN round away from / toward zero', () => {
    expect(c('ROUNDUP(3.2,0)')).toBe(4);
    expect(c('ROUNDUP(-3.2,0)')).toBe(-4);
    expect(c('ROUNDUP(3.14159,3)')).toBe(3.142);
    expect(c('ROUNDDOWN(3.9,0)')).toBe(3);
    expect(c('ROUNDDOWN(-3.9,0)')).toBe(-3);
    expect(c('ROUNDDOWN(1234,-2)')).toBe(1200);
  });

  it('INT floors, TRUNC truncates', () => {
    expect(c('INT(8.9)')).toBe(8);
    expect(c('INT(-8.1)')).toBe(-9);
    expect(c('TRUNC(-8.9)')).toBe(-8);
    expect(c('TRUNC(3.14159,2)')).toBe(3.14);
  });

  it('CEILING and FLOOR round to multiples', () => {
    expect(c('CEILING(2.5,1)')).toBe(3);
    expect(c('CEILING(-2.5,-2)')).toBe(-4);
    expect(c('CEILING(-2.5,2)')).toBe(-2);
    expect(c('CEILING(1.5,0.1)')).toBe(1.5);
    expect(c('CEILING(2.5,-1)')).toBe('#NUM!');
    expect(c('FLOOR(3.7,2)')).toBe(2);
    expect(c('FLOOR(-2.5,-2)')).toBe(-2);
    expect(c('FLOOR(1.58,0.1)')).toBe(1.5);
    expect(c('FLOOR(2.5,0)')).toBe('#DIV/0!');
    expect(c('FLOOR(2.5,-2)')).toBe('#NUM!');
  });
});

describe('arithmetic functions', () => {
  it('MOD takes the sign of the divisor', () => {
    expect(c('MOD(3,2)')).toBe(1);
    expect(c('MOD(-3,2)')).toBe(1);
    expect(c('MOD(3,-2)')).toBe(-1);
    expect(c('MOD(5.5,1)')).toBe(0.5);
    expect(c('MOD(1,0)')).toBe('#DIV/0!');
  });

  it('ABS, SIGN, POWER, SQRT', () => {
    expect(c('ABS(-4)')).toBe(4);
    expect(c('SIGN(-0.1)')).toBe(-1);
    expect(c('POWER(2,10)')).toBe(1024);
    expect(c('POWER(0,0)')).toBe('#NUM!');
    expect(c('SQRT(16)')).toBe(4);
    expect(c('SQRT(-1)')).toBe('#NUM!');
    expect(c('ABS("x")')).toBe('#VALUE!');
  });

  it('EXP, LN, LOG, LOG10, PI', () => {
    expect(c('EXP(1)')).toBeCloseTo(Math.E);
    expect(c('LN(EXP(2))')).toBeCloseTo(2);
    expect(c('LN(0)')).toBe('#NUM!');
    expect(c('LOG(100)')).toBe(2);
    expect(c('LOG(8,2)')).toBeCloseTo(3);
    expect(c('LOG(8,1)')).toBe('#DIV/0!');
    expect(c('LOG10(1000)')).toBe(3);
    expect(c('LOG10(-1)')).toBe('#NUM!');
    expect(c('PI()')).toBe(Math.PI);
  });

  it('RAND and RANDBETWEEN use the injected generator', () => {
    expect(c('RAND()')).toBe(0.5);
    expect(c('RANDBETWEEN(1,10)')).toBe(6);
    expect(c('RANDBETWEEN(5,5)')).toBe(5);
    expect(c('RANDBETWEEN(10,1)')).toBe('#NUM!');
  });

  it('applies scalar functions element-wise to arrays', () => {
    expect(c('SUM(ABS({-1,-2,3}))')).toBe(6);
    expect(c('SUM(ROUND({1.4,1.6},0))')).toBe(3);
  });
});
