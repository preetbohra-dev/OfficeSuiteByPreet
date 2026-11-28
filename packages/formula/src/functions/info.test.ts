import { describe, expect, it } from 'vitest';
import { calcShow as c } from '../testing';

const cells = { A1: 1, A2: 'x', A3: true, A4: '=1/0', A5: '=NA()', A6: '=""' };

describe('IS functions', () => {
  it('ISBLANK is true only for empty cells', () => {
    expect(c('ISBLANK(B1)', cells)).toBe(true);
    expect(c('ISBLANK(A6)', cells)).toBe(false);
    expect(c('ISBLANK("")')).toBe(false);
  });

  it('type checks', () => {
    expect(c('ISNUMBER(A1)', cells)).toBe(true);
    expect(c('ISNUMBER("1")')).toBe(false);
    expect(c('ISTEXT(A2)', cells)).toBe(true);
    expect(c('ISTEXT(A1)', cells)).toBe(false);
    expect(c('ISNONTEXT(A1)', cells)).toBe(true);
    expect(c('ISLOGICAL(A3)', cells)).toBe(true);
    expect(c('ISLOGICAL(1)')).toBe(false);
  });

  it('error checks', () => {
    expect(c('ISERROR(A4)', cells)).toBe(true);
    expect(c('ISERROR(A1)', cells)).toBe(false);
    expect(c('ISERR(A4)', cells)).toBe(true);
    expect(c('ISERR(A5)', cells)).toBe(false);
    expect(c('ISNA(A5)', cells)).toBe(true);
    expect(c('ISNA(A4)', cells)).toBe(false);
  });

  it('work element-wise', () => {
    expect(c('SUM(ISNUMBER(A1:A6)*1)', cells)).toBe(1);
  });

  it('NA returns #N/A', () => {
    expect(c('NA()')).toBe('#N/A');
  });
});
