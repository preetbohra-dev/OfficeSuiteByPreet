import { describe, expect, it } from 'vitest';
import { fromFileFormula, toFileFormula } from './fileFormula';

describe('formulas in .xlsx files', () => {
  it('adds the prefixes Excel needs for newer functions', () => {
    expect(toFileFormula('XLOOKUP(A1,B:B,C:C)')).toBe('_xlfn.XLOOKUP(A1,B:B,C:C)');
    expect(toFileFormula('SORT(FILTER(A1:A9,B1:B9>0))')).toBe(
      '_xlfn._xlws.SORT(_xlfn._xlws.FILTER(A1:A9,B1:B9>0))',
    );
    expect(toFileFormula('SUM(A1#)')).toBe('SUM(_xlfn.ANCHORARRAY(A1))');
    expect(toFileFormula('sum( A1 , 2 )')).toBe('sum( A1 , 2 )');
  });

  it('removes them when reading, leaving other text alone', () => {
    expect(fromFileFormula('_xlfn._xlws.SORT(_xlfn.UNIQUE(A1:A9))')).toBe('SORT(UNIQUE(A1:A9))');
    expect(fromFileFormula('SUM(_xlfn.ANCHORARRAY(A1))')).toBe('SUM(A1#)');
    expect(fromFileFormula('A1&"_xlfn."')).toBe('A1&"_xlfn."');
    expect(fromFileFormula('SUM(A1')).toBe('SUM(A1');
  });
});
