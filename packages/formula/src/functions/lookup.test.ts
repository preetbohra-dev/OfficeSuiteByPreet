import { describe, expect, it } from 'vitest';
import { calcShow as c } from '../testing';

// A1:C5 — a small product table sorted by id.
const table = {
  A1: 10,
  B1: 'Apple',
  C1: 1.5,
  A2: 20,
  B2: 'Banana',
  C2: 0.25,
  A3: 30,
  B3: 'Cherry',
  C3: 3,
  A4: 40,
  B4: 'Date',
  C4: 5,
  A5: 50,
  B5: 'Elder',
  C5: 7,
};

describe('VLOOKUP / HLOOKUP', () => {
  it('finds exact matches, case-insensitively and with wildcards', () => {
    expect(c('VLOOKUP(30,A1:C5,2,FALSE)', table)).toBe('Cherry');
    expect(c('VLOOKUP("cherry",B1:C5,2,FALSE)', table)).toBe(3);
    expect(c('VLOOKUP("Ba*",B1:C5,2,FALSE)', table)).toBe(0.25);
    expect(c('VLOOKUP(35,A1:C5,2,FALSE)', table)).toBe('#N/A');
    expect(c('VLOOKUP(30,A1:C5,2,)', table)).toBe('Cherry');
  });

  it('does approximate matches on sorted data by default', () => {
    expect(c('VLOOKUP(35,A1:C5,2)', table)).toBe('Cherry');
    expect(c('VLOOKUP(99,A1:C5,3,TRUE)', table)).toBe(7);
    expect(c('VLOOKUP(5,A1:C5,2)', table)).toBe('#N/A');
  });

  it('validates the column index', () => {
    expect(c('VLOOKUP(30,A1:C5,0,FALSE)', table)).toBe('#VALUE!');
    expect(c('VLOOKUP(30,A1:C5,4,FALSE)', table)).toBe('#REF!');
  });

  it('HLOOKUP searches the first row', () => {
    expect(c('HLOOKUP("b",{"a","b","c";1,2,3},2,FALSE)')).toBe(2);
    expect(c('HLOOKUP(2.5,{1,2,3;"x","y","z"},2)')).toBe('y');
  });
});

describe('INDEX / MATCH', () => {
  it('INDEX returns cells, rows and columns', () => {
    expect(c('INDEX(A1:C5,2,2)', table)).toBe('Banana');
    expect(c('INDEX(B1:B5,3)', table)).toBe('Cherry');
    expect(c('INDEX({1,2,3},2)')).toBe(2);
    expect(c('SUM(INDEX(A1:C5,0,1))', table)).toBe(150);
    expect(c('SUM(INDEX(A1:C5,2,0))', table)).toBe(20.25);
    expect(c('INDEX(A1:C5,9,1)', table)).toBe('#REF!');
    expect(c('SUM(A1:INDEX(A1:A5,3))', table)).toBe(60);
  });

  it('MATCH supports exact, ascending and descending modes', () => {
    expect(c('MATCH("Date",B1:B5,0)', table)).toBe(4);
    expect(c('MATCH("d*",B1:B5,0)', table)).toBe(4);
    expect(c('MATCH(45,A1:A5)', table)).toBe(4);
    expect(c('MATCH(45,A1:A5,1)', table)).toBe(4);
    expect(c('MATCH(25,{50,40,30,20,10},-1)')).toBe(3);
    expect(c('MATCH("zzz",B1:B5,0)', table)).toBe('#N/A');
    expect(c('MATCH(1,A1:C5,0)', table)).toBe('#N/A');
  });

  it('INDEX/MATCH together', () => {
    expect(c('INDEX(C1:C5,MATCH("Elder",B1:B5,0))', table)).toBe(7);
  });
});

describe('XLOOKUP / XMATCH / LOOKUP', () => {
  it('XLOOKUP exact match with fallback', () => {
    expect(c('XLOOKUP("Date",B1:B5,A1:A5)', table)).toBe(40);
    expect(c('XLOOKUP("Fig",B1:B5,A1:A5)', table)).toBe('#N/A');
    expect(c('XLOOKUP("Fig",B1:B5,A1:A5,"none")', table)).toBe('none');
  });

  it('XLOOKUP approximate, wildcard and reverse modes', () => {
    expect(c('XLOOKUP(35,A1:A5,B1:B5,,-1)', table)).toBe('Cherry');
    expect(c('XLOOKUP(35,A1:A5,B1:B5,,1)', table)).toBe('Date');
    expect(c('XLOOKUP("*rr*",B1:B5,A1:A5,,2)', table)).toBe(30);
    expect(c('XLOOKUP(1,{1,2,1},{"a","b","c"},,0,-1)')).toBe('c');
    expect(c('XLOOKUP(1,{1,2},{"a","b","c"})')).toBe('#VALUE!');
  });

  it('XLOOKUP returns whole rows from 2D return arrays', () => {
    expect(c('SUM(XLOOKUP(20,A1:A5,A1:C5))', table)).toBe(20.25);
  });

  it('XMATCH positions', () => {
    expect(c('XMATCH("cherry",B1:B5)', table)).toBe(3);
    expect(c('XMATCH(42,A1:A5,1)', table)).toBe(5);
    expect(c('XMATCH(42,A1:A5,-1)', table)).toBe(4);
    expect(c('XMATCH(1,{1,1,1},0,-1)')).toBe(3);
    expect(c('XMATCH(9,A1:A5)', table)).toBe('#N/A');
  });

  it('LOOKUP vector and array forms', () => {
    expect(c('LOOKUP(33,A1:A5,B1:B5)', table)).toBe('Cherry');
    expect(c('LOOKUP(33,A1:C5)', table)).toBe(3);
    expect(c('LOOKUP("b",{"a","b","c";1,2,3})')).toBe(2);
    expect(c('LOOKUP(1,A1:A5,B1:B5)', table)).toBe('#N/A');
  });
});

describe('ROW / COLUMN / ROWS / COLUMNS', () => {
  it('report positions of references and the current cell', () => {
    expect(c('ROW()', {}, 'C7')).toBe(7);
    expect(c('COLUMN()', {}, 'C7')).toBe(3);
    expect(c('ROW(B5)')).toBe(5);
    expect(c('COLUMN(D2:F9)')).toBe(4);
    expect(c('SUM(ROW(A1:A3))')).toBe(6);
    expect(c('ROW(1)')).toBe('#VALUE!');
  });

  it('report sizes of references and arrays', () => {
    expect(c('ROWS(A1:C5)')).toBe(5);
    expect(c('COLUMNS(A1:C5)')).toBe(3);
    expect(c('COLUMNS({1,2,3,4})')).toBe(4);
    expect(c('ROWS(A:A)')).toBe(1_048_576);
    expect(c('COLUMNS(5)')).toBe(1);
  });
});
