import { describe, expect, it } from 'vitest';
import { calcShow as c } from '../testing';

describe('joining', () => {
  it('CONCAT flattens ranges; CONCATENATE takes scalars', () => {
    expect(c('CONCAT(A1:B2)', { A1: 'a', B1: 'b', A2: 1, B2: true })).toBe('ab1TRUE');
    expect(c('CONCATENATE("x",1,"y")')).toBe('x1y');
    expect(c('CONCAT("a",#N/A)')).toBe('#N/A');
  });

  it('TEXTJOIN uses delimiters and can skip empties', () => {
    const cells = { A1: 'a', A2: null, A3: 'c' };
    expect(c('TEXTJOIN(", ",TRUE,A1:A3)', cells)).toBe('a, c');
    expect(c('TEXTJOIN("-",FALSE,A1:A3)', cells)).toBe('a--c');
    expect(c('TEXTJOIN({"+","="},TRUE,1,2,3)')).toBe('1+2=3');
  });
});

describe('slicing', () => {
  it('LEFT, RIGHT, MID', () => {
    expect(c('LEFT("Workdeck",4)')).toBe('Work');
    expect(c('LEFT("abc")')).toBe('a');
    expect(c('RIGHT("Workdeck",4)')).toBe('deck');
    expect(c('RIGHT("abc",0)')).toBe('');
    expect(c('MID("Workdeck",5,2)')).toBe('de');
    expect(c('MID("abc",10,2)')).toBe('');
    expect(c('LEFT("abc",-1)')).toBe('#VALUE!');
    expect(c('MID("abc",0,1)')).toBe('#VALUE!');
    expect(c('LEFT(12345,2)')).toBe('12');
  });

  it('LEN', () => {
    expect(c('LEN("hello")')).toBe(5);
    expect(c('LEN(A1)')).toBe(0);
    expect(c('SUM(LEN({"a","bb"}))')).toBe(3);
  });
});

describe('case and spacing', () => {
  it('LOWER, UPPER, PROPER', () => {
    expect(c('LOWER("AbC")')).toBe('abc');
    expect(c('UPPER("AbC")')).toBe('ABC');
    expect(c('PROPER("hello wORLD-again 2nd")')).toBe('Hello World-Again 2Nd');
  });

  it('TRIM collapses spaces', () => {
    expect(c('TRIM("  a   b  ")')).toBe('a b');
  });
});

describe('replacing and searching', () => {
  it('SUBSTITUTE replaces all or the nth occurrence', () => {
    expect(c('SUBSTITUTE("a-b-c","-","+")')).toBe('a+b+c');
    expect(c('SUBSTITUTE("a-b-c","-","+",2)')).toBe('a-b+c');
    expect(c('SUBSTITUTE("a-b-c","-","+",5)')).toBe('a-b-c');
    expect(c('SUBSTITUTE("abc","","x")')).toBe('abc');
  });

  it('REPLACE replaces by position', () => {
    expect(c('REPLACE("abcdef",2,3,"XY")')).toBe('aXYef');
    expect(c('REPLACE("abc",0,1,"x")')).toBe('#VALUE!');
  });

  it('FIND is case-sensitive, SEARCH is not and supports wildcards', () => {
    expect(c('FIND("d","Workdeck")')).toBe(5);
    expect(c('FIND("D","Workdeck")')).toBe('#VALUE!');
    expect(c('FIND("o","foo",3)')).toBe(3);
    expect(c('SEARCH("D","Workdeck")')).toBe(5);
    expect(c('SEARCH("w?r","the Word")')).toBe(5);
    expect(c('SEARCH("k*k","Workdeck")')).toBe(4);
    expect(c('SEARCH("z","abc")')).toBe('#VALUE!');
  });

  it('REPT repeats', () => {
    expect(c('REPT("ab",3)')).toBe('ababab');
    expect(c('REPT("a",-1)')).toBe('#VALUE!');
    expect(c('REPT("abc",20000)')).toBe('#VALUE!');
  });

  it('EXACT compares case-sensitively', () => {
    expect(c('EXACT("a","a")')).toBe(true);
    expect(c('EXACT("a","A")')).toBe(false);
  });
});

describe('number conversion', () => {
  it('TEXT formats numbers, dates and text', () => {
    expect(c('TEXT(1234.567,"#,##0.00")')).toBe('1,234.57');
    expect(c('TEXT(0.256,"0.0%")')).toBe('25.6%');
    expect(c('TEXT(DATE(2024,3,5),"dddd d mmm yyyy")')).toBe('Tuesday 5 Mar 2024');
    expect(c('TEXT("12","000")')).toBe('012');
    expect(c('TEXT("abc","0.00")')).toBe('abc');
    expect(c('TEXT(TRUE,"0")')).toBe('TRUE');
  });

  it('VALUE parses numeric text', () => {
    expect(c('VALUE("$1,234.50")')).toBe(1234.5);
    expect(c('VALUE("50%")')).toBe(0.5);
    expect(c('VALUE("2024-03-05")')).toBe(45356);
    expect(c('VALUE("abc")')).toBe('#VALUE!');
    expect(c('VALUE(TRUE)')).toBe('#VALUE!');
  });
});
