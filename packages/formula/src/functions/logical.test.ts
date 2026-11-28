import { describe, expect, it } from 'vitest';
import { calcShow as c } from '../testing';

describe('IF family', () => {
  it('IF picks a branch and defaults missing branches', () => {
    expect(c('IF(1>0,"y","n")')).toBe('y');
    expect(c('IF(0,"y","n")')).toBe('n');
    expect(c('IF(FALSE,1)')).toBe(false);
    expect(c('IF(TRUE,,1)')).toBe(0);
    expect(c('IF("x",1,2)')).toBe('#VALUE!');
    expect(c('IF(#N/A,1,2)')).toBe('#N/A');
  });

  it('IF only evaluates the chosen branch', () => {
    expect(c('IF(TRUE,1,1/0)')).toBe(1);
    expect(c('IF(A1=0,0,1/A1)')).toBe(0);
  });

  it('IF works element-wise on arrays', () => {
    expect(c('SUM(IF({1,0,1},{10,20,30},0))')).toBe(40);
  });

  it('IFS returns the first true branch or #N/A', () => {
    expect(c('IFS(1>2,"a",2>1,"b")')).toBe('b');
    expect(c('IFS(FALSE,1)')).toBe('#N/A');
    expect(c('IFS(TRUE)')).toBe('#VALUE!');
  });

  it('IFERROR and IFNA', () => {
    expect(c('IFERROR(1/0,"oops")')).toBe('oops');
    expect(c('IFERROR(5,"oops")')).toBe(5);
    expect(c('IFNA(NA(),"none")')).toBe('none');
    expect(c('IFNA(1/0,"none")')).toBe('#DIV/0!');
    expect(c('SUM(IFERROR({1,#N/A,3},0))')).toBe(4);
  });
});

describe('boolean logic', () => {
  it('AND, OR, XOR', () => {
    expect(c('AND(TRUE,1,"TRUE")')).toBe(true);
    expect(c('AND(TRUE,0)')).toBe(false);
    expect(c('OR(FALSE,0,1)')).toBe(true);
    expect(c('OR(FALSE)')).toBe(false);
    expect(c('XOR(TRUE,TRUE,TRUE)')).toBe(true);
    expect(c('XOR(TRUE,TRUE)')).toBe(false);
  });

  it('ignore text in ranges but reject direct text', () => {
    expect(c('AND(A1:A3)', { A1: true, A2: 'x', A3: 1 })).toBe(true);
    expect(c('AND("x")')).toBe('#VALUE!');
    expect(c('OR(A1:A2)', { A1: 'x' })).toBe('#VALUE!');
    expect(c('AND(TRUE,#REF!)')).toBe('#REF!');
  });

  it('NOT, TRUE and FALSE', () => {
    expect(c('NOT(TRUE)')).toBe(false);
    expect(c('NOT(0)')).toBe(true);
    expect(c('TRUE()')).toBe(true);
    expect(c('FALSE()')).toBe(false);
  });
});

describe('selection', () => {
  it('SWITCH matches values or falls back', () => {
    expect(c('SWITCH(2,1,"one",2,"two")')).toBe('two');
    expect(c('SWITCH(3,1,"one",2,"two","other")')).toBe('other');
    expect(c('SWITCH(3,1,"one")')).toBe('#N/A');
    expect(c('SWITCH("B","a",1,"b",2)')).toBe(2);
  });

  it('CHOOSE picks by index, lazily', () => {
    expect(c('CHOOSE(2,"a","b","c")')).toBe('b');
    expect(c('CHOOSE(1.9,"a",1/0)')).toBe('a');
    expect(c('CHOOSE(4,"a","b")')).toBe('#VALUE!');
    expect(c('SUM(CHOOSE(2,A1:A2,B1:B2))', { B1: 3, B2: 4 })).toBe(7);
  });

  it('LET binds names in order', () => {
    expect(c('LET(x,2,y,x*3,x+y)')).toBe(8);
    expect(c('LET(r,A1:A2,SUM(r)*2)', { A1: 1, A2: 2 })).toBe(6);
    expect(c('LET(x,1)')).toBe('#VALUE!');
    expect(c('LET(1,2,3)')).toBe('#VALUE!');
  });
});
