import { describe, expect, it } from 'vitest';
import { FunctionRegistry } from './functions';
import { testWorkbook } from './testing';
import { Errors } from './types';
import { CIRCULAR_ERROR, Workbook } from './workbook';

describe('Workbook basics', () => {
  it('stores literals and evaluates formulas', () => {
    const wb = testWorkbook({ A1: 2, A2: 3, A3: '=A1*A2' });
    expect(wb.get('A3')).toBe(6);
    expect(wb.getFormula('Sheet1', 2, 0)).toBe('=A1*A2');
    expect(wb.getFormula('Sheet1', 0, 0)).toBeUndefined();
  });

  it('shows 0 for a reference to a blank cell', () => {
    const wb = testWorkbook({ A1: '=B1' });
    expect(wb.get('A1')).toBe(0);
  });

  it('clears cells with null or empty text', () => {
    const wb = testWorkbook({ A1: 5, B1: '=A1+1' });
    wb.set('A1', null);
    expect(wb.get('B1')).toBe(1);
    wb.set('A1', '');
    expect(wb.get('A1')).toBeNull();
  });

  it('works across sheets and creates sheets on demand', () => {
    const wb = new Workbook({ sheets: ['Main', 'My Data'] });
    wb.set("'My Data'!B2", 10);
    wb.set('Main!A1', "='My Data'!B2*2");
    expect(wb.get('Main!A1')).toBe(20);
    wb.set('Extra!A1', 1);
    expect(wb.sheetNames).toEqual(['Main', 'My Data', 'Extra']);
    expect(() => wb.addSheet('extra')).toThrow();
  });

  it('gives #REF! for missing sheets until they are added', () => {
    const wb = testWorkbook({ A1: '=Later!A1+1' });
    expect(wb.get('A1')).toBe(Errors.REF);
    wb.addSheet('Later');
    wb.set('Later!A1', 4);
    expect(wb.get('A1')).toBe(5);
  });

  it('throws on syntax errors', () => {
    const wb = testWorkbook();
    expect(() => wb.set('A1', '=1+')).toThrow();
    expect(() => wb.set('nope', 1)).toThrow();
  });

  it('reports precedents and dependents', () => {
    const wb = testWorkbook({ A1: 1, B1: '=A1+SUM(A1:A3)', C1: '=B1' });
    expect(wb.getPrecedents('Sheet1', 0, 1)).toEqual(['Sheet1!A1']);
    expect(wb.getDependents('Sheet1', 1, 0).sort()).toEqual(['Sheet1!B1']);
    expect(wb.getDependents('Sheet1', 0, 0)).toEqual(['Sheet1!B1']);
  });
});

describe('incremental recalculation', () => {
  it('only re-evaluates dirty formulas', () => {
    const wb = testWorkbook({
      A1: 1,
      A2: 2,
      B1: '=A1*10',
      B2: '=A2*10',
      C1: '=B1+B2',
      D1: '=5',
    });
    expect(wb.recalculate().evaluated).toBe(4);
    expect(wb.recalculate().evaluated).toBe(0);

    wb.set('A1', 3);
    const r = wb.recalculate();
    expect(r.evaluated).toBe(2); // B1, C1
    expect(wb.get('C1')).toBe(50);

    wb.set('A2', 4);
    expect(wb.recalculate().evaluated).toBe(2); // B2, C1
    expect(wb.get('C1')).toBe(70);
  });

  it('tracks range dependencies, including whole columns', () => {
    const wb = testWorkbook({ A1: 1, A2: 2, B1: '=SUM(A1:A3)', C1: '=SUM(A:A)', D1: '=E1' });
    wb.recalculate();
    wb.set('A3', 10);
    expect(wb.recalculate().evaluated).toBe(2);
    expect(wb.get('B1')).toBe(13);
    expect(wb.get('C1')).toBe(13);
    wb.set('A50', 1);
    expect(wb.recalculate().evaluated).toBe(1);
    expect(wb.get('C1')).toBe(14);
  });

  it('evaluates in dependency order regardless of insertion order', () => {
    const wb = testWorkbook({ A1: '=A2+1', A2: '=A3+1', A3: '=A4+1', A4: 1 });
    expect(wb.get('A1')).toBe(4);
    wb.set('A4', 10);
    expect(wb.get('A1')).toBe(13);
  });

  it('handles long dependency chains without recursion limits', () => {
    const wb = testWorkbook({ A1: 1 });
    for (let r = 2; r <= 5000; r++) wb.set(`A${r}`, `=A${r - 1}+1`);
    expect(wb.get('A5000')).toBe(5000);
    wb.set('A1', 2);
    expect(wb.recalculate().evaluated).toBe(4999);
    expect(wb.get('A5000')).toBe(5001);
  });

  it('re-evaluates volatile functions whenever anything changes', () => {
    let n = 0;
    const wb = new Workbook({ random: () => (n++ % 10) / 10 });
    wb.set('A1', '=RAND()');
    wb.set('B1', '=A1*2');
    wb.set('C1', 1);
    wb.recalculate();
    wb.set('C1', 2);
    expect(wb.recalculate().evaluated).toBe(2);
    expect(wb.recalculateAll().evaluated).toBe(2);
  });

  it('updates when a formula is replaced by a value', () => {
    const wb = testWorkbook({ A1: '=1+1', B1: '=A1*3' });
    expect(wb.get('B1')).toBe(6);
    wb.set('A1', 5);
    expect(wb.get('B1')).toBe(15);
    expect(wb.getFormula('Sheet1', 0, 0)).toBeUndefined();
  });
});

describe('circular references', () => {
  it('flags self references', () => {
    const wb = testWorkbook({ A1: '=A1+1' });
    const r = wb.recalculate();
    expect(r.cycles).toEqual([['Sheet1!A1']]);
    expect(wb.get('A1')).toBe(CIRCULAR_ERROR);
  });

  it('flags every cell in a cycle and propagates to dependents', () => {
    const wb = testWorkbook({ A1: '=B1', B1: '=C1', C1: '=A1', D1: '=A1+1', E1: '=5' });
    const r = wb.recalculate();
    expect(r.cycles).toHaveLength(1);
    expect(r.cycles[0]!.sort()).toEqual(['Sheet1!A1', 'Sheet1!B1', 'Sheet1!C1']);
    expect(wb.get('A1')).toBe(CIRCULAR_ERROR);
    expect(wb.get('D1')).toBe(CIRCULAR_ERROR);
    expect(wb.get('E1')).toBe(5);
    expect(wb.circularCells.sort()).toEqual(['Sheet1!A1', 'Sheet1!B1', 'Sheet1!C1']);
  });

  it('detects cycles through ranges and recovers when broken', () => {
    const wb = testWorkbook({ A1: 1, A2: '=SUM(A1:A3)' });
    expect(wb.recalculate().cycles).toEqual([['Sheet1!A2']]);
    wb.set('A2', '=SUM(A1,A3)');
    expect(wb.recalculate().cycles).toEqual([]);
    expect(wb.get('A2')).toBe(1);
    expect(wb.circularCells).toEqual([]);
  });

  it('breaks a cycle by editing one member', () => {
    const wb = testWorkbook({ A1: '=B1+1', B1: '=A1+1' });
    expect(wb.get('A1')).toBe(CIRCULAR_ERROR);
    wb.set('B1', 10);
    expect(wb.get('A1')).toBe(11);
  });
});

describe('defined names', () => {
  it('evaluates names and recalculates their dependents', () => {
    const wb = testWorkbook({ A1: 100, B1: '=A1*Rate', C1: '=SUM(Data)' });
    wb.defineName('Rate', '0.5');
    wb.defineName('Data', '=Sheet1!$A$1:$A$3');
    expect(wb.get('B1')).toBe(50);
    expect(wb.get('C1')).toBe(100);
    wb.set('A2', 5);
    expect(wb.get('C1')).toBe(105);
    wb.defineName('Rate', '2');
    expect(wb.get('B1')).toBe(200);
    wb.removeName('Rate');
    expect(wb.get('B1')).toBe(Errors.NAME);
  });

  it('supports sheet-scoped names and names built from names', () => {
    const wb = testWorkbook({ A1: '=Tax', A2: '=Double' });
    wb.defineName('Tax', '0.1');
    wb.defineName('Tax', '0.2', 'Sheet1');
    wb.defineName('Double', 'Tax*2');
    expect(wb.get('A1')).toBe(0.2);
    expect(wb.get('A2')).toBe(0.4);
  });

  it('stops self-referencing names', () => {
    const wb = testWorkbook({ A1: '=Loop' });
    wb.defineName('Loop', 'Loop+1');
    expect(wb.get('A1')).toBe(Errors.NAME);
  });
});

describe('structural changes', () => {
  it('moves cells and adjusts formulas when rows are inserted', () => {
    const wb = testWorkbook({ A1: 1, A2: 2, A3: '=SUM(A1:A2)', B1: '=A2*10' });
    wb.insertRows('Sheet1', 1, 2);
    expect(wb.get('A4')).toBe(2);
    expect(wb.getFormula('Sheet1', 4, 0)).toBe('=SUM(A1:A4)');
    expect(wb.getFormula('Sheet1', 0, 1)).toBe('=A4*10');
    expect(wb.get('A5')).toBe(3);
    wb.set('A2', 10);
    expect(wb.get('A5')).toBe(13);
  });

  it('gives #REF! for formulas pointing at deleted rows', () => {
    const wb = testWorkbook({ A1: 1, A2: 2, A3: 3, B1: '=A2', B2: '=SUM(A1:A3)' });
    wb.deleteRows('Sheet1', 1);
    expect(wb.getFormula('Sheet1', 0, 1)).toBe('=#REF!');
    expect(wb.get('B1')).toBe(Errors.REF);
    expect(wb.getFormula('Sheet1', 1, 1)).toBeUndefined();
    expect(wb.get('A2')).toBe(3);
  });

  it('adjusts columns, other sheets and names', () => {
    const wb = new Workbook({ sheets: ['Data', 'Out'] });
    wb.set('Data!B1', 7);
    wb.set('Out!A1', '=Data!B1');
    wb.defineName('Seven', '=Data!$B$1');
    wb.set('Data!A2', '=Seven');
    wb.insertColumns('Data', 0);
    expect(wb.getFormula('Out', 0, 0)).toBe('=Data!C1');
    expect(wb.get('Out!A1')).toBe(7);
    expect(wb.get('Data!B2')).toBe(7);
    wb.deleteColumns('Data', 2);
    expect(wb.get('Out!A1')).toBe(Errors.REF);
    expect(() => wb.insertRows('Nope', 0)).toThrow();
  });
});

describe('custom registry', () => {
  it('evaluates against a supplied registry', () => {
    const registry = new FunctionRegistry();
    registry.register('DOUBLE', {
      category: 'math',
      description: 'Doubles a number.',
      signature: 'number',
      call: ([x]) => (typeof x === 'number' ? x * 2 : Errors.VALUE),
    });
    const wb = new Workbook({ registry });
    wb.set('A1', '=DOUBLE(21)');
    wb.set('A2', '=SUM(1)');
    expect(wb.get('A1')).toBe(42);
    expect(wb.get('A2')).toBe(Errors.NAME);
  });
});
