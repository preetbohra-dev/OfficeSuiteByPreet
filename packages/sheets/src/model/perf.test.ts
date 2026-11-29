import { describe, expect, it } from 'vitest';
import { SpreadsheetDocument } from './document';
import { readWorkbook, writeWorkbook } from '../io/xlsx';

const N = 10_000;

function time(fn: () => void): number {
  const t = performance.now();
  fn();
  return performance.now() - t;
}

describe('performance', () => {
  it('recalculates 10k dependent formulas quickly after typing in a cell', () => {
    const doc = new SpreadsheetDocument();
    const s = doc.sheets[0]!;
    doc.enterText(s, 0, 0, '1');
    const build = time(() =>
      doc.transact('build', () => {
        for (let i = 1; i <= N; i++) doc.setInput(s, i, 0, `=A${i}+1`);
        for (let i = 0; i < N; i++) doc.setInput(s, i, 1, `=A1*${i}`);
      }),
    );
    expect(doc.getValue(s, N, 0)).toBe(N + 1);
    const edit = time(() => {
      doc.enterText(s, 0, 0, '5');
      expect(doc.getValue(s, N, 0)).toBe(N + 5);
    });
    const fanout = time(() => {
      doc.enterText(s, 0, 0, '7');
      expect(doc.getValue(s, N - 1, 1)).toBe(7 * (N - 1));
    });
    const undo = time(() => {
      doc.undoLast();
      expect(doc.getValue(s, N, 0)).toBe(N + 5);
    });
    console.log(
      `perf: build ${2 * N} formulas ${build.toFixed(0)}ms, edit→10k-chain recalc ${edit.toFixed(0)}ms, ` +
        `edit→20k recalc ${fanout.toFixed(0)}ms, undo ${undo.toFixed(0)}ms`,
    );
    // Generous bounds for slow CI machines; typically an order of magnitude faster.
    expect(edit).toBeLessThan(1500);
    expect(fanout).toBeLessThan(1500);
  });

  it('inserts rows and saves a large sheet in reasonable time', () => {
    const doc = new SpreadsheetDocument();
    const s = doc.sheets[0]!;
    doc.transact('build', () => {
      for (let i = 0; i < N; i++) {
        doc.setInput(s, i, 0, i);
        doc.setInput(s, i, 1, `=A${i + 1}*2`);
      }
    });
    const insert = time(() => doc.insertRows(doc.sheets[0]!, 0, 1));
    expect(doc.getInput(doc.sheets[0]!, 1, 1)).toBe('=A2*2');
    let bytes: Uint8Array = new Uint8Array();
    const save = time(() => {
      bytes = writeWorkbook(doc);
    });
    const load = time(() => {
      const back = readWorkbook(bytes);
      expect(back.getValue(back.sheets[0]!, N, 1)).toBe((N - 1) * 2);
    });
    console.log(
      `perf: insert row with ${N} formulas ${insert.toFixed(0)}ms, save ${save.toFixed(0)}ms, load ${load.toFixed(0)}ms`,
    );
    expect(insert).toBeLessThan(5000);
  });
});
