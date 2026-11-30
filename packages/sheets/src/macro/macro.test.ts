import { describe, expect, it } from 'vitest';
import { parseRange } from '../model/address';
import { SpreadsheetDocument } from '../model/document';
import { applyMacroOps, executeMacro, macroSnapshot } from './macro';

const r = (text: string) => parseRange(text)!.range;

function setup() {
  const doc = new SpreadsheetDocument();
  const sheet = doc.sheets[0]!;
  doc.enterText(sheet, 0, 0, '2');
  doc.enterText(sheet, 1, 0, '=A1*3');
  return { doc, sheet };
}

describe('macros', () => {
  it('reads the snapshot, applies writes as one undo step', () => {
    const { doc, sheet } = setup();
    const result = executeMacro(
      `const v = sheet.get("A2");
       log("A2 is", v, sheet.getFormula("a2"));
       sheet.set("B1", v + 1);
       sheet.set("B2", "=B1*2");
       sheet.format("B1:B2", { bold: true });`,
      macroSnapshot(doc, sheet, r('A1')),
    );
    expect(result.error).toBeUndefined();
    expect(result.log).toEqual(['A2 is 6 =A1*3']);
    applyMacroOps(doc, sheet, result.ops);
    expect(doc.getValue(sheet, 0, 1)).toBe(7);
    expect(doc.getValue(sheet, 1, 1)).toBe(14);
    doc.undoLast();
    expect(doc.getValue(sheet, 0, 1)).toBeNull();
    expect(doc.getValue(sheet, 1, 1)).toBeNull();
  });

  it('rejects bad addresses and unknown formats without partial writes', () => {
    const { doc, sheet } = setup();
    const snap = macroSnapshot(doc, sheet, r('A1'));
    expect(executeMacro('sheet.set("B1", 1); sheet.set("nope", 1);', snap)).toMatchObject({
      ops: [],
      error: 'Not a cell address: nope',
    });
    expect(executeMacro('sheet.format("A1", { evil: 1 });', snap).error).toBe(
      'Unknown format: evil',
    );
  });

  it('records edits as code that replays them', () => {
    const { doc, sheet } = setup();
    const steps: string[] = [];
    doc.recorder = (s) => steps.push(s);
    doc.enterText(sheet, 2, 2, 'hi');
    doc.clear(sheet, [r('A1')]);
    doc.recorder = undefined;

    const fresh = setup();
    const result = executeMacro(steps.join('\n'), macroSnapshot(fresh.doc, fresh.sheet, r('A1')));
    applyMacroOps(fresh.doc, fresh.sheet, result.ops);
    expect(fresh.doc.getValue(fresh.sheet, 2, 2)).toBe('hi');
    expect(fresh.doc.getValue(fresh.sheet, 0, 0)).toBeNull();
  });
});
