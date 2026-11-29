import { describe, expect, it } from 'vitest';
import { FormulaError } from '@workdeck/formula';
import { parseRange } from './address';
import { renameSheetInFormula, SpreadsheetDocument } from './document';

const r = (text: string) => parseRange(text)!.range;

function setup() {
  const doc = new SpreadsheetDocument();
  const sheet = doc.sheets[0]!;
  return { doc, sheet };
}

describe('SpreadsheetDocument', () => {
  it('enters typed values, converting numbers, dates and percentages', () => {
    const { doc, sheet } = setup();
    doc.enterText(sheet, 0, 0, '42');
    doc.enterText(sheet, 1, 0, '5%');
    doc.enterText(sheet, 2, 0, '3/5/2024');
    doc.enterText(sheet, 3, 0, 'TRUE');
    doc.enterText(sheet, 4, 0, "'007");
    doc.enterText(sheet, 5, 0, '$1,200.50');
    expect(doc.getValue(sheet, 0, 0)).toBe(42);
    expect(doc.getValue(sheet, 1, 0)).toBe(0.05);
    expect(doc.getDisplay(sheet, 1, 0).text).toBe('5%');
    expect(doc.getValue(sheet, 2, 0)).toBe(45356);
    expect(doc.getDisplay(sheet, 2, 0).text).toBe('3/5/2024');
    expect(doc.getEditText(sheet, 2, 0)).toBe('3/5/2024');
    expect(doc.getValue(sheet, 3, 0)).toBe(true);
    expect(doc.getValue(sheet, 4, 0)).toBe('007');
    expect(doc.getEditText(sheet, 4, 0)).toBe("'007");
    expect(doc.getDisplay(sheet, 5, 0).text).toBe('$1,200.50');
  });

  it('evaluates formulas incrementally and normalises their text', () => {
    const { doc, sheet } = setup();
    doc.enterText(sheet, 0, 0, '2');
    doc.enterText(sheet, 0, 1, '=a1*3');
    expect(doc.getInput(sheet, 0, 1)).toBe('=A1*3');
    expect(doc.getValue(sheet, 0, 1)).toBe(6);
    doc.enterText(sheet, 0, 0, '5');
    expect(doc.getValue(sheet, 0, 1)).toBe(15);
    expect(doc.enterText(sheet, 0, 2, '=SUM(')).toBeDefined();
    expect(doc.getInput(sheet, 0, 2)).toBeNull();
  });

  it('undoes and redoes every edit', () => {
    const { doc, sheet } = setup();
    doc.enterText(sheet, 0, 0, '1');
    doc.enterText(sheet, 0, 0, '2');
    doc.applyStyle(sheet, [r('A1:B2')], { bold: true });
    expect(doc.getStyle(sheet, 1, 1).bold).toBe(true);
    doc.undoLast();
    expect(doc.getStyle(sheet, 1, 1).bold).toBeUndefined();
    doc.undoLast();
    expect(doc.getValue(sheet, 0, 0)).toBe(1);
    doc.redoLast();
    expect(doc.getValue(sheet, 0, 0)).toBe(2);
    expect(doc.undo.canRedo).toBe(true);
  });

  it('formats whole columns without touching every cell', () => {
    const { doc, sheet } = setup();
    doc.enterText(sheet, 5, 1, 'x');
    doc.applyStyle(sheet, [r('B:B')], { fill: '#FFFF00' });
    expect(sheet.styles.size).toBe(0);
    expect(doc.getStyle(sheet, 900000, 1).fill).toBe('#FFFF00');
    expect(doc.getStyle(sheet, 0, 2).fill).toBeUndefined();
    doc.clear(sheet, [r('B:B')], 'formats');
    expect(doc.getStyle(sheet, 5, 1).fill).toBeUndefined();
    expect(doc.getValue(sheet, 5, 1)).toBe('x');
  });

  it('inserts and deletes rows and columns, adjusting formulas, and undoes them', () => {
    const { doc, sheet } = setup();
    doc.enterText(sheet, 0, 0, '1');
    doc.enterText(sheet, 1, 0, '2');
    doc.enterText(sheet, 2, 0, '=SUM(A1:A2)');
    doc.applyStyle(sheet, [r('A2')], { italic: true });
    doc.setAxisSize(sheet, 'row', 1, 40);
    doc.merge(sheet, r('B2:C2'));
    doc.insertRows(sheet, 1, 2);
    expect(doc.getInput(sheet, 4, 0)).toBe('=SUM(A1:A4)');
    expect(doc.getValue(sheet, 4, 0)).toBe(3);
    expect(doc.getStyle(sheet, 3, 0).italic).toBe(true);
    expect(sheet.rows.size(3)).toBe(40);
    expect(sheet.merges).toEqual([r('B4:C4')]);
    doc.deleteColumns(sheet, 0, 1);
    expect(doc.getInput(doc.sheets[0]!, 4, 0)).toBeNull();
    doc.undoLast();
    doc.undoLast();
    const s = doc.sheets[0]!;
    expect(doc.getInput(s, 2, 0)).toBe('=SUM(A1:A2)');
    expect(s.rows.size(1)).toBe(40);
    expect(s.merges).toEqual([r('B2:C2')]);
    doc.deleteRows(s, 0, 1);
    expect(doc.getInput(doc.sheets[0]!, 1, 0)).toBe('=SUM(A1:A1)');
    doc.deleteRows(doc.sheets[0]!, 0, 1);
    expect(doc.getValue(doc.sheets[0]!, 0, 0)).toBeInstanceOf(FormulaError);
  });

  it('adds, renames, moves and deletes sheets, rewriting references', () => {
    const { doc, sheet } = setup();
    const data = doc.addSheet('Data');
    doc.enterText(data, 0, 0, '7');
    doc.enterText(sheet, 0, 0, '=Data!A1*2');
    expect(doc.getValue(sheet, 0, 0)).toBe(14);
    expect(doc.renameSheet(doc.getSheet('Data')!, 'My Data')).toBeUndefined();
    expect(doc.getInput(doc.sheets[0]!, 0, 0)).toBe("='My Data'!A1*2");
    expect(doc.getValue(doc.sheets[0]!, 0, 0)).toBe(14);
    expect(doc.renameSheet(doc.sheets[1]!, 'Sheet1')).toMatch(/taken/);
    doc.moveSheet(1, 0);
    expect(doc.sheets.map((s) => s.name)).toEqual(['My Data', 'Sheet1']);
    doc.deleteSheet(doc.sheets[0]!);
    expect(doc.getValue(doc.sheets[0]!, 0, 0)).toBeInstanceOf(FormulaError);
    doc.undoLast();
    expect(doc.sheets.map((s) => s.name)).toEqual(['My Data', 'Sheet1']);
    expect(doc.getValue(doc.getSheet('Sheet1')!, 0, 0)).toBe(14);
    // Cell edits recorded before a structural change still undo after it.
    doc.undoLast();
    doc.undoLast();
    doc.undoLast();
    expect(doc.getInput(doc.getSheet('Sheet1')!, 0, 0)).toBeNull();
  });

  it('rewrites sheet names inside formulas', () => {
    expect(renameSheetInFormula('=SUM(Old!A1:B2)+old!C3+Other!A1', 'Old', 'New')).toBe(
      '=SUM(New!A1:B2)+New!C3+Other!A1',
    );
  });

  it('merges cells keeping the top-left value', () => {
    const { doc, sheet } = setup();
    doc.enterText(sheet, 0, 0, 'Title');
    doc.enterText(sheet, 0, 1, 'lost');
    doc.merge(sheet, r('A1:C1'), true);
    expect(sheet.merges).toEqual([r('A1:C1')]);
    expect(doc.getInput(sheet, 0, 1)).toBeNull();
    expect(doc.getStyle(sheet, 0, 0).hAlign).toBe('center');
    expect(doc.expandToMerges(sheet, r('B1'))).toEqual(r('A1:C1'));
    doc.unmerge(sheet, r('B1'));
    expect(sheet.merges).toEqual([]);
  });

  it('applies border presets', () => {
    const { doc, sheet } = setup();
    doc.applyBorders(sheet, [r('A1:B2')], 'outside');
    expect(doc.getStyle(sheet, 0, 0).borderTop).toEqual({ style: 'thin' });
    expect(doc.getStyle(sheet, 0, 0).borderRight).toBeUndefined();
    expect(doc.getStyle(sheet, 1, 1).borderRight).toEqual({ style: 'thin' });
    doc.applyBorders(sheet, [r('A1:B2')], 'none');
    expect(doc.getStyle(sheet, 1, 1).borderRight).toBeUndefined();
  });

  it('defines names and supports manual calculation', () => {
    const { doc, sheet } = setup();
    doc.enterText(sheet, 0, 0, '10');
    expect(doc.defineName('Rate', '=Sheet1!$A$1')).toBeUndefined();
    expect(doc.defineName('A1', '1')).toBeDefined();
    doc.enterText(sheet, 0, 1, '=Rate*2');
    expect(doc.getValue(sheet, 0, 1)).toBe(20);
    doc.setCalcMode('manual');
    doc.enterText(sheet, 0, 0, '50');
    expect(doc.getValue(sheet, 0, 1)).toBe(20);
    doc.calculate();
    expect(doc.getValue(sheet, 0, 1)).toBe(100);
  });

  it('inserts and deletes cells by shifting', () => {
    const { doc, sheet } = setup();
    doc.enterText(sheet, 0, 0, 'a');
    doc.enterText(sheet, 0, 1, 'b');
    doc.insertCells(sheet, r('A1'), 'right');
    expect(doc.getValue(sheet, 0, 1)).toBe('a');
    expect(doc.getValue(sheet, 0, 2)).toBe('b');
    doc.deleteCells(sheet, r('A1:B1'), 'left');
    expect(doc.getValue(sheet, 0, 0)).toBe('b');
  });
});
