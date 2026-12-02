import { describe, expect, it } from 'vitest';
import { cellRange } from '../model/address';
import { SpreadsheetDocument } from '../model/document';
import { workbookContext } from './assistant';

describe('workbookContext', () => {
  it('lists every sheet as a grid, with formulas and their values', () => {
    const doc = new SpreadsheetDocument();
    const first = doc.sheets[0]!;
    doc.enterText(first, 0, 0, 'Qty');
    doc.enterText(first, 1, 0, '3');
    doc.enterText(first, 2, 0, '=A2*2');
    const second = doc.addSheet('Notes');
    doc.enterText(second, 1, 1, 'hello');

    const text = workbookContext(doc, first, [cellRange(2, 0)]);
    expect(text).toContain(`Active sheet: "${first.name}". Selected: A3.`);
    expect(text).toContain(
      `Sheet "${first.name}" (active), used range A1:A3:\n\tA\n1\tQty\n2\t3\n3\t=A2*2 → 6`,
    );
    expect(text).toContain('Sheet "Notes", used range B2:\n\tB\n2\thello');
  });

  it('leaves out rows past the limit and says so', () => {
    const doc = new SpreadsheetDocument();
    const sheet = doc.sheets[0]!;
    for (let row = 0; row < 50; row++) doc.enterText(sheet, row, 0, `row ${row + 1}`);
    const text = workbookContext(doc, sheet, [cellRange(0, 0)], 200);
    expect(text).toMatch(/\(rows \d+–50 not shown/);
    expect(text).not.toContain('row 50');
  });
});
