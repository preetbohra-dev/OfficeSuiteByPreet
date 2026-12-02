import { columnToLetters } from '@workdeck/formula';
import { formatRange, type CellRange } from '../model/address';
import type { SpreadsheetDocument } from '../model/document';
import type { Sheet } from '../model/sheet';

/** Most workbook text sent with a chat turn; the rest of the rows are left out with a note. */
export const WORKBOOK_CONTEXT_LIMIT = 150_000;

/**
 * The workbook for the assistant: every sheet's used cells as a grid with row numbers and
 * column letters (formulas as `=formula → value`), and what is selected.
 */
export function workbookContext(
  doc: SpreadsheetDocument,
  active: Sheet,
  selection: CellRange[],
  limit = WORKBOOK_CONTEXT_LIMIT,
): string {
  const out = [
    `Active sheet: "${active.name}". Selected: ${selection.map((r) => formatRange(r)).join(', ')}.`,
  ];
  let size = out[0]!.length;
  for (const sheet of doc.sheets) {
    const used = doc.usedRange(sheet);
    const name = `Sheet "${sheet.name}"${sheet === active ? ' (active)' : ''}`;
    if (!used) {
      out.push(`${name}: empty.`);
      continue;
    }
    const lines = [`${name}, used range ${formatRange(used)}:`];
    const cols: string[] = [];
    for (let col = used.left; col <= used.right; col++) cols.push(columnToLetters(col));
    lines.push(`\t${cols.join('\t')}`);
    for (let row = used.top; row <= used.bottom; row++) {
      const cells: string[] = [];
      for (let col = used.left; col <= used.right; col++) {
        const input = doc.getEditText(sheet, row, col);
        const shown = doc.getDisplay(sheet, row, col).text;
        cells.push(input.startsWith('=') ? `${input} → ${shown}` : shown);
      }
      const line = `${row + 1}\t${cells.join('\t')}`;
      if (size + line.length > limit) {
        lines.push(`(rows ${row + 1}–${used.bottom + 1} not shown: the workbook is too large)`);
        out.push(lines.join('\n'));
        return out.join('\n\n');
      }
      size += line.length + 1;
      lines.push(line);
    }
    out.push(lines.join('\n'));
  }
  return out.join('\n\n');
}
