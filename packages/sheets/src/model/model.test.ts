import { describe, expect, it } from 'vitest';
import { MAX_ROWS, formatRange, parseRange, shiftRange } from './address';
import { Axis } from './axis';
import { chartData, niceTicks } from './chart';
import {
  clipFromHtml,
  clipFromText,
  clipToTsv,
  copyRange,
  parseDelimited,
  pasteClip,
} from './clipboard';
import { ConditionalEvaluator } from './conditional';
import {
  findAll,
  replaceIn,
  setAutoFilter,
  setColumnFilter,
  sortRange,
  filterValues,
} from './data';
import { SpreadsheetDocument } from './document';
import { fillRange } from './fill';
import {
  activeFunction,
  canInsertReference,
  functionPrefixAt,
  scanReferences,
  toggleAbsolute,
} from './formulaText';
import { currentRegion, jumpToEdge } from './navigation';
import { adjustDecimals, formatCategory, formatValue, parseUserInput } from './numberFormat';

const r = (text: string) => parseRange(text)!.range;

function grid(rows: (string | number)[][]) {
  const doc = new SpreadsheetDocument();
  const sheet = doc.sheets[0]!;
  rows.forEach((line, i) =>
    line.forEach((v, j) => {
      if (v !== '') doc.enterText(sheet, i, j, String(v));
    }),
  );
  return { doc, sheet };
}

describe('addresses and axes', () => {
  it('parses and formats ranges', () => {
    expect(formatRange(r('$b$2:a1'))).toBe('A1:B2');
    expect(formatRange(r('C:A'))).toBe('A:C');
    expect(formatRange(r('3:5'))).toBe('3:5');
    expect(parseRange("'My Sheet'!A1")).toEqual({ sheet: 'My Sheet', range: r('A1') });
    expect(parseRange('A1:B2:C3')).toBeUndefined();
    expect(shiftRange(r('A2:A5'), 'row', 0, 2)).toEqual(r('A4:A7'));
    expect(shiftRange(r('A2:A5'), 'row', 1, -4)).toBeUndefined();
    expect(shiftRange(r('A2:A5'), 'row', 2, -2)).toEqual(r('A2:A3'));
  });

  it('computes offsets with sparse sizes and hidden rows', () => {
    const a = new Axis(MAX_ROWS, 20);
    a.setSize(2, 50);
    a.setHidden(4, true);
    expect(a.offset(3)).toBe(90);
    expect(a.offset(5)).toBe(110);
    expect(a.indexAt(89)).toBe(2);
    expect(a.indexAt(110)).toBe(5);
    expect(a.indexAt(a.total() - 1)).toBe(MAX_ROWS - 1);
    a.shift(0, 1);
    expect(a.size(3)).toBe(50);
    expect(a.isHidden(5)).toBe(true);
  });
});

describe('number formats', () => {
  it('formats values', () => {
    expect(formatValue(1234.5, '"$"#,##0.00').text).toBe('$1,234.50');
    expect(formatValue(0.125, '0.0%').text).toBe('12.5%');
    expect(formatValue(1.75, '# ?/?').text).toBe('1 3/4');
    expect(formatValue(-3, '0;[Red]-0')).toEqual({ text: '-3', color: '#FF0000', kind: 'number' });
    expect(formatValue('abc', '@').text).toBe('abc');
    expect(formatValue(true).text).toBe('TRUE');
    expect(formatValue(12345678, '0.00E+00').text).toBe('1.23E+07');
  });

  it('adjusts decimals and categorises', () => {
    expect(adjustDecimals(undefined, 1, 1.5)).toBe('0.00');
    expect(adjustDecimals('0.00', -1)).toBe('0.0');
    expect(adjustDecimals('0.0', -1)).toBe('0');
    expect(adjustDecimals('"$"#,##0', 1)).toBe('"$"#,##0.0');
    expect(formatCategory('0.00%')).toBe('percentage');
    expect(formatCategory('m/d/yyyy')).toBe('shortDate');
    expect(formatCategory('h:mm')).toBe('time');
  });

  it('parses typed input', () => {
    expect(parseUserInput('1,234')).toEqual({ input: 1234, impliedFormat: '#,##0' });
    expect(parseUserInput('12:30')).toEqual({ input: 0.5208333333333334, impliedFormat: 'h:mm' });
    expect(parseUserInput('hello')).toEqual({ input: 'hello' });
    expect(parseUserInput('12', '@')).toEqual({ input: '12' });
  });
});

describe('navigation', () => {
  it('jumps to data edges and finds the current region', () => {
    const { sheet } = grid([
      [1, 2, 3],
      [4, '', 6],
      [7, 8, 9],
    ]);
    expect(jumpToEdge(sheet, { row: 0, col: 0 }, 0, 1)).toEqual({ row: 0, col: 2 });
    expect(jumpToEdge(sheet, { row: 0, col: 2 }, 0, 1)).toEqual({ row: 0, col: 16383 });
    expect(jumpToEdge(sheet, { row: 0, col: 1 }, 1, 0)).toEqual({ row: 2, col: 1 });
    expect(jumpToEdge(sheet, { row: 10, col: 0 }, -1, 0)).toEqual({ row: 2, col: 0 });
    expect(currentRegion(sheet, { row: 1, col: 1 })).toEqual(r('A1:C3'));
  });
});

describe('fill', () => {
  it('extends number, text and date series and moves formulas', () => {
    const { doc, sheet } = grid([
      [1, 'Item 1', 'Mon', '=A1*2'],
      [3, '', '', ''],
    ]);
    doc.enterText(sheet, 0, 4, '1/1/2024');
    fillRange(doc, sheet, r('A1:A2'), r('A1:A5'));
    expect([2, 3, 4].map((i) => doc.getValue(sheet, i, 0))).toEqual([5, 7, 9]);
    fillRange(doc, sheet, r('B1'), r('B1:B3'));
    expect(doc.getValue(sheet, 2, 1)).toBe('Item 3');
    fillRange(doc, sheet, r('C1'), r('C1:C3'));
    expect(doc.getValue(sheet, 2, 2)).toBe('Wed');
    fillRange(doc, sheet, r('D1'), r('D1:D3'));
    expect(doc.getInput(sheet, 2, 3)).toBe('=A3*2');
    expect(doc.getValue(sheet, 2, 3)).toBe(10);
    fillRange(doc, sheet, r('E1'), r('E1:E2'));
    expect(doc.getDisplay(sheet, 1, 4).text).toBe('1/2/2024');
    fillRange(doc, sheet, r('A3'), r('A1:A3'));
    expect(doc.getValue(sheet, 0, 0)).toBe(5);
  });
});

describe('clipboard', () => {
  it('copies and pastes with relative references, values and tiling', () => {
    const { doc, sheet } = grid([
      [1, '=A1+1'],
      [2, ''],
    ]);
    const clip = copyRange(doc, sheet, r('B1'));
    pasteClip(doc, sheet, r('B2'), clip);
    expect(doc.getInput(sheet, 1, 1)).toBe('=A2+1');
    pasteClip(doc, sheet, r('C1'), clip, 'values');
    expect(doc.getInput(sheet, 0, 2)).toBe(2);
    pasteClip(doc, sheet, r('D1:D4'), copyRange(doc, sheet, r('A1:A2')));
    expect([0, 1, 2, 3].map((i) => doc.getValue(sheet, i, 3))).toEqual([1, 2, 1, 2]);
    expect(clipToTsv(copyRange(doc, sheet, r('A1:B1')))).toBe('1\t2\r\n');
  });

  it('parses TSV and HTML from other apps', () => {
    expect(parseDelimited('a\t"b\tc"\r\n"x""y"\t2\n')).toEqual([
      ['a', 'b\tc'],
      ['x"y', '2'],
    ]);
    const clip = clipFromText('1\t50%\nhi\t=1+1');
    expect(clip.cells[0]![1]!.input).toBe(0.5);
    expect(clip.cells[1]![1]!.input).toBe('=1+1');
    expect(clipFromHtml('<table><tr><td>a</td></tr></table>')).toBeUndefined(); // no DOMParser in node
  });
});

describe('sort, filter, find', () => {
  it('sorts by multiple keys with a header, blanks last', () => {
    const { doc, sheet } = grid([
      ['Name', 'Score'],
      ['b', 2],
      ['a', 2],
      ['c', 1],
      ['', 3],
    ]);
    doc.enterText(sheet, 1, 2, '=B2*10');
    sortRange(doc, sheet, r('A1:C5'), [{ col: 1, descending: true }, { col: 0 }], true);
    expect([1, 2, 3, 4].map((i) => doc.getValue(sheet, i, 0))).toEqual([null, 'a', 'b', 'c']);
    expect(doc.getInput(sheet, 3, 2)).toBe('=B4*10');
    expect(doc.getValue(sheet, 3, 2)).toBe(20);
  });

  it('filters rows by values and conditions', () => {
    const { doc, sheet } = grid([
      ['Fruit', 'Qty'],
      ['apple', 5],
      ['pear', 10],
      ['apple', 15],
    ]);
    setAutoFilter(doc, sheet, { range: r('A1:B4'), columns: {} });
    expect(filterValues(doc, sheet, r('A1:B4'), 0)).toEqual({
      values: ['apple', 'pear'],
      blanks: false,
    });
    setColumnFilter(doc, sheet, 0, { kind: 'values', values: ['apple'], blanks: false });
    expect(sheet.rows.isHidden(2)).toBe(true);
    setColumnFilter(doc, sheet, 1, {
      kind: 'condition',
      conditions: [{ operator: 'gt', value: '10' }],
      join: 'and',
    });
    expect([1, 2, 3].map((i) => sheet.rows.isHidden(i))).toEqual([true, true, false]);
    doc.undoLast();
    doc.undoLast();
    expect(doc.sheets[0]!.rows.isHidden(2)).toBe(false);
  });

  it('finds and replaces', () => {
    const { doc, sheet } = grid([
      ['cat', 'Category'],
      ['dog', '=1+1'],
    ]);
    expect(findAll(doc, sheet, 'cat')).toEqual([
      { row: 0, col: 0 },
      { row: 0, col: 1 },
    ]);
    expect(findAll(doc, sheet, 'cat', { wholeCell: true, matchCase: true })).toEqual([
      { row: 0, col: 0 },
    ]);
    expect(findAll(doc, sheet, '2', { lookIn: 'values' })).toEqual([{ row: 1, col: 1 }]);
    expect(replaceIn(doc, sheet, findAll(doc, sheet, 'cat'), 'cat', 'bat')).toBe(2);
    expect(doc.getValue(sheet, 0, 1)).toBe('bategory');
  });
});

describe('conditional formatting', () => {
  it('evaluates highlight rules and colour scales', () => {
    const { doc, sheet } = grid([[1], [5], [10], [5]]);
    sheet.condFormats = [
      {
        id: 'a',
        ranges: [r('A1:A4')],
        type: 'cellIs',
        operator: 'gt',
        values: ['4'],
        style: { fill: '#FF0000' },
      },
      { id: 'b', ranges: [r('A1:A4')], type: 'duplicate', style: { bold: true } },
      { id: 'c', ranges: [r('B1:B4')], type: 'colorScale', colors: ['#000000', '#FFFFFF'] },
    ];
    doc.enterText(sheet, 0, 1, '0');
    doc.enterText(sheet, 1, 1, '10');
    const ev = new ConditionalEvaluator(doc, sheet);
    expect(ev.styleAt(0, 0)).toBeUndefined();
    expect(ev.styleAt(1, 0)).toEqual({ fill: '#FF0000', bold: true });
    expect(ev.styleAt(2, 0)).toEqual({ fill: '#FF0000' });
    expect(ev.styleAt(1, 1)).toEqual({ fill: '#FFFFFF' });
  });
});

describe('formula editing helpers', () => {
  it('scans references with colours', () => {
    const refs = scanReferences('=SUM(A1:B2)+LOG10(C3)+"D4"+Sheet2!$E$5+a1');
    expect(refs.map((x) => x.text)).toEqual(['A1:B2', 'C3', 'Sheet2!$E$5', 'a1']);
    expect(refs[1]!.color).not.toBe(refs[0]!.color);
  });

  it('toggles absolute references, detects point mode and autocomplete', () => {
    expect(toggleAbsolute('=A1+B2', 3)).toEqual({ text: '=$A$1+B2', caret: 5 });
    expect(toggleAbsolute('=$A$1', 5)!.text).toBe('=A$1');
    expect(canInsertReference('=SUM(', 5)).toBe(true);
    expect(canInsertReference('=A1', 3)).toBe(false);
    expect(functionPrefixAt('=1+VLO', 6)).toEqual({ start: 3, prefix: 'VLO' });
    expect(functionPrefixAt('="VLO', 5)).toBeUndefined();
    expect(activeFunction('=IF(A1,SUM(B1,', 14)).toEqual({ name: 'SUM', arg: 1 });
  });
});

describe('charts', () => {
  it('reads series and categories', () => {
    const { doc, sheet } = grid([
      ['', 'Sales', 'Cost'],
      ['Jan', 10, 4],
      ['Feb', 20, 8],
    ]);
    const data = chartData(doc, sheet, r('A1:C3'), 'column');
    expect(data.categories).toEqual(['Jan', 'Feb']);
    expect(data.series).toEqual([
      { name: 'Sales', values: [10, 20] },
      { name: 'Cost', values: [4, 8] },
    ]);
    expect(niceTicks(0, 23)).toEqual([0, 5, 10, 15, 20, 25]);
  });
});
