import { describe, expect, it } from 'vitest';
import { detectDocument } from '../detect';
import { OoxmlError } from '../errors';
import { CT, REL } from '../namespaces';
import { OpcPackage } from '../opc';
import { contentTypes, R_TYPE, rels, XML_DECL, zipOf } from '../test-fixtures';
import { columnIndex, columnName, formatCellRef, parseCellRef } from './cell-ref';
import { decodeExcelString, encodeExcelString, getCell } from './model';
import { readXlsx } from './reader';
import { writeXlsx } from './writer';

const X = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function xlsxOf(sheets: Record<string, string>, sst: string, workbookPr = ''): Uint8Array {
  const names = Object.keys(sheets);
  const files: Record<string, string> = {
    '[Content_Types].xml': contentTypes({
      '/xl/workbook.xml': CT.xlsxMain,
      '/xl/sharedStrings.xml': CT.xlsxSharedStrings,
      ...Object.fromEntries(
        names.map((_, i) => [`/xl/worksheets/sheet${i + 1}.xml`, CT.xlsxWorksheet]),
      ),
    }),
    '_rels/.rels': rels([['rId1', R_TYPE + 'officeDocument', 'xl/workbook.xml']]),
    'xl/workbook.xml': `${XML_DECL}<workbook xmlns="${X}" xmlns:r="${RNS}">${workbookPr}<sheets>${names
      .map(
        (n, i) =>
          `<sheet name="${n}" sheetId="${i + 1}" r:id="rId${i + 1}"${i === 1 ? ' state="hidden"' : ''}/>`,
      )
      .join('')}</sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': rels([
      ...names.map((_, i): [string, string, string] => [
        `rId${i + 1}`,
        R_TYPE + 'worksheet',
        // Mix relative and absolute targets.
        i % 2 ? `/xl/worksheets/sheet${i + 1}.xml` : `worksheets/sheet${i + 1}.xml`,
      ]),
      ['rIdS', R_TYPE + 'sharedStrings', 'sharedStrings.xml'],
    ]),
    'xl/sharedStrings.xml': `${XML_DECL}<sst xmlns="${X}">${sst}</sst>`,
  };
  names.forEach((n, i) => {
    files[`xl/worksheets/sheet${i + 1}.xml`] =
      `${XML_DECL}<worksheet xmlns="${X}"><sheetData>${sheets[n]}</sheetData></worksheet>`;
  });
  return zipOf(files);
}

describe('cell references', () => {
  it('converts columns and references', () => {
    expect([0, 25, 26, 701, 702, 16383].map(columnName)).toEqual([
      'A',
      'Z',
      'AA',
      'ZZ',
      'AAA',
      'XFD',
    ]);
    expect(['A', 'z', 'AA', 'XFD'].map(columnIndex)).toEqual([0, 25, 26, 16383]);
    expect(parseCellRef('$B$12')).toEqual({ row: 11, col: 1 });
    expect(parseCellRef('A0')).toBeUndefined();
    expect(parseCellRef('1A')).toBeUndefined();
    expect(formatCellRef({ row: 0, col: 27 })).toBe('AB1');
  });

  it('round-trips Excel _xHHHH_ escapes', () => {
    expect(decodeExcelString('a_x000D_b_x005F_x0041_')).toBe('a\rb_x0041_');
    const tricky = 'tab\u0001 _x0041_ end';
    expect(encodeExcelString(tricky)).toBe('tab_x0001_ _x005F_x0041_ end');
    expect(decodeExcelString(encodeExcelString(tricky))).toBe(tricky);
  });
});

describe('readXlsx', () => {
  it('reads sheets, shared strings, all value types, formulas and references', () => {
    const wb = readXlsx(
      xlsxOf(
        {
          Data:
            `<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1"><v>3.5</v></c><c r="C1" t="b"><v>1</v></c><c r="D1" t="e"><v>#DIV/0!</v></c></row>` +
            `<row r="3"><c r="A3" t="inlineStr"><is><t>inline</t></is></c><c r="B3"><f>SUM(B1:B2)</f><v>3.5</v></c><c r="C3" t="str"><f>A1&amp;"!"</f><v>hello!</v></c><c r="D3" s="1"/></row>` +
            // Cells and rows without r attributes follow their predecessors.
            `<row><c t="s"><v>1</v></c><c><v>-1E-3</v></c></row>` +
            `<row r="10"><c r="B10"><f t="shared" ref="B10:B11" si="0">A10*2</f><v>0</v></c></row>` +
            `<row r="11"><c r="B11"><f t="shared" si="0"/><v>0</v></c></row>`,
          Hidden: `<row r="1"><c r="A1" t="s"><v>2</v></c></row>`,
        },
        `<si><t>hello</t></si><si><r><t>rich </t></r><r><rPr><b/></rPr><t>text</t></r><rPh><t>phonetic</t></rPh></si><si><t xml:space="preserve"> x_x000A_y </t></si>`,
      ),
    );
    expect(wb.sharedStrings).toEqual(['hello', 'rich text', ' x\ny ']);
    expect(wb.sheets.map((s) => [s.name, s.state, s.partName])).toEqual([
      ['Data', 'visible', '/xl/worksheets/sheet1.xml'],
      ['Hidden', 'hidden', '/xl/worksheets/sheet2.xml'],
    ]);
    const data = wb.sheets[0]!;
    expect(data.cells.map((c) => [c.ref, c.value])).toEqual([
      ['A1', 'hello'],
      ['B1', 3.5],
      ['C1', true],
      ['D1', { error: '#DIV/0!' }],
      ['A3', 'inline'],
      ['B3', 3.5],
      ['C3', 'hello!'],
      ['D3', null],
      ['A4', 'rich text'],
      ['B4', -0.001],
      ['B10', 0],
      ['B11', 0],
    ]);
    expect(getCell(data, 'b3')).toMatchObject({
      formula: 'SUM(B1:B2)',
      formulaKind: 'normal',
      row: 2,
      col: 1,
    });
    expect(getCell(data, 'C3')!.formula).toBe('A1&"!"');
    expect(getCell(data, 'B10')).toMatchObject({
      formula: 'A10*2',
      formulaKind: 'shared',
      sharedIndex: 0,
    });
    expect(getCell(data, 'B11')).toMatchObject({ formulaKind: 'shared', sharedIndex: 0 });
    expect(getCell(data, 'B11')!.formula).toBeUndefined();
    expect(wb.sheets[1]!.cells[0]!.value).toBe(' x\ny ');
  });
});

describe('writeXlsx', () => {
  it('writes values and formulas that read back', () => {
    const bytes = writeXlsx({
      sheets: [
        {
          name: 'Numbers & Text',
          rows: [
            ['Item', 'Qty', 'Price', 'Total'],
            ['Apple', 3, 0.5, { formula: '=B2*C2', value: 1.5 }],
            ['Pear', 2, 0.75, { formula: 'B3*C3' }],
            [null, undefined, true, { error: '#N/A' }],
            [' spaced ', 'Apple', false, { formula: 'IF(C4,"yes","no")', value: 'yes' }],
          ],
        },
        { name: 'Empty', rows: [] },
      ],
      coreProperties: { title: 'Book', creator: 'Me' },
    });
    expect(detectDocument(bytes).kind).toBe('xlsx');
    const pkg = OpcPackage.open(bytes);
    for (const part of pkg.partNames) expect(pkg.getContentType(part), part).toBeDefined();
    expect(pkg.findRelatedPart('/xl/workbook.xml', REL.styles)).toBe('/xl/styles.xml');

    const wb = readXlsx(bytes);
    expect(wb.sheets.map((s) => s.name)).toEqual(['Numbers & Text', 'Empty']);
    expect(wb.sharedStrings).toEqual([
      'Item',
      'Qty',
      'Price',
      'Total',
      'Apple',
      'Pear',
      ' spaced ',
    ]);
    const s = wb.sheets[0]!;
    expect(s.cells.map((c) => [c.ref, c.value, c.formula])).toEqual([
      ['A1', 'Item', undefined],
      ['B1', 'Qty', undefined],
      ['C1', 'Price', undefined],
      ['D1', 'Total', undefined],
      ['A2', 'Apple', undefined],
      ['B2', 3, undefined],
      ['C2', 0.5, undefined],
      ['D2', 1.5, 'B2*C2'],
      ['A3', 'Pear', undefined],
      ['B3', 2, undefined],
      ['C3', 0.75, undefined],
      ['D3', null, 'B3*C3'],
      ['C4', true, undefined],
      ['D4', { error: '#N/A' }, undefined],
      ['A5', ' spaced ', undefined],
      ['B5', 'Apple', undefined],
      ['C5', false, undefined],
      ['D5', 'yes', 'IF(C4,"yes","no")'],
    ]);
    expect(wb.sheets[1]!.cells).toEqual([]);
    expect(wb.coreProperties.title).toBe('Book');
    const sheetXml = new TextDecoder().decode(pkg.readPart('/xl/worksheets/sheet1.xml'));
    expect(sheetXml).toContain('<dimension ref="A1:D5"/>');
  });

  it('validates sheet names', () => {
    for (const name of ['', 'a/b', 'x'.repeat(32), "'quoted'", 'Sheet[1]']) {
      expect(() => writeXlsx({ sheets: [{ name, rows: [] }] }), name).toThrow(OoxmlError);
    }
    expect(() =>
      writeXlsx({
        sheets: [
          { name: 'A', rows: [] },
          { name: 'a', rows: [] },
        ],
      }),
    ).toThrow(/Duplicate/);
    expect(() => writeXlsx({ sheets: [] })).toThrow(OoxmlError);
  });
});

describe('xlsx dates and dynamic arrays', () => {
  it('reads t="d" ISO dates as serial numbers and notes the 1904 date system', () => {
    const wb = readXlsx(
      xlsxOf(
        {
          S: '<row r="1"><c r="A1" t="d"><v>2023-03-15T18:00:00</v></c><c r="B1" t="d"><v>1900-01-01</v></c><c r="C1" t="d"><v>soon</v></c></row>',
        },
        '',
        '<workbookPr date1904="1"/>',
      ),
    );
    expect(wb.sheets[0]!.cells.map((c) => c.value)).toEqual([45000.75, 1, 'soon']);
    expect(wb.date1904).toBe(true);
    expect(readXlsx(xlsxOf({ S: '' }, '')).date1904).toBeUndefined();
  });

  it('writes spilling formulas as dynamic arrays with their metadata', () => {
    const pkg = OpcPackage.open(
      writeXlsx({
        sheets: [
          { name: 'S', rows: [[{ formula: 'SEQUENCE(2)', value: 1, spill: 'A1:A2' }], [2]] },
        ],
      }),
    );
    const sheet = new TextDecoder().decode(pkg.readPart('/xl/worksheets/sheet1.xml'));
    expect(sheet).toContain(
      '<c r="A1" cm="1"><f t="array" ref="A1:A2">SEQUENCE(2)</f><v>1</v></c>',
    );
    expect(pkg.getContentType('/xl/metadata.xml')).toBe(CT.xlsxSheetMetadata);
    expect(pkg.findRelatedPart('/xl/workbook.xml', REL.sheetMetadata)).toBe('/xl/metadata.xml');
    const plain = OpcPackage.open(
      writeXlsx({ sheets: [{ name: 'S', rows: [[{ formula: 'A2' }]] }] }),
    );
    expect(plain.hasPart('/xl/metadata.xml')).toBe(false);
  });
});
