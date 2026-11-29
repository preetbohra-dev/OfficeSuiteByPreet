import { writeZip, type XlsxCell, type XlsxWriteInput } from '@workdeck/formats-ooxml';
import { describe, expect, it } from 'vitest';
import { fromOpenFormula, toOpenFormula } from './ods-formula';
import { readOds } from './ods-reader';
import { writeOds } from './ods-writer';
import { MIMETYPES, ODF_XMLNS } from './package';

const enc = (s: string) => new TextEncoder().encode(s);
const byRef = (cells: XlsxCell[]) => new Map(cells.map((c) => [c.ref, c]));

describe('OpenFormula conversion', () => {
  it('reads ODF references, separators and arrays', () => {
    expect(fromOpenFormula('of:=SUM([.A1:.B2];[Sheet2.C3])')).toBe('SUM(A1:B2,Sheet2!C3)');
    expect(fromOpenFormula("of:=['My Data'.$A$1]*2")).toBe("'My Data'!$A$1*2");
    expect(fromOpenFormula('of:=IF([.A1]>0;"a;b";{1;2|3;4})')).toBe('IF(A1>0,"a;b",{1,2;3,4})');
    expect(fromOpenFormula('=[$Sheet1.$A$1:.$B$2]')).toBe('Sheet1!$A$1:$B$2');
  });

  it('writes Excel formulas as OpenFormula, leaving functions and strings alone', () => {
    expect(toOpenFormula('SUM(A1:B2,Sheet2!C3)')).toBe('of:=SUM([.A1:.B2];[Sheet2.C3])');
    expect(toOpenFormula('=LOG10(A1)+ATAN2(B1,C1)')).toBe('of:=LOG10([.A1])+ATAN2([.B1];[.C1])');
    expect(toOpenFormula('CONCAT("A1,B2",$A$1)')).toBe('of:=CONCAT("A1,B2";[.$A$1])');
    expect(toOpenFormula("'Q1 Sales'!A1+v.2!B1")).toBe("of:=['Q1 Sales'.A1]+['v.2'.B1]");
    expect(toOpenFormula('{1,2;3,4}')).toBe('of:={1;2|3;4}');
  });

  it('round-trips a formula through both directions', () => {
    for (const f of [
      'SUM(A1:A3)/COUNT(Data!B:B)',
      'VLOOKUP(A2,Prices!$A$1:$C$9,3,FALSE)',
      'A1&"x,y"',
    ]) {
      expect(fromOpenFormula(toOpenFormula(f))).toBe(f);
    }
  });
});

function sample(): XlsxWriteInput {
  return {
    coreProperties: { title: 'Budget' },
    formats: [
      {},
      { numFmt: '#,##0.00', font: { bold: true, color: '#FF0000', name: 'Arial', size: 14 } },
      {
        numFmt: '0%',
        fill: '#FFFF00',
        alignment: { horizontal: 'center', vertical: 'top', wrapText: true },
      },
      {
        numFmt: 'm/d/yyyy',
        border: {
          top: { style: 'thin', color: '#000000' },
          bottom: { style: 'thick', color: '#0000FF' },
        },
      },
      { numFmt: '"$"#,##0.00' },
      { numFmt: 'h:mm AM/PM' },
    ],
    sheets: [
      {
        name: 'Data',
        rows: [
          ['Item', { value: 1234.5, style: 1 }, { value: 0.25, style: 2 }],
          [{ value: 'two\nlines' }, true, { value: 45000, style: 3 }],
          [
            { formula: 'SUM(B1:B2)', value: 1235.5 },
            { formula: 'Other!A1*2', value: 84 },
            { value: 9.5, style: 4 },
          ],
          [{ value: 0.75, style: 5 }],
        ],
        columns: [
          { min: 0, max: 0, width: 20 },
          { min: 2, max: 2, width: 10, hidden: true },
        ],
        rowInfo: [
          { index: 1, height: 30 },
          { index: 5, hidden: true },
        ],
        merges: ['A6:B7'],
      },
      { name: 'Other', rows: [[42]], state: 'hidden' },
    ],
    definedNames: [
      { name: 'Total', formula: 'Data!$A$3' },
      { name: 'Double', formula: 'Other!$A$1*2' },
    ],
  };
}

describe('writeOds / readOds', () => {
  it('round-trips values, formulas, formats, sizes, merges, sheets and names', () => {
    const book = readOds(writeOds(sample()));
    expect(book.coreProperties.title).toBe('Budget');
    expect(book.sheets.map((s) => [s.name, s.state])).toEqual([
      ['Data', 'visible'],
      ['Other', 'hidden'],
    ]);
    const cells = byRef(book.sheets[0]!.cells);
    expect(cells.get('A1')!.value).toBe('Item');
    expect(cells.get('A2')!.value).toBe('two\nlines');
    expect(cells.get('B2')!.value).toBe(true);
    expect(cells.get('A3')).toMatchObject({ formula: 'SUM(B1:B2)', value: 1235.5 });
    expect(cells.get('B3')).toMatchObject({ formula: 'Other!A1*2', value: 84 });

    const fmt = (ref: string) => book.formats[cells.get(ref)!.style!]!;
    expect(fmt('B1')).toEqual({
      numFmt: '#,##0.00',
      font: { bold: true, color: '#FF0000', name: 'Arial', size: 14 },
    });
    expect(fmt('C1')).toEqual({
      numFmt: '0%',
      fill: '#FFFF00',
      alignment: { horizontal: 'center', vertical: 'top', wrapText: true },
    });
    expect(fmt('C2')).toMatchObject({
      numFmt: 'm/d/yyyy',
      border: {
        top: { style: 'thin', color: '#000000' },
        bottom: { style: 'thick', color: '#0000FF' },
      },
    });
    expect(fmt('C3').numFmt).toBe('"$"#,##0.00');
    expect(fmt('A4').numFmt).toBe('h:mm AM/PM');

    const data = book.sheets[0]!;
    expect(data.columns).toEqual([
      { min: 0, max: 0, width: 20 },
      { min: 2, max: 2, width: 10, hidden: true },
    ]);
    expect(data.rows).toEqual([
      { index: 1, height: 30 },
      { index: 5, hidden: true },
    ]);
    expect(data.merges).toEqual(['A6:B7']);
    expect(book.definedNames).toEqual([
      { name: 'Total', formula: 'Data!$A$3' },
      { name: 'Double', formula: 'Other!$A$1*2' },
    ]);
    expect(byRef(book.sheets[1]!.cells).get('A1')!.value).toBe(42);
  });

  it('writes an empty workbook that reads back empty', () => {
    const book = readOds(writeOds({ sheets: [{ name: 'Sheet1', rows: [] }] }));
    expect(book.sheets).toHaveLength(1);
    expect(book.sheets[0]!.cells).toEqual([]);
  });
});

function libreOffice(content: string): Uint8Array {
  const ns = Object.entries(ODF_XMLNS)
    .map(([k, v]) => `${k}="${v}"`)
    .join(' ');
  return writeZip([
    { name: 'mimetype', data: enc(MIMETYPES.ods) },
    {
      name: 'content.xml',
      data: enc(
        `<?xml version="1.0"?><office:document-content ${ns}>${content}</office:document-content>`,
      ),
    },
  ]);
}

describe('readOds on LibreOffice files', () => {
  it('reads repeats, dates, times, column styles, covered cells and negative number maps', () => {
    const content =
      '<office:automatic-styles>' +
      '<number:number-style style:name="N2P0"><number:number number:decimal-places="2" number:min-integer-digits="1" number:grouping="true"/></number:number-style>' +
      '<number:number-style style:name="N2"><style:text-properties fo:color="#ff0000"/><number:text>-</number:text><number:number number:decimal-places="2" number:min-integer-digits="1" number:grouping="true"/><style:map style:condition="value()&gt;=0" style:apply-style-name="N2P0"/></number:number-style>' +
      '<style:style style:name="ce1" style:family="table-cell" style:data-style-name="N2"/>' +
      '<style:style style:name="ce2" style:family="table-cell"><style:table-cell-properties fo:background-color="#c0c0c0"/></style:style>' +
      '<style:style style:name="co1" style:family="table-column"><style:table-column-properties style:column-width="2.258cm"/></style:style>' +
      '</office:automatic-styles>' +
      '<office:body><office:spreadsheet><table:table table:name="Sheet1">' +
      '<table:table-column table:style-name="co1" table:default-cell-style-name="ce2"/><table:table-column table:number-columns-repeated="1023"/>' +
      '<table:table-row><table:table-cell table:style-name="ce1" office:value-type="float" office:value="-1234.5"><text:p>-1,234.50</text:p></table:table-cell>' +
      '<table:table-cell table:number-columns-repeated="2" office:value-type="float" office:value="7"><text:p>7</text:p></table:table-cell>' +
      '<table:table-cell office:value-type="date" office:date-value="2023-03-15T18:00:00"><text:p>x</text:p></table:table-cell>' +
      '<table:table-cell office:value-type="time" office:time-value="PT13H30M00S"><text:p>x</text:p></table:table-cell>' +
      '<table:table-cell office:value-type="percentage" office:value="0.5"><text:p>50%</text:p></table:table-cell>' +
      '<table:table-cell table:number-columns-repeated="1018"/></table:table-row>' +
      '<table:table-row table:number-rows-repeated="3"><table:table-cell table:number-columns-repeated="1024"/></table:table-row>' +
      '<table:table-row><table:table-cell office:value-type="string" table:number-columns-spanned="2"><text:p>a<text:s text:c="2"/>b</text:p></table:table-cell><table:covered-table-cell/>' +
      '<table:table-cell table:formula="of:=SUM([.B1:.C1])" office:value-type="float" office:value="14"/></table:table-row>' +
      '<table:table-row table:number-rows-repeated="1048570"><table:table-cell table:number-columns-repeated="1024"/></table:table-row>' +
      '</table:table>' +
      '<table:named-expressions><table:named-range table:name="Sevens" table:cell-range-address="$Sheet1.$B$1:.$C$1"/></table:named-expressions>' +
      '</office:spreadsheet></office:body>';
    const book = readOds(libreOffice(content));
    const sheet = book.sheets[0]!;
    const cells = byRef(sheet.cells);
    expect(cells.get('A1')!.value).toBe(-1234.5);
    expect(book.formats[cells.get('A1')!.style!]!.numFmt).toBe('#,##0.00;[Red]-#,##0.00');
    expect([cells.get('B1')!.value, cells.get('C1')!.value]).toEqual([7, 7]);
    expect(cells.get('D1')!.value).toBe(45000.75);
    expect(cells.get('E1')!.value).toBeCloseTo(13.5 / 24);
    expect(cells.get('F1')!.value).toBe(0.5);
    expect(cells.get('A5')!.value).toBe('a  b');
    expect(sheet.merges).toEqual(['A5:B5']);
    expect(cells.get('C5')).toMatchObject({ formula: 'SUM(B1:C1)', value: 14 });
    // Column A's default cell style colours its cells; empty padding rows add nothing.
    expect(book.formats[cells.get('A5')!.style!]!.fill).toBe('#C0C0C0');
    expect(sheet.cells.length).toBeLessThan(20);
    expect(sheet.columns?.[0]).toMatchObject({ min: 0, max: 0 });
    expect(sheet.columns![0]!.width).toBeCloseTo(12.19, 1);
    expect(book.definedNames).toEqual([{ name: 'Sevens', formula: 'Sheet1!$B$1:$C$1' }]);
  });

  it('rejects text documents and broken files', () => {
    expect(() => readOds(enc('not a zip'))).toThrow();
    const odt = writeZip([
      { name: 'mimetype', data: enc(MIMETYPES.odt) },
      { name: 'content.xml', data: enc('<x/>') },
    ]);
    expect(() => readOds(odt)).toThrow(/Expected/);
  });
});
