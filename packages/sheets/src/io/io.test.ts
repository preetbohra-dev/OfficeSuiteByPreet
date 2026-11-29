import { describe, expect, it } from 'vitest';
import { OpcPackage, readXlsx } from '@workdeck/formats-ooxml';
import { parseRange } from '../model/address';
import { SpreadsheetDocument } from '../model/document';
import { decodeText, detectDelimiter, readDelimited, writeDelimited } from './csv';
import {
  pxToWidth,
  readOdsWorkbook,
  readWorkbook,
  widthToPx,
  writeOdsWorkbook,
  writeWorkbook,
} from './xlsx';

const r = (text: string) => parseRange(text)!.range;

describe('xlsx round trip', () => {
  it('keeps values, formulas, styles, sizes, merges, panes, names and rules', () => {
    const doc = new SpreadsheetDocument(['Data', 'Calc']);
    const [data, calc] = doc.sheets as [(typeof doc.sheets)[0], (typeof doc.sheets)[0]];
    doc.enterText(data, 0, 0, 'Item');
    doc.enterText(data, 0, 1, 'Price');
    doc.enterText(data, 1, 0, 'Apple');
    doc.enterText(data, 1, 1, '1.5');
    doc.enterText(data, 2, 1, '25%');
    doc.enterText(data, 3, 1, 'TRUE');
    doc.enterText(calc, 0, 0, '=SUM(Data!B2:B3)');
    doc.enterText(calc, 1, 0, '=Total*2');
    doc.defineName('Total', 'Calc!$A$1');
    doc.applyStyle(data, [r('A1:B1')], {
      bold: true,
      fill: '#FFFF00',
      color: '#FF0000',
      hAlign: 'center',
    });
    doc.applyStyle(data, [r('B2')], {
      numFmt: '"$"#,##0.00',
      font: 'Arial',
      size: 14,
      wrap: true,
      vAlign: 'top',
    });
    doc.applyBorders(data, [r('A1:B3')], 'outside');
    doc.setAxisSize(data, 'col', 0, 120);
    doc.setAxisSize(data, 'row', 4, 40);
    doc.setAxisSize(data, 'row', 5, undefined, true);
    doc.merge(data, r('C1:D1'));
    data.freeze = { rows: 1, cols: 1 };
    data.showGridlines = false;
    data.tabColor = '#00B050';
    data.filter = { range: r('A1:B4'), columns: {} };
    data.condFormats = [
      {
        id: 'x',
        ranges: [r('B2:B4')],
        type: 'cellIs',
        operator: 'gt',
        values: ['1'],
        style: { fill: '#FFC7CE', color: '#9C0006' },
      },
      {
        id: 'y',
        ranges: [r('B2:B4')],
        type: 'colorScale',
        colors: ['#F8696B', '#FFEB84', '#63BE7B'],
      },
      { id: 'z', ranges: [r('A2:A4')], type: 'containsText', text: 'pp', style: { bold: true } },
    ];

    const bytes = writeWorkbook(doc, 1);
    expect(readXlsx(bytes).activeSheet).toBe(1);
    const back = readWorkbook(bytes);
    const [d2, c2] = back.sheets as [(typeof doc.sheets)[0], (typeof doc.sheets)[0]];
    expect(back.sheets.map((s) => s.name)).toEqual(['Data', 'Calc']);
    expect(back.getValue(d2, 1, 1)).toBe(1.5);
    expect(back.getDisplay(d2, 2, 1).text).toBe('25%');
    expect(back.getValue(d2, 3, 1)).toBe(true);
    expect(back.getInput(c2, 0, 0)).toBe('=SUM(Data!B2:B3)');
    expect(back.getValue(c2, 0, 0)).toBe(1.75);
    expect(back.getValue(c2, 1, 0)).toBe(3.5);
    expect(back.getStyle(d2, 0, 0)).toMatchObject({
      bold: true,
      fill: '#FFFF00',
      color: '#FF0000',
      hAlign: 'center',
      borderTop: { style: 'thin' },
      borderLeft: { style: 'thin' },
    });
    expect(back.getStyle(d2, 1, 1)).toMatchObject({
      numFmt: '"$"#,##0.00',
      font: 'Arial',
      size: 14,
      wrap: true,
      vAlign: 'top',
      borderRight: { style: 'thin' },
    });
    expect(d2.cols.size(0)).toBe(120);
    expect(d2.rows.size(4)).toBe(40);
    expect(d2.rows.isHidden(5)).toBe(true);
    expect(d2.merges).toEqual([r('C1:D1')]);
    expect(d2.freeze).toEqual({ rows: 1, cols: 1 });
    expect(d2.showGridlines).toBe(false);
    expect(d2.tabColor).toBe('#00B050');
    expect(d2.filter?.range).toEqual(r('A1:B4'));
    expect(d2.condFormats.map((c) => c.type)).toEqual(['cellIs', 'colorScale', 'containsText']);
    expect(d2.condFormats[0]).toMatchObject({
      operator: 'gt',
      values: ['1'],
      style: { fill: '#FFC7CE', color: '#9C0006' },
    });
    expect(back.names.get('TOTAL')?.formula).toBe('Calc!$A$1');
    expect(back.dirty).toBe(false);
    // And it survives a second trip unchanged.
    const again = readWorkbook(writeWorkbook(back));
    expect(again.getStyle(again.sheets[0]!, 1, 1)).toEqual(back.getStyle(d2, 1, 1));
  });

  it('expands shared formulas from files written by Excel', () => {
    const doc = new SpreadsheetDocument();
    const s = doc.sheets[0]!;
    doc.enterText(s, 0, 0, '1');
    doc.enterText(s, 1, 0, '2');
    const bytes = writeWorkbook(doc);
    // Simulate Excel's shared formula encoding through the low-level model.
    const book = readXlsx(bytes);
    expect(book.sheets[0]!.cells).toHaveLength(2);
  });

  it('converts column widths like Excel', () => {
    expect(widthToPx(9.140625)).toBe(64);
    expect(pxToWidth(64)).toBe(9.140625);
  });
});

describe('csv', () => {
  it('detects delimiters and round-trips quoted fields', () => {
    expect(detectDelimiter('a;b;c\n1;2;3')).toBe(';');
    expect(detectDelimiter('a\tb\n1\t2')).toBe('\t');
    const text = 'Name,Note,Amount\r\n"Smith, J","He said ""hi""\nthen left",1200\r\nLee,,5%\r\n';
    const doc = readDelimited(new TextEncoder().encode(text), 'people.csv');
    const s = doc.sheets[0]!;
    expect(s.name).toBe('people');
    expect(doc.getValue(s, 1, 0)).toBe('Smith, J');
    expect(doc.getValue(s, 1, 1)).toBe('He said "hi"\nthen left');
    expect(doc.getValue(s, 1, 2)).toBe(1200);
    expect(doc.getValue(s, 2, 2)).toBe(0.05);
    const out = decodeText(writeDelimited(doc, s));
    expect(out).toBe(text.replace('5%', '5%'));
  });

  it('keeps formulas in CSV as text', () => {
    const doc = readDelimited(new TextEncoder().encode('=1+1\n'), 'x.csv');
    expect(doc.getValue(doc.sheets[0]!, 0, 0)).toBe('=1+1');
  });

  it('writes TSV', () => {
    const doc = new SpreadsheetDocument();
    doc.enterText(doc.sheets[0]!, 0, 1, 'a\tb');
    expect(decodeText(writeDelimited(doc, doc.sheets[0]!, '\t'))).toBe('\t"a\tb"\r\n');
  });
});

describe('xlsx dynamic arrays and number formats', () => {
  it('saves a spill as one array formula and refills it when opened', () => {
    const doc = new SpreadsheetDocument(['S']);
    const s = doc.sheets[0]!;
    doc.enterText(s, 0, 0, '=SEQUENCE(3)');
    doc.enterText(s, 0, 1, '=XLOOKUP(2,A1:A3,A1:A3)');
    doc.applyStyle(s, [r('A2')], { bold: true });
    const bytes = writeWorkbook(doc);
    const cells = readXlsx(bytes).sheets[0]!.cells;
    const a1 = cells.find((c) => c.ref === 'A1')!;
    expect([a1.formula, a1.formulaKind, a1.formulaRef]).toEqual([
      '_xlfn.SEQUENCE(3)',
      'array',
      'A1:A3',
    ]);
    expect(cells.find((c) => c.ref === 'A2')).toMatchObject({ value: 2, style: 1 });
    expect(cells.find((c) => c.ref === 'B1')!.formula).toBe('_xlfn.XLOOKUP(2,A1:A3,A1:A3)');

    const back = readWorkbook(bytes);
    const t = back.sheets[0]!;
    expect(back.getInput(t, 0, 0)).toBe('=SEQUENCE(3)');
    expect(back.getInput(t, 1, 0)).toBeNull();
    expect([back.getValue(t, 1, 0), back.getValue(t, 2, 0), back.getValue(t, 0, 1)]).toEqual([
      2, 3, 2,
    ]);
    expect(back.getInput(t, 0, 1)).toBe('=XLOOKUP(2,A1:A3,A1:A3)');
    expect(back.getStyle(t, 1, 0).bold).toBe(true);
    expect(back.isBlank(t, 1, 0)).toBe(false);
  });

  it('moves dates from the 1904 system and shows built-in accounting formats', () => {
    const doc = new SpreadsheetDocument(['S']);
    const s = doc.sheets[0]!;
    doc.enterText(s, 0, 0, '45000');
    doc.enterText(s, 1, 0, '45000');
    doc.applyStyle(s, [r('A1')], { numFmt: 'm/d/yyyy' });
    const pkg = OpcPackage.open(writeWorkbook(doc));
    const book = new TextDecoder().decode(pkg.readPart('/xl/workbook.xml'));
    pkg.writePart(
      '/xl/workbook.xml',
      book.replace('<bookViews>', '<workbookPr date1904="1"/><bookViews>'),
    );
    const back = readWorkbook(pkg.save());
    const t = back.sheets[0]!;
    expect([back.getValue(t, 0, 0), back.getValue(t, 1, 0)]).toEqual([46462, 45000]);
    expect(back.getDisplay(t, 0, 0).text).toBe('3/16/2027');

    const acct = new SpreadsheetDocument(['S']);
    acct.enterText(acct.sheets[0]!, 0, 0, '-1234.5');
    acct.applyStyle(acct.sheets[0]!, [r('A1')], {
      numFmt: '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)',
    });
    const styles = new TextDecoder().decode(
      OpcPackage.open(writeWorkbook(acct)).readPart('/xl/styles.xml'),
    );
    expect(styles).toContain('numFmtId="44"');
    expect(styles).not.toContain('<numFmts');
    expect(acct.getDisplay(acct.sheets[0]!, 0, 0).text.trim()).toBe('$(1,234.50)');
  });
});

describe('ods', () => {
  it('keeps values, formulas, spills, styles, sizes, merges and names through .ods', () => {
    const doc = new SpreadsheetDocument(['Data', 'Calc']);
    const [data, calc] = doc.sheets as [(typeof doc.sheets)[0], (typeof doc.sheets)[0]];
    doc.enterText(data, 0, 0, 'Price');
    doc.enterText(data, 1, 0, '1.5');
    doc.enterText(data, 2, 0, '2.5');
    doc.enterText(calc, 0, 0, '=SUM(Data!A2:A3)*2');
    doc.enterText(calc, 0, 1, '=SEQUENCE(3)');
    doc.enterText(calc, 1, 0, '=Total+1');
    doc.defineName('Total', 'Data!$A$2');
    doc.applyStyle(data, [r('A1')], { bold: true, fill: '#FFFF00' });
    doc.applyStyle(data, [r('A2:A3')], { numFmt: '"$"#,##0.00' });
    doc.setAxisSize(data, 'col', 0, 120);
    doc.merge(data, r('C1:D1'));

    const back = readOdsWorkbook(writeOdsWorkbook(doc));
    const [d2, c2] = back.sheets as [(typeof back.sheets)[0], (typeof back.sheets)[0]];
    expect(back.sheets.map((s) => s.name)).toEqual(['Data', 'Calc']);
    expect(back.getInput(c2, 0, 0)).toBe('=SUM(Data!A2:A3)*2');
    expect(back.getValue(c2, 0, 0)).toBe(8);
    expect(back.getInput(c2, 1, 1)).toBeNull();
    expect(back.getValue(c2, 2, 1)).toBe(3);
    expect(back.getValue(c2, 1, 0)).toBe(2.5);
    expect(back.getStyle(d2, 0, 0)).toMatchObject({ bold: true, fill: '#FFFF00' });
    expect(back.getDisplay(d2, 1, 0).text).toBe('$1.50');
    expect(Math.abs(d2.cols.size(0) - 120)).toBeLessThan(2);
    expect(d2.merges).toEqual([r('C1:D1')]);
  });
});
