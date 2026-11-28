import { addDocProps, type CoreProperties } from '../core-properties';
import { OoxmlError } from '../errors';
import { CT, NS, REL } from '../namespaces';
import { OpcPackage } from '../opc';
import { createDocument, el, type XmlElement } from '../xml';
import { formatCellRef } from './cell-ref';
import { encodeExcelString, type CellValue } from './model';

/** A value, or a formula (without or with leading `=`) with an optional cached result. */
export type CellInput = CellValue | undefined | { formula: string; value?: CellValue };

export interface XlsxSheetInput {
  name: string;
  /** Rows of cells starting at A1. `null`/`undefined` leave a cell empty. */
  rows: CellInput[][];
}

export interface XlsxWriteInput {
  sheets: XlsxSheetInput[];
  coreProperties?: CoreProperties;
}

const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="${NS.x}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles><dxfs count="0"/><tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/></styleSheet>`;

const INVALID_SHEET_NAME = /[\\/?*[\]:]/;

function validateSheetNames(sheets: XlsxSheetInput[]): void {
  if (sheets.length === 0) {
    throw new OoxmlError('invalid-input', 'A workbook needs at least one sheet.');
  }
  const seen = new Set<string>();
  for (const { name } of sheets) {
    if (
      name.length === 0 ||
      name.length > 31 ||
      INVALID_SHEET_NAME.test(name) ||
      name.startsWith("'") ||
      name.endsWith("'")
    ) {
      throw new OoxmlError('invalid-input', `Invalid sheet name "${name}".`);
    }
    const key = name.toLowerCase();
    if (seen.has(key)) throw new OoxmlError('invalid-input', `Duplicate sheet name "${name}".`);
    seen.add(key);
  }
}

class SharedStrings {
  readonly items: string[] = [];
  private readonly index = new Map<string, number>();
  count = 0;

  add(value: string): number {
    this.count++;
    let i = this.index.get(value);
    if (i === undefined) {
      i = this.items.length;
      this.items.push(value);
      this.index.set(value, i);
    }
    return i;
  }
}

function valueAttrs(value: CellValue): { t?: string; v?: string } {
  if (value === null) return {};
  if (typeof value === 'boolean') return { t: 'b', v: value ? '1' : '0' };
  if (typeof value === 'number') {
    return Number.isFinite(value) ? { v: String(value) } : { t: 'e', v: '#NUM!' };
  }
  if (typeof value === 'object') return { t: 'e', v: value.error };
  return { t: 'str', v: value };
}

function cellXml(ref: string, input: CellInput, strings: SharedStrings): XmlElement | undefined {
  if (input === null || input === undefined) return undefined;
  if (typeof input === 'object' && 'formula' in input) {
    const formula = input.formula.replace(/^=/, '');
    const { t, v } = valueAttrs(input.value ?? null);
    return el(
      'c',
      { r: ref, t },
      el('f', {}, formula),
      v !== undefined && el('v', {}, t === 'str' ? encodeExcelString(v) : v),
    );
  }
  if (typeof input === 'string') {
    return el('c', { r: ref, t: 's' }, el('v', {}, String(strings.add(input))));
  }
  const { t, v } = valueAttrs(input);
  return el('c', { r: ref, t }, v !== undefined && el('v', {}, v));
}

function worksheetXml(sheet: XlsxSheetInput, strings: SharedStrings): XmlElement {
  let maxCol = 0;
  let maxRow = 0;
  const rows: XmlElement[] = [];
  sheet.rows.forEach((cells, r) => {
    const cellEls: XmlElement[] = [];
    cells.forEach((input, c) => {
      const cell = cellXml(formatCellRef({ row: r, col: c }), input, strings);
      if (!cell) return;
      cellEls.push(cell);
      maxCol = Math.max(maxCol, c);
      maxRow = Math.max(maxRow, r);
    });
    if (cellEls.length) rows.push(el('row', { r: r + 1 }, cellEls));
  });
  const dimension = rows.length === 0 ? 'A1' : `A1:${formatCellRef({ row: maxRow, col: maxCol })}`;
  return el(
    'worksheet',
    { xmlns: NS.x, 'xmlns:r': NS.r },
    el('dimension', { ref: dimension }),
    el('sheetData', {}, rows),
  );
}

/** Creates a new .xlsx package from sheets of values and formulas. */
export function createXlsxPackage(input: XlsxWriteInput): OpcPackage {
  validateSheetNames(input.sheets);
  const pkg = OpcPackage.create();
  const book = '/xl/workbook.xml';
  const strings = new SharedStrings();
  const sheetEls: XmlElement[] = [];

  input.sheets.forEach((sheet, i) => {
    const part = `/xl/worksheets/sheet${i + 1}.xml`;
    pkg.writeXml(part, createDocument(worksheetXml(sheet, strings)), CT.xlsxWorksheet);
    const rel = pkg.addRelationship(book, REL.worksheet, part);
    sheetEls.push(el('sheet', { name: sheet.name, sheetId: i + 1, 'r:id': rel.id }));
  });

  pkg.writePart('/xl/styles.xml', STYLES, CT.xlsxStyles);
  pkg.addRelationship(book, REL.styles, '/xl/styles.xml');
  if (strings.items.length) {
    const sst = el(
      'sst',
      { xmlns: NS.x, count: strings.count, uniqueCount: strings.items.length },
      strings.items.map((s) => {
        const text = encodeExcelString(s);
        const preserve = /^\s|\s$|\n/.test(text) ? { 'xml:space': 'preserve' } : {};
        return el('si', {}, el('t', preserve, text));
      }),
    );
    pkg.writeXml('/xl/sharedStrings.xml', createDocument(sst), CT.xlsxSharedStrings);
    pkg.addRelationship(book, REL.sharedStrings, '/xl/sharedStrings.xml');
  }

  const workbook = el(
    'workbook',
    { xmlns: NS.x, 'xmlns:r': NS.r },
    el('bookViews', {}, el('workbookView', { activeTab: 0 })),
    el('sheets', {}, sheetEls),
    el('calcPr', { calcId: 191029, fullCalcOnLoad: 1 }),
  );
  pkg.writeXml(book, createDocument(workbook), CT.xlsxMain);
  pkg.addRelationship('/', REL.officeDocument, book);
  addDocProps(pkg, input.coreProperties ?? {});
  return pkg;
}

/** Creates a new .xlsx file from sheets of values and formulas. */
export function writeXlsx(input: XlsxWriteInput): Uint8Array {
  return createXlsxPackage(input).save();
}
