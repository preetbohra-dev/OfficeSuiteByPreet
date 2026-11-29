import { addDocProps, type CoreProperties } from '../core-properties';
import { OoxmlError } from '../errors';
import { CT, NS, REL } from '../namespaces';
import { OpcPackage } from '../opc';
import { createDocument, el, type XmlElement } from '../xml';
import { formatCellRef, parseCellRef } from './cell-ref';
import {
  encodeExcelString,
  type CellValue,
  type XlsxCellFormat,
  type XlsxColor,
  type XlsxColumn,
  type XlsxConditionalFormat,
  type XlsxDefinedName,
  type XlsxRow,
} from './model';
import { buildStyles } from './styles';

/**
 * A value, or a formula (without or with leading `=`) with an optional cached result.
 * `style` is an index into `XlsxWriteInput.formats`.
 */
export type CellInput =
  | CellValue
  | undefined
  | {
      formula: string;
      value?: CellValue;
      style?: number;
      /** A dynamic array formula and the range it spills into, e.g. `A1:A10`. */
      spill?: string;
    }
  | { value: CellValue; style?: number; formula?: undefined };

export interface XlsxSheetInput {
  name: string;
  /** Rows of cells starting at A1. `null`/`undefined` (or array holes) leave a cell empty. */
  rows: CellInput[][];
  state?: 'visible' | 'hidden' | 'veryHidden';
  columns?: XlsxColumn[];
  /** Row heights, hidden rows and row styles. */
  rowInfo?: XlsxRow[];
  merges?: string[];
  freeze?: { rows: number; cols: number };
  showGridLines?: boolean;
  showHeadings?: boolean;
  tabColor?: XlsxColor;
  autoFilter?: string;
  conditionalFormats?: XlsxConditionalFormat[];
  /** Default row height in points. */
  defaultRowHeight?: number;
}

export interface XlsxWriteInput {
  sheets: XlsxSheetInput[];
  coreProperties?: CoreProperties;
  /** Cell formats; `formats[i]` is written as `cellXfs[i]`. `formats[0]` should be `{}`. */
  formats?: XlsxCellFormat[];
  definedNames?: XlsxDefinedName[];
  activeSheet?: number;
}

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
  if (typeof input === 'object' && !('error' in input)) {
    const s = input.style || undefined;
    if (input.formula !== undefined) {
      const formula = input.formula.replace(/^=/, '');
      const { t, v } = valueAttrs(input.value ?? null);
      // cm="1" points at the dynamic-array cell metadata, so Excel spills instead of CSE.
      return el(
        'c',
        { r: ref, s, t, cm: input.spill ? 1 : undefined },
        el('f', input.spill ? { t: 'array', ref: input.spill } : {}, formula),
        v !== undefined && el('v', {}, t === 'str' ? encodeExcelString(v) : v),
      );
    }
    const value = input.value ?? null;
    if (typeof value === 'string') {
      return el('c', { r: ref, s, t: 's' }, el('v', {}, String(strings.add(value))));
    }
    const { t, v } = valueAttrs(value);
    return el('c', { r: ref, s, t }, v !== undefined && el('v', {}, v));
  }
  if (typeof input === 'string') {
    return el('c', { r: ref, t: 's' }, el('v', {}, String(strings.add(input))));
  }
  const { t, v } = valueAttrs(input);
  return el('c', { r: ref, t }, v !== undefined && el('v', {}, v));
}

/** The one cell metadata record Excel uses to mark formulas as dynamic arrays. */
const dynamicArrayMetadata = () =>
  el(
    'metadata',
    {
      xmlns: NS.x,
      'xmlns:xda': 'http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray',
    },
    el(
      'metadataTypes',
      { count: 1 },
      el('metadataType', {
        name: 'XLDAPR',
        minSupportedVersion: 120000,
        copy: 1,
        pasteAll: 1,
        pasteValues: 1,
        merge: 1,
        splitFirst: 1,
        rowColShift: 1,
        clearFormats: 1,
        clearComments: 1,
        assign: 1,
        coerce: 1,
        cellMeta: 1,
      }),
    ),
    el(
      'futureMetadata',
      { name: 'XLDAPR', count: 1 },
      el(
        'bk',
        {},
        el(
          'extLst',
          {},
          el(
            'ext',
            { uri: '{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}' },
            el('xda:dynamicArrayProperties', { fDynamic: 1, fCollapsed: 0 }),
          ),
        ),
      ),
    ),
    el('cellMetadata', { count: 1 }, el('bk', {}, el('rc', { t: 1, v: 0 }))),
  );

const argb = (c: XlsxColor) => 'FF' + c.replace('#', '').toUpperCase();

function sheetViewXml(sheet: XlsxSheetInput, selected: boolean): XmlElement {
  const freeze =
    sheet.freeze && (sheet.freeze.rows > 0 || sheet.freeze.cols > 0) ? sheet.freeze : undefined;
  let pane: XmlElement | undefined;
  let activePane: string | undefined;
  if (freeze) {
    activePane =
      freeze.rows && freeze.cols ? 'bottomRight' : freeze.rows ? 'bottomLeft' : 'topRight';
    pane = el('pane', {
      xSplit: freeze.cols || undefined,
      ySplit: freeze.rows || undefined,
      topLeftCell: formatCellRef({ row: freeze.rows, col: freeze.cols }),
      activePane,
      state: 'frozen',
    });
  }
  return el(
    'sheetViews',
    {},
    el(
      'sheetView',
      {
        tabSelected: selected ? 1 : undefined,
        showGridLines: sheet.showGridLines === false ? 0 : undefined,
        showRowColHeaders: sheet.showHeadings === false ? 0 : undefined,
        workbookViewId: 0,
      },
      pane,
      activePane && el('selection', { pane: activePane }),
    ),
  );
}

function firstCell(sqref: string): string {
  const first = sqref.trim().split(/\s+/)[0] ?? 'A1';
  return first.split(':')[0]!.replace(/\$/g, '');
}

function conditionalXml(
  cfs: XlsxConditionalFormat[],
  dxfs: XlsxCellFormat[],
  priority: { n: number },
): XmlElement[] {
  const dxfId = (f: XlsxCellFormat | undefined) => {
    if (!f) return undefined;
    dxfs.push(f);
    return dxfs.length - 1;
  };
  return cfs.map((cf) =>
    el(
      'conditionalFormatting',
      { sqref: cf.sqref },
      cf.rules.map((rule) => {
        const p = priority.n++;
        switch (rule.type) {
          case 'cellIs':
            return el(
              'cfRule',
              { type: 'cellIs', dxfId: dxfId(rule.format), priority: p, operator: rule.operator },
              rule.formulas.map((f) => el('formula', {}, f.replace(/^=/, ''))),
            );
          case 'containsText': {
            const text = rule.text.replace(/"/g, '""');
            return el(
              'cfRule',
              {
                type: 'containsText',
                dxfId: dxfId(rule.format),
                priority: p,
                operator: 'containsText',
                text: rule.text,
              },
              el('formula', {}, `NOT(ISERROR(SEARCH("${text}",${firstCell(cf.sqref)})))`),
            );
          }
          case 'duplicateValues':
          case 'uniqueValues':
            return el('cfRule', { type: rule.type, dxfId: dxfId(rule.format), priority: p });
          case 'colorScale': {
            const three = rule.colors.length >= 3;
            return el(
              'cfRule',
              { type: 'colorScale', priority: p },
              el(
                'colorScale',
                {},
                el('cfvo', { type: 'min' }),
                three && el('cfvo', { type: 'percentile', val: 50 }),
                el('cfvo', { type: 'max' }),
                rule.colors.slice(0, three ? 3 : 2).map((c) => el('color', { rgb: argb(c) })),
              ),
            );
          }
        }
      }),
    ),
  );
}

function worksheetXml(
  sheet: XlsxSheetInput,
  strings: SharedStrings,
  selected: boolean,
  dxfs: XlsxCellFormat[],
  priority: { n: number },
): XmlElement {
  let maxCol = 0;
  let maxRow = 0;
  const info = new Map<number, XlsxRow>();
  for (const r of sheet.rowInfo ?? []) info.set(r.index, r);
  const rowIndices = new Set<number>(info.keys());
  sheet.rows.forEach((_cells, r) => rowIndices.add(r));
  const rows: XmlElement[] = [];
  let any = false;
  for (const r of [...rowIndices].sort((a, b) => a - b)) {
    const cellEls: XmlElement[] = [];
    (sheet.rows[r] ?? []).forEach((input, c) => {
      const cell = cellXml(formatCellRef({ row: r, col: c }), input, strings);
      if (!cell) return;
      cellEls.push(cell);
      any = true;
      maxCol = Math.max(maxCol, c);
      maxRow = Math.max(maxRow, r);
    });
    const ri = info.get(r);
    if (!cellEls.length && !ri) continue;
    rows.push(
      el(
        'row',
        {
          r: r + 1,
          s: ri?.style || undefined,
          customFormat: ri?.style ? 1 : undefined,
          ht: ri?.height,
          customHeight: ri?.height !== undefined ? 1 : undefined,
          hidden: ri?.hidden ? 1 : undefined,
        },
        cellEls,
      ),
    );
  }
  const dimension = !any ? 'A1' : `A1:${formatCellRef({ row: maxRow, col: maxCol })}`;
  const cols = (sheet.columns ?? []).map((c) =>
    el('col', {
      min: c.min + 1,
      max: c.max + 1,
      width: c.width ?? 8.43,
      style: c.style || undefined,
      hidden: c.hidden ? 1 : undefined,
      customWidth: c.width !== undefined ? 1 : undefined,
    }),
  );
  const merges = sheet.merges ?? [];
  return el(
    'worksheet',
    { xmlns: NS.x, 'xmlns:r': NS.r },
    sheet.tabColor && el('sheetPr', {}, el('tabColor', { rgb: argb(sheet.tabColor) })),
    el('dimension', { ref: dimension }),
    sheetViewXml(sheet, selected),
    el('sheetFormatPr', {
      defaultRowHeight: sheet.defaultRowHeight ?? 15,
      customHeight: sheet.defaultRowHeight !== undefined ? 1 : undefined,
    }),
    cols.length > 0 && el('cols', {}, cols),
    el('sheetData', {}, rows),
    sheet.autoFilter && el('autoFilter', { ref: sheet.autoFilter }),
    merges.length > 0 &&
      el(
        'mergeCells',
        { count: merges.length },
        merges.map((ref) => el('mergeCell', { ref })),
      ),
    conditionalXml(sheet.conditionalFormats ?? [], dxfs, priority),
    el('pageMargins', {
      left: 0.7,
      right: 0.7,
      top: 0.75,
      bottom: 0.75,
      header: 0.3,
      footer: 0.3,
    }),
  );
}

function quoteSheet(name: string): string {
  return /^[A-Za-z_][\w.]*$/.test(name) && !parseCellRef(name)
    ? name
    : `'${name.replace(/'/g, "''")}'`;
}

/** Creates a new .xlsx package from sheets of values, formulas and formatting. */
export function createXlsxPackage(input: XlsxWriteInput): OpcPackage {
  validateSheetNames(input.sheets);
  const pkg = OpcPackage.create();
  const book = '/xl/workbook.xml';
  const strings = new SharedStrings();
  const sheetEls: XmlElement[] = [];
  const dxfs: XlsxCellFormat[] = [];
  const priority = { n: 1 };
  const active = Math.min(Math.max(0, input.activeSheet ?? 0), input.sheets.length - 1);

  input.sheets.forEach((sheet, i) => {
    const part = `/xl/worksheets/sheet${i + 1}.xml`;
    pkg.writeXml(
      part,
      createDocument(worksheetXml(sheet, strings, i === active, dxfs, priority)),
      CT.xlsxWorksheet,
    );
    const rel = pkg.addRelationship(book, REL.worksheet, part);
    sheetEls.push(
      el('sheet', {
        name: sheet.name,
        sheetId: i + 1,
        state: sheet.state && sheet.state !== 'visible' ? sheet.state : undefined,
        'r:id': rel.id,
      }),
    );
  });

  pkg.writeXml(
    '/xl/styles.xml',
    createDocument(buildStyles(input.formats ?? [{}], dxfs)),
    CT.xlsxStyles,
  );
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

  const spills = input.sheets.some((s) =>
    s.rows.some((r) =>
      r?.some((c) => typeof c === 'object' && c !== null && 'spill' in c && c.spill),
    ),
  );
  if (spills) {
    pkg.writeXml('/xl/metadata.xml', createDocument(dynamicArrayMetadata()), CT.xlsxSheetMetadata);
    pkg.addRelationship(book, REL.sheetMetadata, '/xl/metadata.xml');
  }

  const names: XmlElement[] = (input.definedNames ?? []).map((n) =>
    el(
      'definedName',
      { name: n.name, localSheetId: n.localSheet, hidden: n.hidden ? 1 : undefined },
      n.formula.replace(/^=/, ''),
    ),
  );
  // AutoFilter ranges need the hidden _FilterDatabase name for Excel to show the buttons.
  input.sheets.forEach((sheet, i) => {
    if (!sheet.autoFilter) return;
    if (input.definedNames?.some((n) => n.name === '_xlnm._FilterDatabase' && n.localSheet === i))
      return;
    const abs = sheet.autoFilter
      .split(':')
      .map((p) => p.replace(/^([A-Z]+)(\d+)$/i, '$$$1$$$2'))
      .join(':');
    names.push(
      el(
        'definedName',
        { name: '_xlnm._FilterDatabase', localSheetId: i, hidden: 1 },
        `${quoteSheet(sheet.name)}!${abs}`,
      ),
    );
  });

  const workbook = el(
    'workbook',
    { xmlns: NS.x, 'xmlns:r': NS.r },
    el('bookViews', {}, el('workbookView', { activeTab: active })),
    el('sheets', {}, sheetEls),
    names.length > 0 && el('definedNames', {}, names),
    el('calcPr', { calcId: 191029, fullCalcOnLoad: 1 }),
  );
  pkg.writeXml(book, createDocument(workbook), CT.xlsxMain);
  pkg.addRelationship('/', REL.officeDocument, book);
  addDocProps(pkg, input.coreProperties ?? {});
  return pkg;
}

/** Creates a new .xlsx file from sheets of values, formulas and formatting. */
export function writeXlsx(input: XlsxWriteInput): Uint8Array {
  return createXlsxPackage(input).save();
}
