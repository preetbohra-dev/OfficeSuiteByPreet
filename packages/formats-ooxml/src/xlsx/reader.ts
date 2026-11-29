import { readCoreProperties } from '../core-properties';
import { openDocument } from '../detect';
import { ANY_NS, REL } from '../namespaces';
import type { OpcPackage } from '../opc';
import {
  findChild,
  findChildren,
  getAttribute,
  getAttributeNS,
  isElement,
  textContent,
  type XmlElement,
} from '../xml';
import { formatCellRef, parseCellRef } from './cell-ref';
import {
  decodeExcelString,
  type CellValue,
  type XlsxCell,
  type XlsxCellFormat,
  type XlsxColumn,
  type XlsxConditionalFormat,
  type XlsxConditionalRule,
  type XlsxDefinedName,
  type XlsxRow,
  type XlsxSheet,
  type XlsxWorkbook,
} from './model';
import { readColor, readStyles, readThemeColors } from './styles';

const X = ANY_NS.x;

/** Text of a string item (`<si>` or `<is>`): plain `<t>` or rich-text runs, ignoring phonetics. */
function stringItemText(si: XmlElement): string {
  const t = findChild(si, X, 't');
  if (t) return decodeExcelString(textContent(t));
  let out = '';
  for (const r of findChildren(si, X, 'r')) {
    const rt = findChild(r, X, 't');
    if (rt) out += textContent(rt);
  }
  return decodeExcelString(out);
}

function readSharedStrings(pkg: OpcPackage, workbookPart: string): string[] {
  const part = pkg.findRelatedPart(workbookPart, REL.sharedStrings);
  if (!part || !pkg.hasPart(part)) return [];
  return findChildren(pkg.readXml(part).root, X, 'si').map(stringItemText);
}

/** An ISO 8601 date (`t="d"` cells) as a 1900-system serial number. */
function isoToSerial(text: string): number | undefined {
  const m = /^(\d{4})-(\d\d)-(\d\d)(?:T(\d\d):(\d\d)(?::(\d\d(?:\.\d+)?))?)?/.exec(text.trim());
  if (!m) return undefined;
  const [y, mo, d, h = '0', mi = '0', s = '0'] = m.slice(1) as string[];
  const ms =
    Date.UTC(Number(y), Number(mo) - 1, Number(d), Number(h), Number(mi)) + Number(s) * 1000;
  const serial = ms / 86_400_000 + 25_569;
  // Excel counts a 29 Feb 1900 that never was, so earlier dates sit one lower.
  return serial < 61 ? serial - 1 : serial;
}

function cellValue(c: XmlElement, sharedStrings: string[]): CellValue {
  const type = getAttribute(c, 't') ?? 'n';
  if (type === 'inlineStr') {
    const is = findChild(c, X, 'is');
    return is ? stringItemText(is) : '';
  }
  const v = findChild(c, X, 'v');
  if (!v) return null;
  const text = textContent(v);
  switch (type) {
    case 's':
      return sharedStrings[Number(text)] ?? '';
    case 'd':
      return isoToSerial(text) ?? decodeExcelString(text);
    case 'str':
      return decodeExcelString(text);
    case 'b':
      return text.trim() === '1' || text.trim() === 'true';
    case 'e':
      return { error: text };
    default:
      return text.trim() === '' ? null : Number(text);
  }
}

function readSheetCells(root: XmlElement, sharedStrings: string[]): XlsxCell[] {
  const cells: XlsxCell[] = [];
  const sheetData = findChild(root, X, 'sheetData');
  if (!sheetData) return cells;
  let row = -1;
  for (const r of findChildren(sheetData, X, 'row')) {
    const rowAttr = Number(getAttribute(r, 'r'));
    row = Number.isInteger(rowAttr) && rowAttr > 0 ? rowAttr - 1 : row + 1;
    let col = -1;
    for (const c of findChildren(r, X, 'c')) {
      const pos = parseCellRef(getAttribute(c, 'r') ?? '');
      if (pos) {
        row = pos.row;
        col = pos.col;
      } else {
        col++;
      }
      const cell: XlsxCell = {
        ref: formatCellRef({ row, col }),
        row,
        col,
        value: cellValue(c, sharedStrings),
      };
      const s = getAttribute(c, 's');
      if (s !== undefined && Number(s) > 0) cell.style = Number(s);
      const f = findChild(c, X, 'f');
      if (f) {
        const formula = textContent(f);
        if (formula) cell.formula = formula;
        const kind = getAttribute(f, 't');
        cell.formulaKind =
          kind === 'shared' || kind === 'array' || kind === 'dataTable' ? kind : 'normal';
        const si = getAttribute(f, 'si');
        if (si !== undefined) cell.sharedIndex = Number(si);
        const ref = getAttribute(f, 'ref');
        if (ref !== undefined) cell.formulaRef = ref;
      }
      cells.push(cell);
    }
  }
  return cells;
}

const flag = (e: XmlElement, name: string): boolean | undefined => {
  const v = getAttribute(e, name);
  return v === undefined ? undefined : v === '1' || v === 'true';
};

function readRows(root: XmlElement): XlsxRow[] {
  const out: XlsxRow[] = [];
  const sheetData = findChild(root, X, 'sheetData');
  let index = -1;
  for (const r of sheetData ? findChildren(sheetData, X, 'row') : []) {
    const rowAttr = Number(getAttribute(r, 'r'));
    index = Number.isInteger(rowAttr) && rowAttr > 0 ? rowAttr - 1 : index + 1;
    const row: XlsxRow = { index };
    const ht = getAttribute(r, 'ht');
    if (ht !== undefined && flag(r, 'customHeight')) row.height = Number(ht);
    if (flag(r, 'hidden')) row.hidden = true;
    const s = getAttribute(r, 's');
    if (s !== undefined && flag(r, 'customFormat')) row.style = Number(s);
    if (row.height !== undefined || row.hidden || row.style !== undefined) out.push(row);
  }
  return out;
}

function readColumns(root: XmlElement): XlsxColumn[] {
  const cols = findChild(root, X, 'cols');
  return (cols ? findChildren(cols, X, 'col') : []).map((c) => {
    const col: XlsxColumn = {
      min: Number(getAttribute(c, 'min') ?? 1) - 1,
      max: Number(getAttribute(c, 'max') ?? 1) - 1,
    };
    const width = getAttribute(c, 'width');
    if (width !== undefined) col.width = Number(width);
    if (flag(c, 'hidden')) col.hidden = true;
    const s = getAttribute(c, 'style');
    if (s !== undefined && Number(s) > 0) col.style = Number(s);
    return col;
  });
}

const CF_OPERATORS = new Set([
  'lessThan',
  'lessThanOrEqual',
  'equal',
  'notEqual',
  'greaterThanOrEqual',
  'greaterThan',
  'between',
  'notBetween',
]);

type CellIsOperator = Extract<XlsxConditionalRule, { type: 'cellIs' }>['operator'];

function readConditionalFormats(
  root: XmlElement,
  dxfs: XlsxCellFormat[],
  theme: string[],
): XlsxConditionalFormat[] {
  const out: XlsxConditionalFormat[] = [];
  for (const cf of findChildren(root, X, 'conditionalFormatting')) {
    const rules: XlsxConditionalRule[] = [];
    for (const rule of findChildren(cf, X, 'cfRule')) {
      const type = getAttribute(rule, 'type');
      const dxfId = getAttribute(rule, 'dxfId');
      const format = dxfId === undefined ? undefined : dxfs[Number(dxfId)];
      const formulas = findChildren(rule, X, 'formula').map((f) => textContent(f));
      if (type === 'cellIs') {
        const operator = getAttribute(rule, 'operator') ?? 'equal';
        if (!CF_OPERATORS.has(operator)) continue;
        rules.push({ type, operator: operator as CellIsOperator, formulas, format });
      } else if (type === 'containsText') {
        rules.push({ type, text: getAttribute(rule, 'text') ?? '', format });
      } else if (type === 'duplicateValues' || type === 'uniqueValues') {
        rules.push({ type, format });
      } else if (type === 'colorScale') {
        const scale = findChild(rule, X, 'colorScale');
        const colors = (scale ? findChildren(scale, X, 'color') : [])
          .map((c) => readColor(c, theme))
          .filter((c): c is string => !!c);
        if (colors.length >= 2) rules.push({ type, colors });
      }
    }
    if (rules.length) out.push({ sqref: getAttribute(cf, 'sqref') ?? '', rules });
  }
  return out;
}

type SheetBody = Omit<XlsxSheet, 'name' | 'partName' | 'state'>;

function readSheet(
  root: XmlElement,
  sharedStrings: string[],
  dxfs: XlsxCellFormat[],
  theme: string[],
): SheetBody {
  const sheet: SheetBody = { cells: readSheetCells(root, sharedStrings) };
  const columns = readColumns(root);
  if (columns.length) sheet.columns = columns;
  const rows = readRows(root);
  if (rows.length) sheet.rows = rows;
  const mergeCells = findChild(root, X, 'mergeCells');
  const merges = (mergeCells ? findChildren(mergeCells, X, 'mergeCell') : [])
    .map((m) => getAttribute(m, 'ref'))
    .filter((r): r is string => !!r);
  if (merges.length) sheet.merges = merges;
  const views = findChild(root, X, 'sheetViews');
  const view = views && findChild(views, X, 'sheetView');
  if (view) {
    if (flag(view, 'showGridLines') === false) sheet.showGridLines = false;
    if (flag(view, 'showRowColHeaders') === false) sheet.showHeadings = false;
    const pane = findChild(view, X, 'pane');
    const state = pane && getAttribute(pane, 'state');
    if (pane && (state === 'frozen' || state === 'frozenSplit')) {
      const frozenRows = Number(getAttribute(pane, 'ySplit') ?? 0);
      const frozenCols = Number(getAttribute(pane, 'xSplit') ?? 0);
      if (frozenRows || frozenCols) sheet.freeze = { rows: frozenRows, cols: frozenCols };
    }
  }
  const pr = findChild(root, X, 'sheetPr');
  const tab = pr && readColor(findChild(pr, X, 'tabColor'), theme);
  if (tab) sheet.tabColor = tab;
  const fmt = findChild(root, X, 'sheetFormatPr');
  if (fmt) {
    const h = getAttribute(fmt, 'defaultRowHeight');
    if (h !== undefined && flag(fmt, 'customHeight')) sheet.defaultRowHeight = Number(h);
    const w = getAttribute(fmt, 'defaultColWidth');
    if (w !== undefined) sheet.defaultColWidth = Number(w);
  }
  const af = findChild(root, X, 'autoFilter');
  const afRef = af && getAttribute(af, 'ref');
  if (afRef) sheet.autoFilter = afRef;
  const cfs = readConditionalFormats(root, dxfs, theme);
  if (cfs.length) sheet.conditionalFormats = cfs;
  return sheet;
}

function readDefinedNames(workbook: XmlElement): XlsxDefinedName[] {
  const names = findChild(workbook, X, 'definedNames');
  return (names ? findChildren(names, X, 'definedName') : []).map((n) => {
    const def: XlsxDefinedName = { name: getAttribute(n, 'name') ?? '', formula: textContent(n) };
    const local = getAttribute(n, 'localSheetId');
    if (local !== undefined) def.localSheet = Number(local);
    if (flag(n, 'hidden')) def.hidden = true;
    return def;
  });
}

/**
 * Reads an .xlsx (or .xlsm/.xltx): sheet names, shared strings, cell values and formulas,
 * resolved cell formats, column widths, row heights, merges, frozen panes, AutoFilter,
 * conditional formatting and defined names.
 */
export function readXlsx(input: Uint8Array | OpcPackage): XlsxWorkbook {
  const { pkg, info } = openDocument(input, 'spreadsheet');
  const workbook = pkg.readXml(info.mainPart).root;
  const sharedStrings = readSharedStrings(pkg, info.mainPart);
  const themePart = pkg.findRelatedPart(info.mainPart, REL.theme);
  const theme = readThemeColors(
    themePart && pkg.hasPart(themePart) ? pkg.readXml(themePart).root : undefined,
  );
  const stylesPart = pkg.findRelatedPart(info.mainPart, REL.styles);
  const { formats, dxfs } = readStyles(
    stylesPart && pkg.hasPart(stylesPart) ? pkg.readXml(stylesPart).root : undefined,
    theme,
  );
  const sheets: XlsxSheet[] = [];
  const sheetsEl = findChild(workbook, X, 'sheets');
  for (const s of sheetsEl ? sheetsEl.children : []) {
    if (!isElement(s, X, 'sheet')) continue;
    const relId = getAttributeNS(s, ANY_NS.r, 'id');
    const rel = relId === undefined ? undefined : pkg.getRelationship(info.mainPart, relId);
    if (!rel?.targetPart || !pkg.hasPart(rel.targetPart)) continue;
    const state = getAttribute(s, 'state');
    sheets.push({
      name: getAttribute(s, 'name') ?? '',
      partName: rel.targetPart,
      state: state === 'hidden' || state === 'veryHidden' ? state : 'visible',
      ...readSheet(pkg.readXml(rel.targetPart).root, sharedStrings, dxfs, theme),
    });
  }
  const out: XlsxWorkbook = {
    sheets,
    sharedStrings,
    coreProperties: readCoreProperties(pkg),
    formats,
    definedNames: readDefinedNames(workbook),
  };
  const bookViews = findChild(workbook, X, 'bookViews');
  const wbView = bookViews && findChild(bookViews, X, 'workbookView');
  const active = wbView && getAttribute(wbView, 'activeTab');
  if (active !== undefined) out.activeSheet = Number(active);
  const pr = findChild(workbook, X, 'workbookPr');
  if (pr && flag(pr, 'date1904')) out.date1904 = true;
  return out;
}
