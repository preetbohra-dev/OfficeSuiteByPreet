import {
  readXlsx,
  writeXlsx,
  type CellInput as XlsxCellInput,
  type XlsxBorderSide,
  type XlsxCellFormat,
  type XlsxColumn,
  type XlsxConditionalFormat,
  type XlsxConditionalRule,
  type XlsxRow,
  type XlsxSheetInput,
  type XlsxWorkbook,
  type XlsxWriteInput,
} from '@workdeck/formats-ooxml';
import { readOds, writeOds } from '@workdeck/formats-odf';
import {
  formatFormula,
  fromFileFormula,
  isError,
  parse,
  toFileFormula,
  translateReferences,
} from '@workdeck/formula';
import {
  cellKey,
  formatRange,
  inRange,
  keyCol,
  keyRow,
  parseRange,
  type CellRange,
} from '../model/address';
import { checkFormula, SpreadsheetDocument } from '../model/document';
import { isDateFormat, literalText, unmarkLiteral } from '../model/numberFormat';
import type { CondRule, CondStyle, Sheet } from '../model/sheet';
import { styleId, type BorderLineStyle, type BorderSide, type CellStyle } from '../model/style';

/** Excel's column width (characters, as stored) to pixels for an 11pt Calibri workbook. */
export const widthToPx = (w: number): number => Math.trunc(((256 * w + 18) / 256) * 7);
export const pxToWidth = (px: number): number => Math.trunc((px / 7) * 256) / 256;
export const ptToRowPx = (pt: number): number => Math.round((pt * 4) / 3);
export const rowPxToPt = (px: number): number => Math.round(px * 0.75 * 4) / 4;

// ---------- Format conversion ----------

const BORDER_IN: Record<string, BorderLineStyle> = {
  thin: 'thin',
  hair: 'thin',
  medium: 'medium',
  thick: 'thick',
  dashed: 'dashed',
  mediumDashed: 'dashed',
  dashDot: 'dashed',
  mediumDashDot: 'dashed',
  dashDotDot: 'dotted',
  mediumDashDotDot: 'dotted',
  slantDashDot: 'dashed',
  dotted: 'dotted',
  double: 'double',
};

function sideIn(s: XlsxBorderSide | undefined): BorderSide | undefined {
  if (!s) return undefined;
  const out: BorderSide = { style: BORDER_IN[s.style] ?? 'thin' };
  if (s.color && s.color !== '#000000') out.color = s.color;
  return out;
}

function sideOut(s: BorderSide | undefined): XlsxBorderSide | undefined {
  return s ? { style: s.style, ...(s.color ? { color: s.color } : {}) } : undefined;
}

/** Converts a resolved xlsx format to a cell style. */
export function styleFromXlsx(f: XlsxCellFormat | undefined): CellStyle | undefined {
  if (!f) return undefined;
  const s: CellStyle = {};
  if (f.numFmt) s.numFmt = f.numFmt;
  if (f.font) {
    if (f.font.name) s.font = f.font.name;
    if (f.font.size) s.size = f.font.size;
    if (f.font.bold) s.bold = true;
    if (f.font.italic) s.italic = true;
    if (f.font.underline) s.underline = true;
    if (f.font.strike) s.strike = true;
    if (f.font.color && f.font.color !== '#000000') s.color = f.font.color;
  }
  if (f.fill) s.fill = f.fill;
  const a = f.alignment;
  if (a) {
    const h = a.horizontal;
    if (h === 'left' || h === 'right' || h === 'justify') s.hAlign = h;
    else if (h === 'center' || h === 'centerContinuous' || h === 'distributed') s.hAlign = 'center';
    if (a.vertical === 'top') s.vAlign = 'top';
    else if (a.vertical === 'center' || a.vertical === 'justify' || a.vertical === 'distributed')
      s.vAlign = 'middle';
    if (a.wrapText) s.wrap = true;
    if (a.indent) s.indent = a.indent;
  }
  if (f.border) {
    const { top, bottom, left, right } = f.border;
    if (top) s.borderTop = sideIn(top);
    if (bottom) s.borderBottom = sideIn(bottom);
    if (left) s.borderLeft = sideIn(left);
    if (right) s.borderRight = sideIn(right);
  }
  return Object.keys(s).length ? s : undefined;
}

/** Converts a cell style to an xlsx format. */
export function styleToXlsx(s: CellStyle): XlsxCellFormat {
  const f: XlsxCellFormat = {};
  if (s.numFmt && s.numFmt !== 'General') f.numFmt = s.numFmt;
  if (s.font || s.size || s.bold || s.italic || s.underline || s.strike || s.color) {
    f.font = {};
    if (s.font) f.font.name = s.font;
    if (s.size) f.font.size = s.size;
    if (s.bold) f.font.bold = true;
    if (s.italic) f.font.italic = true;
    if (s.underline) f.font.underline = true;
    if (s.strike) f.font.strike = true;
    if (s.color) f.font.color = s.color;
  }
  if (s.fill) f.fill = s.fill;
  if (s.hAlign || s.vAlign || s.wrap || s.indent) {
    f.alignment = {};
    if (s.hAlign) f.alignment.horizontal = s.hAlign;
    if (s.vAlign) f.alignment.vertical = s.vAlign === 'middle' ? 'center' : s.vAlign;
    if (s.wrap) f.alignment.wrapText = true;
    if (s.indent) f.alignment.indent = s.indent;
  }
  if (s.borderTop || s.borderBottom || s.borderLeft || s.borderRight) {
    f.border = {};
    if (s.borderTop) f.border.top = sideOut(s.borderTop);
    if (s.borderBottom) f.border.bottom = sideOut(s.borderBottom);
    if (s.borderLeft) f.border.left = sideOut(s.borderLeft);
    if (s.borderRight) f.border.right = sideOut(s.borderRight);
  }
  return f;
}

function condStyleIn(f: XlsxCellFormat | undefined): CondStyle {
  const s: CondStyle = {};
  if (f?.fill) s.fill = f.fill;
  if (f?.font?.color) s.color = f.font.color;
  if (f?.font?.bold) s.bold = true;
  return s;
}

function condStyleOut(s: CondStyle): XlsxCellFormat {
  const f: XlsxCellFormat = {};
  if (s.fill) f.fill = s.fill;
  if (s.color || s.bold)
    f.font = { ...(s.color ? { color: s.color } : {}), ...(s.bold ? { bold: true } : {}) };
  return f;
}

const CELLIS_IN: Record<string, Extract<CondRule, { type: 'cellIs' }>['operator']> = {
  greaterThan: 'gt',
  lessThan: 'lt',
  greaterThanOrEqual: 'ge',
  lessThanOrEqual: 'le',
  equal: 'eq',
  notEqual: 'ne',
  between: 'between',
};
const CELLIS_OUT = Object.fromEntries(Object.entries(CELLIS_IN).map(([k, v]) => [v, k])) as Record<
  string,
  Extract<XlsxConditionalRule, { type: 'cellIs' }>['operator']
>;

function unquoteFormula(f: string): string {
  const m = /^"(.*)"$/.exec(f);
  return m ? m[1]!.replace(/""/g, '"') : f;
}

function quoteValue(v: string): string {
  return /^[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?$/i.test(v.trim())
    ? v.trim()
    : `"${v.replace(/"/g, '""')}"`;
}

// ---------- Reading ----------

/** Opens an .xlsx file. */
export function readWorkbook(data: Uint8Array): SpreadsheetDocument {
  return workbookFromModel(readXlsx(data));
}

/** Opens an .ods (read into the same model as an .xlsx). */
export function readOdsWorkbook(data: Uint8Array): SpreadsheetDocument {
  return workbookFromModel(readOds(data));
}

function workbookFromModel(book: XlsxWorkbook): SpreadsheetDocument {
  const names = book.sheets.map((s) => s.name);
  const doc = new SpreadsheetDocument(names.length ? names : ['Sheet1']);
  const styleCache = new Map<number, CellStyle | undefined>();
  const styleOf = (i: number | undefined) => {
    if (!i) return undefined;
    if (!styleCache.has(i)) styleCache.set(i, styleFromXlsx(book.formats[i]));
    return styleCache.get(i);
  };
  book.sheets.forEach((xs, si) => {
    const sheet = doc.sheets[si]!;
    if (xs.defaultColWidth) sheet.cols.defaultSize = widthToPx(xs.defaultColWidth);
    if (xs.defaultRowHeight) sheet.rows.defaultSize = ptToRowPx(xs.defaultRowHeight);
    for (const c of xs.columns ?? []) {
      const style = styleOf(c.style);
      for (let col = c.min; col <= Math.min(c.max, 16383); col++) {
        if (c.width !== undefined) sheet.cols.setSize(col, widthToPx(c.width));
        if (c.hidden) sheet.cols.setHidden(col, true);
        if (style && c.max - c.min < 1024) sheet.colStyles.set(col, style);
      }
    }
    for (const r of xs.rows ?? []) {
      if (r.height !== undefined) sheet.rows.setSize(r.index, ptToRowPx(r.height));
      if (r.hidden) sheet.rows.setHidden(r.index, true);
      const style = styleOf(r.style);
      if (style) sheet.rowStyles.set(r.index, style);
    }
    const masters = new Map<number, { row: number; col: number; formula: string }>();
    // Cells an array formula spills into hold only cached values; the engine refills them.
    // shortcut: legacy Ctrl+Shift+Enter arrays are read as dynamic arrays too.
    const arrays: CellRange[] = [];
    for (const cell of xs.cells) {
      if (cell.formulaKind === 'shared' && cell.formula && cell.sharedIndex !== undefined) {
        masters.set(cell.sharedIndex, { row: cell.row, col: cell.col, formula: cell.formula });
      }
      const spill = cell.formulaKind === 'array' && cell.formulaRef && parseRange(cell.formulaRef);
      if (spill) arrays.push(spill.range);
    }
    const spilledInto = (row: number, col: number) =>
      arrays.some((r) => inRange(r, row, col) && (r.top !== row || r.left !== col));
    for (const cell of xs.cells) {
      const k = cellKey(cell.row, cell.col);
      const style = styleOf(cell.style);
      if (style) sheet.styles.set(k, style);
      let formula = cell.formula;
      if (!formula && cell.formulaKind === 'shared' && cell.sharedIndex !== undefined) {
        const m = masters.get(cell.sharedIndex);
        if (m) {
          try {
            formula = formatFormula(
              translateReferences(parse(m.formula), cell.row - m.row, cell.col - m.col),
            );
          } catch {
            formula = undefined;
          }
        }
      }
      if (formula && !checkFormula('=' + formula)) {
        sheet.cells.set(k, '=' + fromFileFormula(formula));
        continue;
      }
      const v = cell.value;
      if (v === null || v === '' || spilledInto(cell.row, cell.col)) continue;
      // 1904-system dates move to the 1900 system Workdeck saves in.
      // shortcut: only date-formatted literals move; date numbers typed into formulas do not.
      const shift =
        book.date1904 && typeof v === 'number' && isDateFormat(style?.numFmt) ? 1462 : 0;
      sheet.cells.set(
        k,
        typeof v === 'object'
          ? v.error
          : typeof v === 'string'
            ? literalText(v)
            : typeof v === 'number'
              ? v + shift
              : v,
      );
    }
    for (const ref of xs.merges ?? []) {
      const r = parseRange(ref);
      if (r) sheet.merges.push(r.range);
    }
    if (xs.freeze) sheet.freeze = { ...xs.freeze };
    if (xs.showGridLines === false) sheet.showGridlines = false;
    if (xs.showHeadings === false) sheet.showHeadings = false;
    if (xs.tabColor) sheet.tabColor = xs.tabColor;
    if (xs.autoFilter) {
      const r = parseRange(xs.autoFilter);
      if (r) sheet.filter = { range: r.range, columns: {} };
    }
    for (const cf of xs.conditionalFormats ?? []) {
      const ranges = cf.sqref
        .split(/\s+/)
        .map((p) => parseRange(p)?.range)
        .filter((r): r is CellRange => !!r);
      if (!ranges.length) continue;
      for (const rule of cf.rules) {
        const id = doc.nextId('cf');
        if (rule.type === 'cellIs') {
          const op = CELLIS_IN[rule.operator];
          if (!op) continue;
          const values = rule.formulas.map(unquoteFormula);
          sheet.condFormats.push({
            id,
            ranges,
            type: 'cellIs',
            operator: op,
            values: (values.length > 1 ? [values[0]!, values[1]!] : [values[0] ?? '']) as
              [string] | [string, string],
            style: condStyleIn(rule.format),
          });
        } else if (rule.type === 'containsText') {
          sheet.condFormats.push({
            id,
            ranges,
            type: 'containsText',
            text: rule.text,
            style: condStyleIn(rule.format),
          });
        } else if (rule.type === 'duplicateValues' || rule.type === 'uniqueValues') {
          sheet.condFormats.push({
            id,
            ranges,
            type: 'duplicate',
            unique: rule.type === 'uniqueValues',
            style: condStyleIn(rule.format),
          });
        } else if (rule.type === 'colorScale') {
          const c = rule.colors;
          sheet.condFormats.push({
            id,
            ranges,
            type: 'colorScale',
            colors: c.length >= 3 ? [c[0]!, c[1]!, c[2]!] : [c[0]!, c[1]!],
          });
        }
      }
    }
  });
  for (const n of book.definedNames) {
    if (n.name.startsWith('_xlnm.') || n.localSheet !== undefined) continue;
    doc.names.set(n.name.toUpperCase(), { name: n.name, formula: fromFileFormula(n.formula) });
  }
  doc.rebuildEngine();
  doc.dirty = false;
  return doc;
}

// ---------- Writing ----------

function condFormatsOut(sheet: Sheet): XlsxConditionalFormat[] {
  return sheet.condFormats.map((rule): XlsxConditionalFormat => {
    const sqref = rule.ranges.map((r) => formatRange(r)).join(' ');
    switch (rule.type) {
      case 'cellIs':
        return {
          sqref,
          rules: [
            {
              type: 'cellIs',
              operator: CELLIS_OUT[rule.operator]!,
              formulas: rule.values.map(quoteValue),
              format: condStyleOut(rule.style),
            },
          ],
        };
      case 'containsText':
        return {
          sqref,
          rules: [{ type: 'containsText', text: rule.text, format: condStyleOut(rule.style) }],
        };
      case 'duplicate':
        return {
          sqref,
          rules: [
            {
              type: rule.unique ? 'uniqueValues' : 'duplicateValues',
              format: condStyleOut(rule.style),
            },
          ],
        };
      case 'colorScale':
        return { sqref, rules: [{ type: 'colorScale', colors: [...rule.colors] }] };
    }
  });
}

/** Saves a workbook as .xlsx. */
export function writeWorkbook(doc: SpreadsheetDocument, activeSheet = 0): Uint8Array {
  return writeXlsx(workbookModel(doc, activeSheet, 'xlsx'));
}

/** Saves a workbook as .ods. */
export function writeOdsWorkbook(doc: SpreadsheetDocument, activeSheet = 0): Uint8Array {
  return writeOds(workbookModel(doc, activeSheet, 'ods'));
}

/**
 * The workbook as the writer model. For .xlsx, newer functions get Excel's `_xlfn.` prefix and
 * spilled cells carry cached values; .ods files hold neither (spills refill on opening).
 */
function workbookModel(
  doc: SpreadsheetDocument,
  activeSheet: number,
  target: 'xlsx' | 'ods',
): XlsxWriteInput {
  const fileFormula = target === 'xlsx' ? toFileFormula : (f: string) => f;
  const formats: XlsxCellFormat[] = [{}];
  const ids = new Map<string, number>([['', 0]]);
  const styleIndex = (s: CellStyle | undefined): number | undefined => {
    if (!s) return undefined;
    const id = styleId(s);
    let i = ids.get(id);
    if (i === undefined) {
      i = formats.length;
      formats.push(styleToXlsx(s));
      ids.set(id, i);
    }
    return i || undefined;
  };
  const sheets: XlsxSheetInput[] = doc.sheets.map((sheet) => {
    const rows: XlsxCellInput[][] = [];
    const put = (row: number, col: number, input: XlsxCellInput) => {
      (rows[row] ??= [])[col] = input;
    };
    const keys = new Set<number>([...sheet.cells.keys(), ...sheet.styles.keys()]);
    for (const k of keys) {
      const row = keyRow(k);
      const col = keyCol(k);
      const input = sheet.cells.get(k);
      const style = styleIndex(sheet.styles.get(k));
      if (typeof input === 'string' && input.startsWith('=') && input.length > 1) {
        const v = doc.getValue(sheet, row, col);
        const value = isError(v) ? { error: v.code } : v;
        const formula = fileFormula(input.slice(1));
        const spill = doc.engine.source.getSpill?.(sheet.name, row, col);
        if (!spill || target === 'ods') {
          put(row, col, { formula, value, style });
          continue;
        }
        const area = { top: spill.top, left: spill.left, bottom: spill.bottom, right: spill.right };
        put(row, col, { formula, value, style, spill: formatRange(area) });
        // Cached values for the spilled cells, for readers that do not recalculate.
        for (let r = area.top; r <= area.bottom; r++) {
          for (let c = area.left; c <= area.right; c++) {
            if (r === row && c === col) continue;
            const sv = doc.getValue(sheet, r, c);
            const cellStyle = styleIndex(sheet.styles.get(cellKey(r, c)));
            put(r, c, { value: isError(sv) ? { error: sv.code } : sv, style: cellStyle });
          }
        }
      } else if (input === undefined) {
        // A styled spilled cell already got its cached value from the anchor.
        if (style && !doc.engine.getSpillAnchor(sheet.name, row, col))
          put(row, col, { value: null, style });
      } else {
        const value = unmarkLiteral(input);
        put(row, col, style ? { value, style } : value);
      }
    }
    const columns: XlsxColumn[] = [];
    const colIdx = new Set<number>([
      ...sheet.cols.customSizes().map(([i]) => i),
      ...sheet.cols.hiddenIndices(),
      ...sheet.colStyles.keys(),
    ]);
    for (const c of [...colIdx].sort((a, b) => a - b)) {
      const size = sheet.cols.customSize(c);
      const col: XlsxColumn = { min: c, max: c };
      col.width = pxToWidth(size ?? sheet.cols.defaultSize);
      if (sheet.cols.isHidden(c)) col.hidden = true;
      const st = styleIndex(sheet.colStyles.get(c));
      if (st) col.style = st;
      columns.push(col);
    }
    const rowInfo: XlsxRow[] = [];
    const rowIdx = new Set<number>([
      ...sheet.rows.customSizes().map(([i]) => i),
      ...sheet.rows.hiddenIndices(),
      ...sheet.rowStyles.keys(),
    ]);
    for (const r of [...rowIdx].sort((a, b) => a - b)) {
      const info: XlsxRow = { index: r };
      const size = sheet.rows.customSize(r);
      if (size !== undefined) info.height = rowPxToPt(size);
      if (sheet.rows.isHidden(r)) info.hidden = true;
      const st = styleIndex(sheet.rowStyles.get(r));
      if (st) info.style = st;
      rowInfo.push(info);
    }
    const out: XlsxSheetInput = { name: sheet.name, rows, columns, rowInfo };
    if (sheet.merges.length) out.merges = sheet.merges.map((m) => formatRange(m));
    if (sheet.freeze.rows || sheet.freeze.cols) out.freeze = { ...sheet.freeze };
    if (!sheet.showGridlines) out.showGridLines = false;
    if (!sheet.showHeadings) out.showHeadings = false;
    if (sheet.tabColor) out.tabColor = sheet.tabColor;
    if (sheet.filter) out.autoFilter = formatRange(sheet.filter.range);
    if (sheet.condFormats.length) out.conditionalFormats = condFormatsOut(sheet);
    if (sheet.rows.defaultSize !== 20) out.defaultRowHeight = rowPxToPt(sheet.rows.defaultSize);
    return out;
  });
  return {
    sheets,
    formats,
    definedNames: [...doc.names.values()].map((n) => ({
      name: n.name,
      formula: fileFormula(n.formula),
    })),
    activeSheet,
  };
}
