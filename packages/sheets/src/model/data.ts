import { compareScalars, isError, parseNumberText, type Scalar } from '@workdeck/formula';
import { cellKey, type CellRange } from './address';
import { translateFormula, type SpreadsheetDocument } from './document';
import type { CellInput } from './numberFormat';
import type { AutoFilter, ColumnFilter, FilterCondition, Sheet } from './sheet';
import type { CellStyle } from './style';

export interface SortKey {
  /** Absolute column index. */
  col: number;
  descending?: boolean;
}

function rank(v: Scalar): number {
  if (typeof v === 'number') return 0;
  if (typeof v === 'string') return 1;
  if (typeof v === 'boolean') return 2;
  if (isError(v)) return 3;
  return 4;
}

/** Excel sort order: numbers < text < booleans < errors; blanks always last. */
export function compareForSort(a: Scalar, b: Scalar, descending = false): number {
  const blankA = a === null || a === '';
  const blankB = b === null || b === '';
  if (blankA || blankB) return blankA === blankB ? 0 : blankA ? 1 : -1;
  const ra = rank(a);
  const rb = rank(b);
  let c: number;
  if (ra !== rb) c = ra - rb;
  else if (ra === 3) c = 0;
  else c = compareScalars(a, b);
  return descending ? -c : c;
}

/** Sorts the rows of a range by one or more columns. Formulas move with their rows. */
export function sortRange(
  doc: SpreadsheetDocument,
  sheet: Sheet,
  range: CellRange,
  keys: SortKey[],
  hasHeader = false,
): void {
  const top = hasHeader ? range.top + 1 : range.top;
  if (top >= range.bottom || !keys.length) return;
  const rows: {
    src: number;
    values: Scalar[];
    cells: { input: CellInput | null; style?: CellStyle }[];
  }[] = [];
  for (let r = top; r <= range.bottom; r++) {
    const cells = [];
    for (let c = range.left; c <= range.right; c++) {
      cells.push({ input: doc.getInput(sheet, r, c), style: sheet.styles.get(cellKey(r, c)) });
    }
    rows.push({ src: r, values: keys.map((k) => doc.getValue(sheet, r, k.col)), cells });
  }
  const sorted = [...rows].sort((a, b) => {
    for (let i = 0; i < keys.length; i++) {
      const c = compareForSort(a.values[i]!, b.values[i]!, keys[i]!.descending);
      if (c) return c;
    }
    return a.src - b.src;
  });
  doc.transact('Sort', () => {
    sorted.forEach((row, i) => {
      const dest = top + i;
      if (row.src === dest) return;
      row.cells.forEach((cell, j) => {
        const col = range.left + j;
        const input =
          typeof cell.input === 'string' && cell.input.startsWith('=')
            ? translateFormula(cell.input, dest - row.src, 0)
            : cell.input;
        doc.setInput(sheet, dest, col, input);
        doc.setCellStyle(sheet, dest, col, cell.style);
      });
    });
  });
}

// ---------- AutoFilter ----------

function matchesCondition(value: Scalar, text: string, cond: FilterCondition): boolean {
  const lower = text.toLowerCase();
  const target = cond.value.toLowerCase();
  const num = typeof value === 'number' ? value : undefined;
  const targetNum = parseNumberText(cond.value);
  const cmp = (): number => {
    if (num !== undefined && targetNum !== undefined) return num - targetNum;
    return lower.localeCompare(target);
  };
  const wildcard = (pattern: string) =>
    new RegExp(
      '^' +
        pattern
          .replace(/[.+^${}()|[\]\\]/g, '\\$&')
          .replace(/\*/g, '.*')
          .replace(/\?/g, '.') +
        '$',
      'i',
    );
  switch (cond.operator) {
    case 'eq':
      return /[*?]/.test(target) ? wildcard(target).test(text) : cmp() === 0;
    case 'ne':
      return /[*?]/.test(target) ? !wildcard(target).test(text) : cmp() !== 0;
    case 'gt':
      return cmp() > 0;
    case 'ge':
      return cmp() >= 0;
    case 'lt':
      return cmp() < 0;
    case 'le':
      return cmp() <= 0;
    case 'beginsWith':
      return lower.startsWith(target);
    case 'endsWith':
      return lower.endsWith(target);
    case 'contains':
      return lower.includes(target);
    case 'notContains':
      return !lower.includes(target);
  }
}

/** True when a cell passes a column filter. */
export function passesFilter(f: ColumnFilter, value: Scalar, text: string): boolean {
  if (f.kind === 'values') {
    if (text === '') return f.blanks;
    return f.values.includes(text);
  }
  const results = f.conditions.map((c) => matchesCondition(value, text, c));
  return f.join === 'and' ? results.every(Boolean) : results.some(Boolean);
}

/** Rows (absolute indices) a filter hides. */
export function computeFilterHidden(
  doc: SpreadsheetDocument,
  sheet: Sheet,
  filter: AutoFilter,
): Set<number> {
  const hidden = new Set<number>();
  const cols = Object.entries(filter.columns).map(([c, f]) => [Number(c), f] as const);
  if (!cols.length) return hidden;
  for (let r = filter.range.top + 1; r <= filter.range.bottom; r++) {
    for (const [c, f] of cols) {
      const value = doc.getValue(sheet, r, c);
      if (!passesFilter(f, value, doc.getDisplay(sheet, r, c).text)) {
        hidden.add(r);
        break;
      }
    }
  }
  return hidden;
}

/** Last row of data below a header row in the given columns. */
export function dataBottom(sheet: Sheet, range: CellRange): number {
  let bottom = range.bottom;
  let r = bottom + 1;
  for (;;) {
    let any = false;
    for (let c = range.left; c <= range.right; c++) {
      if (sheet.cells.has(cellKey(r, c))) {
        any = true;
        break;
      }
    }
    if (!any) break;
    bottom = r++;
  }
  return bottom;
}

/** Sets (or replaces) the AutoFilter of a sheet and re-applies it. */
export function setAutoFilter(
  doc: SpreadsheetDocument,
  sheet: Sheet,
  filter: AutoFilter | undefined,
): void {
  doc.transact('Filter', () => {
    doc.setSheetProp(sheet, 'filter', filter);
    doc.setSheetProp(
      sheet,
      'filterHidden',
      filter ? computeFilterHidden(doc, sheet, filter) : new Set<number>(),
    );
  });
}

/** Changes one column's criteria (undefined clears it). */
export function setColumnFilter(
  doc: SpreadsheetDocument,
  sheet: Sheet,
  col: number,
  criteria: ColumnFilter | undefined,
): void {
  const f = sheet.filter;
  if (!f) return;
  const columns = { ...f.columns };
  if (criteria) columns[col] = criteria;
  else delete columns[col];
  const range = { ...f.range, bottom: dataBottom(sheet, f.range) };
  setAutoFilter(doc, sheet, { range, columns });
}

/** Distinct display texts in a filter column (sorted like Excel's checklist). */
export function filterValues(
  doc: SpreadsheetDocument,
  sheet: Sheet,
  range: CellRange,
  col: number,
): { values: string[]; blanks: boolean } {
  const seen = new Map<string, Scalar>();
  let blanks = false;
  for (let r = range.top + 1; r <= range.bottom; r++) {
    const text = doc.getDisplay(sheet, r, col).text;
    if (text === '') blanks = true;
    else if (!seen.has(text)) seen.set(text, doc.getValue(sheet, r, col));
  }
  const values = [...seen].sort((a, b) => compareForSort(a[1], b[1])).map(([t]) => t);
  return { values, blanks };
}

// ---------- Find & Replace ----------

export interface FindOptions {
  matchCase?: boolean;
  wholeCell?: boolean;
  /** Search formulas (default) or displayed values. */
  lookIn?: 'formulas' | 'values';
  byColumns?: boolean;
}

export interface FoundCell {
  row: number;
  col: number;
}

function textMatcher(query: string, opts: FindOptions): (text: string) => boolean {
  const flags = opts.matchCase ? '' : 'i';
  const body = query
    .replace(/[.+^${}()|[\]\\]/g, '\\$&')
    // Escaped wildcards (~* and ~?) are parked on private-use characters meanwhile.
    .replace(/~\*/g, '')
    .replace(/~\?/g, '')
    .replace(/\*/g, '.*')
    .replace(/\?/g, '.')
    .replace(//g, '\\*')
    .replace(//g, '\\?');
  const re = new RegExp(opts.wholeCell ? `^${body}$` : body, flags);
  return (text) => re.test(text);
}

/** All cells matching a query, in row (or column) order. */
export function findAll(
  doc: SpreadsheetDocument,
  sheet: Sheet,
  query: string,
  opts: FindOptions = {},
): FoundCell[] {
  if (!query) return [];
  const match = textMatcher(query, opts);
  const out: FoundCell[] = [];
  for (const k of sheet.cells.keys()) {
    const row = Math.floor(k / 16384);
    const col = k % 16384;
    const text =
      opts.lookIn === 'values'
        ? doc.getDisplay(sheet, row, col).text
        : doc.getEditText(sheet, row, col).replace(/^'/, '');
    if (match(text)) out.push({ row, col });
  }
  return out.sort((a, b) =>
    opts.byColumns ? a.col - b.col || a.row - b.row : a.row - b.row || a.col - b.col,
  );
}

/** Replaces matches in the given cells. Returns the number of cells changed. */
export function replaceIn(
  doc: SpreadsheetDocument,
  sheet: Sheet,
  cells: FoundCell[],
  query: string,
  replacement: string,
  opts: FindOptions = {},
): number {
  const flags = opts.matchCase ? 'g' : 'gi';
  const body = query
    .replace(/[.+^${}()|[\]\\]/g, '\\$&')
    .replace(/\*/g, '.*')
    .replace(/\?/g, '.');
  const re = new RegExp(opts.wholeCell ? `^${body}$` : body, flags);
  let n = 0;
  doc.transact('Replace', () => {
    for (const { row, col } of cells) {
      const text = doc.getEditText(sheet, row, col);
      const next = text.replace(re, () => replacement);
      if (next !== text && doc.enterText(sheet, row, col, next) === undefined) n++;
    }
  });
  return n;
}
