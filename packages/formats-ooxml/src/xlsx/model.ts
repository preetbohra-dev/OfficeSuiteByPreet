import type { CoreProperties } from '../core-properties';

/** An error value such as `#DIV/0!` or `#N/A`. */
export interface CellError {
  error: string;
}

/** A cell value. Dates are stored as serial numbers (or ISO strings for `t="d"` cells). */
export type CellValue = number | string | boolean | CellError | null;

export interface XlsxCell {
  /** A1-style reference. */
  ref: string;
  /** Zero-based row index. */
  row: number;
  /** Zero-based column index. */
  col: number;
  /** Value, or the cached result for formula cells. */
  value: CellValue;
  /** Formula text without the leading `=`. Absent for cells that only reference a shared formula. */
  formula?: string;
  formulaKind?: 'normal' | 'shared' | 'array' | 'dataTable';
  /** Shared formula group index (`si`). */
  sharedIndex?: number;
}

export interface XlsxSheet {
  name: string;
  /** Absolute part name of the worksheet. */
  partName: string;
  state: 'visible' | 'hidden' | 'veryHidden';
  cells: XlsxCell[];
}

export interface XlsxWorkbook {
  sheets: XlsxSheet[];
  sharedStrings: string[];
  coreProperties: CoreProperties;
}

/** Looks up a cell by A1 reference. */
export function getCell(sheet: XlsxSheet, ref: string): XlsxCell | undefined {
  const upper = ref.toUpperCase().replace(/\$/g, '');
  return sheet.cells.find((c) => c.ref === upper);
}

/** Decodes Excel's `_xHHHH_` escapes for characters XML cannot carry. */
export function decodeExcelString(value: string): string {
  if (value.indexOf('_x') < 0) return value;
  return value.replace(/_x([0-9A-Fa-f]{4})_/g, (_m, hex: string) =>
    String.fromCharCode(parseInt(hex, 16)),
  );
}

/** Encodes characters XML cannot carry as `_xHHHH_`, escaping literal `_xHHHH_` sequences. */
export function encodeExcelString(value: string): string {
  return value.replace(/_(x[0-9A-Fa-f]{4}_)/g, '_x005F_$1').replace(
    // eslint-disable-next-line no-control-regex
    /[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g,
    (ch) => `_x${ch.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')}_`,
  );
}
