import type { CoreProperties } from '../core-properties';

/** An error value such as `#DIV/0!` or `#N/A`. */
export interface CellError {
  error: string;
}

/** A cell value. Dates are serial numbers; `t="d"` cells are converted to 1900-system serials. */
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
  /** Range a shared/array formula master applies to (`ref`). */
  formulaRef?: string;
  /** Index into `XlsxWorkbook.formats` (the `s` attribute). Absent means 0. */
  style?: number;
}

/** A colour as CSS hex (`#RRGGBB`), with theme and indexed colours already resolved. */
export type XlsxColor = string;

export interface XlsxFont {
  name?: string;
  /** Points. */
  size?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: XlsxColor;
}

export type XlsxBorderStyle =
  | 'thin'
  | 'medium'
  | 'thick'
  | 'dashed'
  | 'dotted'
  | 'double'
  | 'hair'
  | 'mediumDashed'
  | 'dashDot'
  | 'mediumDashDot'
  | 'dashDotDot'
  | 'mediumDashDotDot'
  | 'slantDashDot';

export interface XlsxBorderSide {
  style: XlsxBorderStyle;
  color?: XlsxColor;
}

export interface XlsxBorder {
  left?: XlsxBorderSide;
  right?: XlsxBorderSide;
  top?: XlsxBorderSide;
  bottom?: XlsxBorderSide;
}

export interface XlsxAlignment {
  horizontal?:
    | 'general'
    | 'left'
    | 'center'
    | 'right'
    | 'fill'
    | 'justify'
    | 'centerContinuous'
    | 'distributed';
  vertical?: 'top' | 'center' | 'bottom' | 'justify' | 'distributed';
  wrapText?: boolean;
  indent?: number;
}

/** A resolved cell format (`cellXfs` entry, or a differential format for conditional rules). */
export interface XlsxCellFormat {
  /** Number format code, e.g. `0.00%`. Absent means General. */
  numFmt?: string;
  font?: XlsxFont;
  /** Solid fill colour. */
  fill?: XlsxColor;
  border?: XlsxBorder;
  alignment?: XlsxAlignment;
}

export interface XlsxColumn {
  /** First and last zero-based column the entry covers. */
  min: number;
  max: number;
  /** Width in characters, as stored in the file. */
  width?: number;
  hidden?: boolean;
  /** Column style index into `formats`. */
  style?: number;
}

export interface XlsxRow {
  /** Zero-based row index. */
  index: number;
  /** Height in points. */
  height?: number;
  hidden?: boolean;
  /** Row style index into `formats` (only when `customFormat`). */
  style?: number;
}

export type XlsxConditionalRule =
  | {
      type: 'cellIs';
      operator:
        | 'lessThan'
        | 'lessThanOrEqual'
        | 'equal'
        | 'notEqual'
        | 'greaterThanOrEqual'
        | 'greaterThan'
        | 'between'
        | 'notBetween';
      /** Formulas without `=`. */
      formulas: string[];
      format?: XlsxCellFormat;
    }
  | { type: 'containsText'; text: string; format?: XlsxCellFormat }
  | { type: 'duplicateValues' | 'uniqueValues'; format?: XlsxCellFormat }
  | { type: 'colorScale'; colors: XlsxColor[] };

export interface XlsxConditionalFormat {
  /** Space-separated ranges (`sqref`), e.g. `A1:A10 C1:C10`. */
  sqref: string;
  rules: XlsxConditionalRule[];
}

export interface XlsxSheet {
  name: string;
  /** Absolute part name of the worksheet. */
  partName: string;
  state: 'visible' | 'hidden' | 'veryHidden';
  cells: XlsxCell[];
  columns?: XlsxColumn[];
  rows?: XlsxRow[];
  /** Merged ranges such as `A1:C1`. */
  merges?: string[];
  /** Frozen rows and columns (top-left pane). */
  freeze?: { rows: number; cols: number };
  showGridLines?: boolean;
  showHeadings?: boolean;
  tabColor?: XlsxColor;
  /** AutoFilter range, e.g. `A1:D20`. */
  autoFilter?: string;
  conditionalFormats?: XlsxConditionalFormat[];
  /** Default row height in points. */
  defaultRowHeight?: number;
  /** Default column width in characters. */
  defaultColWidth?: number;
}

export interface XlsxDefinedName {
  name: string;
  /** Formula text without `=`. */
  formula: string;
  /** Index of the sheet the name is scoped to. */
  localSheet?: number;
  hidden?: boolean;
}

export interface XlsxWorkbook {
  sheets: XlsxSheet[];
  sharedStrings: string[];
  coreProperties: CoreProperties;
  /** Resolved `cellXfs`; cells refer to them by `style`. Index 0 is the default format. */
  formats: XlsxCellFormat[];
  definedNames: XlsxDefinedName[];
  /** Index of the sheet shown when the file opens. */
  activeSheet?: number;
  /** Serial numbers count days from 1904-01-01 (old Mac Excel) instead of 1900. */
  date1904?: boolean;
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
