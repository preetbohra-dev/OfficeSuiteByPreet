import { MAX_COLS, MAX_ROWS, type CellRange } from './address';
import { Axis } from './axis';
import type { CellInput } from './numberFormat';
import type { CellStyle } from './style';

export const DEFAULT_COL_WIDTH = 64;
export const DEFAULT_ROW_HEIGHT = 20;

/** Highlight produced by a conditional formatting rule. */
export interface CondStyle {
  fill?: string;
  color?: string;
  bold?: boolean;
}

export type CellIsOperator = 'gt' | 'lt' | 'ge' | 'le' | 'eq' | 'ne' | 'between';

export type CondRule =
  | {
      id: string;
      ranges: CellRange[];
      type: 'cellIs';
      operator: CellIsOperator;
      /** Literal numbers or text. */
      values: [string] | [string, string];
      style: CondStyle;
    }
  | { id: string; ranges: CellRange[]; type: 'containsText'; text: string; style: CondStyle }
  | { id: string; ranges: CellRange[]; type: 'duplicate'; unique?: boolean; style: CondStyle }
  | {
      id: string;
      ranges: CellRange[];
      type: 'colorScale';
      /** Lowest, (midpoint,) highest colour. */
      colors: [string, string] | [string, string, string];
    };

export type FilterOperator =
  | 'eq'
  | 'ne'
  | 'gt'
  | 'ge'
  | 'lt'
  | 'le'
  | 'beginsWith'
  | 'endsWith'
  | 'contains'
  | 'notContains';

export interface FilterCondition {
  operator: FilterOperator;
  value: string;
}

export type ColumnFilter =
  | {
      kind: 'values';
      /** Display texts to keep. */
      values: string[];
      blanks: boolean;
    }
  | { kind: 'condition'; conditions: FilterCondition[]; join: 'and' | 'or' };

export interface AutoFilter {
  /** Header row plus data. */
  range: CellRange;
  /** Keyed by absolute column index. */
  columns: Record<number, ColumnFilter>;
}

export type ChartType = 'column' | 'bar' | 'line' | 'pie' | 'scatter' | 'area';

export interface ChartModel {
  id: string;
  type: ChartType;
  /** Data range on the same sheet. */
  source: CellRange;
  title?: string;
  /** Position and size in sheet pixels at 100% zoom. */
  x: number;
  y: number;
  width: number;
  height: number;
}

/** Presentation and contents of one worksheet. Values are evaluated by the formula engine. */
let nextSheetId = 1;

export class Sheet {
  /** Stable identity that survives renames and undo snapshots. */
  id = nextSheetId++;
  /** Raw contents keyed by `cellKey`. Formulas are strings starting with `=`. */
  cells = new Map<number, CellInput>();
  styles = new Map<number, CellStyle>();
  /** Whole-sheet formatting (Select All). */
  defaultStyle?: CellStyle;
  rowStyles = new Map<number, CellStyle>();
  colStyles = new Map<number, CellStyle>();
  cols = new Axis(MAX_COLS, DEFAULT_COL_WIDTH);
  rows = new Axis(MAX_ROWS, DEFAULT_ROW_HEIGHT);
  merges: CellRange[] = [];
  freeze = { rows: 0, cols: 0 };
  showGridlines = true;
  showHeadings = true;
  tabColor?: string;
  filter?: AutoFilter;
  /** Rows hidden by the AutoFilter (a subset of hidden rows). */
  filterHidden = new Set<number>();
  condFormats: CondRule[] = [];
  charts: ChartModel[] = [];

  constructor(public name: string) {}

  /** Deep copy, used for undo snapshots of structural changes. */
  clone(): Sheet {
    const s = new Sheet(this.name);
    s.id = this.id;
    s.defaultStyle = this.defaultStyle;
    s.cells = new Map(this.cells);
    s.styles = new Map(this.styles);
    s.rowStyles = new Map(this.rowStyles);
    s.colStyles = new Map(this.colStyles);
    s.cols = this.cols.clone();
    s.rows = this.rows.clone();
    s.merges = this.merges.map((m) => ({ ...m }));
    s.freeze = { ...this.freeze };
    s.showGridlines = this.showGridlines;
    s.showHeadings = this.showHeadings;
    s.tabColor = this.tabColor;
    s.filter = this.filter ? structuredClone(this.filter) : undefined;
    s.filterHidden = new Set(this.filterHidden);
    s.condFormats = structuredClone(this.condFormats);
    s.charts = this.charts.map((c) => ({ ...c, source: { ...c.source } }));
    return s;
  }
}
