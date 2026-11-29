/** Excel error codes. */
export type ErrorCode =
  '#NULL!' | '#DIV/0!' | '#VALUE!' | '#REF!' | '#NAME?' | '#NUM!' | '#N/A' | '#SPILL!' | '#CALC!';

export const ERROR_CODES: readonly ErrorCode[] = [
  '#NULL!',
  '#DIV/0!',
  '#VALUE!',
  '#REF!',
  '#NAME?',
  '#NUM!',
  '#N/A',
  '#SPILL!',
  '#CALC!',
];

/** An Excel error value. One shared instance per code, so `===` works. */
export class FormulaError {
  private constructor(readonly code: ErrorCode) {}

  private static readonly instances = new Map<ErrorCode, FormulaError>();

  static of(code: ErrorCode): FormulaError {
    let e = FormulaError.instances.get(code);
    if (!e) {
      e = new FormulaError(code);
      FormulaError.instances.set(code, e);
    }
    return e;
  }

  toString(): string {
    return this.code;
  }
}

export const Errors = {
  NULL: FormulaError.of('#NULL!'),
  DIV0: FormulaError.of('#DIV/0!'),
  VALUE: FormulaError.of('#VALUE!'),
  REF: FormulaError.of('#REF!'),
  NAME: FormulaError.of('#NAME?'),
  NUM: FormulaError.of('#NUM!'),
  NA: FormulaError.of('#N/A'),
  SPILL: FormulaError.of('#SPILL!'),
  CALC: FormulaError.of('#CALC!'),
} as const;

/** A single cell value. `null` is a blank cell. */
export type Scalar = number | string | boolean | FormulaError | null;

/** A 2D array of values, row-major. Always at least 1x1. */
export type Matrix = Scalar[][];

/** A rectangular reference to cells on one sheet (0-based, inclusive). */
export class RangeRef {
  constructor(
    readonly sheet: string,
    readonly top: number,
    readonly left: number,
    readonly bottom: number,
    readonly right: number,
  ) {}

  get height(): number {
    return this.bottom - this.top + 1;
  }

  get width(): number {
    return this.right - this.left + 1;
  }

  get isCell(): boolean {
    return this.top === this.bottom && this.left === this.right;
  }
}

/** Anything an expression can evaluate to. */
export type Value = Scalar | Matrix | RangeRef;

export function isError(v: unknown): v is FormulaError {
  return v instanceof FormulaError;
}

export function isMatrix(v: Value | undefined): v is Matrix {
  return Array.isArray(v);
}

/** Where the evaluator reads cell contents and defined names from. */
export interface CellSource {
  /** Current value of a cell (0-based row/col). Blank cells return null. */
  getValue(sheet: string, row: number, col: number): Scalar;
  /** Optional fast path for reading a whole rectangle. */
  getRange?(ref: RangeRef): Matrix;
  /** Used extent of a sheet, used to clip whole-row/column references. */
  getBounds?(sheet: string): { rows: number; cols: number };
  /** False when a sheet does not exist (references to it give #REF!). */
  hasSheet?(sheet: string): boolean;
  /** Formula text (without `=`) of a defined name, scoped to `sheet` first. */
  getName?(name: string, sheet: string): string | undefined;
  /** The area a dynamic array formula at this cell spills into, if it spilled. */
  getSpill?(sheet: string, row: number, col: number): RangeRef | undefined;
}
