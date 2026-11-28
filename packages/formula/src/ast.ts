import type { ErrorCode } from './types';

/** One coordinate of a reference: 0-based index plus whether it is `$`-anchored. */
export interface RefPart {
  index: number;
  abs: boolean;
}

export type BinaryOp =
  '+' | '-' | '*' | '/' | '^' | '&' | '=' | '<>' | '<' | '>' | '<=' | '>=' | ':';

/** A parsed formula expression. */
export type Node =
  | { type: 'number'; value: number }
  | { type: 'string'; value: string }
  | { type: 'boolean'; value: boolean }
  | { type: 'error'; code: ErrorCode }
  /** A single cell such as `A1` or `Sheet1!$B$2`. */
  | { type: 'ref'; sheet?: string; row: RefPart; col: RefPart }
  /**
   * A rectangle. `rows` is absent for whole columns (`A:B`), `cols` for whole rows (`1:3`).
   * Pairs are stored normalised (start <= end).
   */
  | { type: 'range'; sheet?: string; rows?: [RefPart, RefPart]; cols?: [RefPart, RefPart] }
  | { type: 'name'; name: string }
  | { type: 'call'; name: string; args: Node[] }
  | { type: 'unary'; op: '+' | '-'; operand: Node }
  | { type: 'percent'; operand: Node }
  | { type: 'binary'; op: BinaryOp; left: Node; right: Node }
  | { type: 'array'; rows: Node[][] }
  | { type: 'paren'; expr: Node }
  /** An omitted function argument, as in `IF(A1,,1)`. */
  | { type: 'missing' };

export type NodeOf<T extends Node['type']> = Extract<Node, { type: T }>;
