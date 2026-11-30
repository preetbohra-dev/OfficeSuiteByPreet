import type { SpreadsheetDocument } from '../model/document';
import { formatRange, parseRange, type CellRange } from '../model/address';
import type { Sheet } from '../model/sheet';
import { STYLE_KEYS, type StylePatch } from '../model/style';

/*
 * Macros: JavaScript run against a snapshot of the active sheet. Reads come from the
 * snapshot; writes are collected as operations and applied afterwards as one undo step, so a
 * macro never touches the document (or the app) directly. In the app the code runs in a
 * Worker with network access removed and a time limit.
 */

/** A macro in the user's library. */
export interface SavedMacro {
  id: string;
  name: string;
  code: string;
}

export type MacroOp =
  | { op: 'set'; ref: string; input: string | number | boolean | null }
  | { op: 'clear'; range: string }
  | { op: 'format'; range: string; style: StylePatch };

/** What a macro can see: the active sheet's contents and the selection. */
export interface MacroSnapshot {
  sheet: string;
  sheets: string[];
  selection: string;
  usedRange: string | null;
  /** Cell inputs by A1 address: literals, or formula text starting with `=`. */
  inputs: Record<string, string | number | boolean>;
  /** Calculated values by A1 address. */
  values: Record<string, string | number | boolean | null>;
}

export interface MacroResult {
  ops: MacroOp[];
  log: string[];
  error?: string;
}

const A1 = /^\$?([A-Z]{1,3})\$?(\d{1,7})$/i;

function cellRef(ref: unknown): string {
  const m = typeof ref === 'string' ? A1.exec(ref.trim()) : null;
  if (!m) throw new Error(`Not a cell address: ${String(ref)}`);
  return `${m[1]!.toUpperCase()}${m[2]}`;
}

function rangeRef(ref: unknown): string {
  if (typeof ref !== 'string' || !parseRange(ref.trim())) {
    throw new Error(`Not a range: ${String(ref)}`);
  }
  return ref.trim().toUpperCase();
}

/**
 * Runs macro code against a snapshot. The code sees `sheet`, `workbook` and `log`; nothing
 * else of the app. Pure apart from the JavaScript it evaluates; the Worker wraps it.
 */
export function executeMacro(code: string, snapshot: MacroSnapshot): MacroResult {
  const ops: MacroOp[] = [];
  const log: string[] = [];
  const inputs = { ...snapshot.inputs };
  const values = { ...snapshot.values };
  const sheet = Object.freeze({
    name: snapshot.sheet,
    selection: snapshot.selection,
    usedRange: snapshot.usedRange,
    /** The value shown in a cell (formulas give their last calculated value). */
    get: (ref: string) => values[cellRef(ref)] ?? null,
    /** A cell's formula, or null. */
    getFormula: (ref: string) => {
      const input = inputs[cellRef(ref)];
      return typeof input === 'string' && input.startsWith('=') ? input : null;
    },
    /** Sets a value; text starting with `=` is a formula. */
    set: (ref: string, value: unknown) => {
      const at = cellRef(ref);
      const input =
        value === null || value === undefined
          ? null
          : typeof value === 'number' || typeof value === 'boolean'
            ? value
            : String(value);
      ops.push({ op: 'set', ref: at, input });
      if (input === null) {
        delete inputs[at];
        values[at] = null;
      } else {
        inputs[at] = input;
        values[at] = typeof input === 'string' && input.startsWith('=') ? null : input;
      }
    },
    clear: (range: string) => ops.push({ op: 'clear', range: rangeRef(range) }),
    /** Formats a range: bold, italic, underline, strike, font, size, color, fill, numFmt, hAlign, vAlign, wrap. */
    format: (range: string, style: Record<string, unknown>) => {
      const patch: StylePatch = {};
      for (const [k, v] of Object.entries(style ?? {})) {
        if (!(STYLE_KEYS as string[]).includes(k)) throw new Error(`Unknown format: ${k}`);
        (patch as Record<string, unknown>)[k] = v;
      }
      ops.push({ op: 'format', range: rangeRef(range), style: patch });
    },
  });
  const workbook = Object.freeze({ sheets: [...snapshot.sheets] });
  const print = (...args: unknown[]) =>
    log.push(args.map((a) => (typeof a === 'string' ? a : JSON.stringify(a))).join(' '));
  try {
    // The macro's own code, run with only these names in scope.
    new Function('sheet', 'workbook', 'log', `"use strict";\n${code}`)(sheet, workbook, print);
    return { ops, log };
  } catch (e) {
    return { ops: [], log, error: e instanceof Error ? e.message : String(e) };
  }
}

/** The snapshot a macro run starts from. */
export function macroSnapshot(
  doc: SpreadsheetDocument,
  sheet: Sheet,
  selection: CellRange,
): MacroSnapshot {
  const used = doc.usedRange(sheet);
  const inputs: MacroSnapshot['inputs'] = {};
  const values: MacroSnapshot['values'] = {};
  if (used) {
    for (let row = used.top; row <= used.bottom; row++) {
      for (let col = used.left; col <= used.right; col++) {
        const at = formatRange({ top: row, left: col, bottom: row, right: col });
        const input = doc.getInput(sheet, row, col);
        if (input !== null) inputs[at] = input;
        const value = doc.getValue(sheet, row, col);
        if (value !== null) values[at] = typeof value === 'object' ? value.code : value;
      }
    }
  }
  return {
    sheet: sheet.name,
    sheets: doc.sheets.map((s) => s.name),
    selection: formatRange(selection),
    usedRange: used ? formatRange(used) : null,
    inputs,
    values,
  };
}

/** Applies a macro's operations to the sheet as one undo step. */
export function applyMacroOps(doc: SpreadsheetDocument, sheet: Sheet, ops: MacroOp[]): void {
  if (!ops.length) return;
  doc.transact('Run Macro', () => {
    for (const op of ops) {
      if (op.op === 'set') {
        const r = parseRange(op.ref)!.range;
        if (op.input === null) doc.setInput(sheet, r.top, r.left, null);
        else doc.enterText(sheet, r.top, r.left, String(op.input));
      } else if (op.op === 'clear') {
        doc.clear(sheet, [parseRange(op.range)!.range]);
      } else {
        doc.applyStyle(sheet, [parseRange(op.range)!.range], op.style);
      }
    }
  });
}

/** Turns recorded edits into macro statements. */
export const recordedStatement = {
  set: (range: CellRange, text: string) =>
    `sheet.set(${JSON.stringify(formatRange(range))}, ${JSON.stringify(text)});`,
  clear: (range: CellRange) => `sheet.clear(${JSON.stringify(formatRange(range))});`,
  format: (range: CellRange, patch: StylePatch) =>
    `sheet.format(${JSON.stringify(formatRange(range))}, ${JSON.stringify(patch)});`,
};
