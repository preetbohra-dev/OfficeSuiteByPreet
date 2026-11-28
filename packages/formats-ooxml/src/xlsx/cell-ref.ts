/** Zero-based cell position. */
export interface CellPosition {
  row: number;
  col: number;
}

/** Column letters for a zero-based column index (`0` → `A`, `26` → `AA`). */
export function columnName(col: number): string {
  let n = col + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

/** Zero-based column index for column letters (case-insensitive). */
export function columnIndex(letters: string): number {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

/** A1-style reference for a zero-based position. */
export function formatCellRef(pos: CellPosition): string {
  return `${columnName(pos.col)}${pos.row + 1}`;
}

/** Parses an A1-style reference (`$` markers allowed). Returns undefined if malformed. */
export function parseCellRef(ref: string): CellPosition | undefined {
  const m = /^\$?([A-Za-z]{1,3})\$?([1-9]\d*)$/.exec(ref);
  if (!m) return undefined;
  return { row: Number(m[2]) - 1, col: columnIndex(m[1]!) };
}
