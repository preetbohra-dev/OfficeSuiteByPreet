/** Excel grid limits. */
export const MAX_ROWS = 1_048_576;
export const MAX_COLS = 16_384;

/** 0-based column index to letters: 0 → A, 26 → AA. */
export function columnToLetters(col: number): string {
  let s = '';
  let n = col + 1;
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

/** Column letters (any case) to a 0-based index. Returns -1 if invalid. */
export function lettersToColumn(letters: string): number {
  if (!/^[A-Za-z]{1,3}$/.test(letters)) return -1;
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

export interface CellAddress {
  sheet?: string;
  row: number;
  col: number;
}

/** Parses `A1`, `$B$2` or `Sheet1!C3` / `'My Sheet'!C3` into 0-based coordinates. */
export function parseAddress(text: string): CellAddress | undefined {
  const m = /^(?:(?:'((?:[^']|'')+)'|([^'!]+))!)?\$?([A-Za-z]{1,3})\$?(\d{1,7})$/.exec(text.trim());
  if (!m) return undefined;
  const col = lettersToColumn(m[3]!);
  const row = Number(m[4]) - 1;
  if (col < 0 || col >= MAX_COLS || row < 0 || row >= MAX_ROWS) return undefined;
  const sheet = m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2];
  return sheet === undefined ? { row, col } : { sheet, row, col };
}

/** Formats 0-based coordinates as `A1`, optionally sheet-qualified. */
export function formatAddress(row: number, col: number, sheet?: string): string {
  const a1 = columnToLetters(col) + (row + 1);
  return sheet === undefined ? a1 : `${quoteSheetName(sheet)}!${a1}`;
}

/** Quotes a sheet name for use in a formula when it needs it. */
export function quoteSheetName(name: string): string {
  const plain =
    /^[A-Za-z_À-￿][\w.À-￿]*$/.test(name) &&
    !/^[A-Za-z]{1,3}\d+$/.test(name) &&
    !/^(TRUE|FALSE)$/i.test(name) &&
    !/^R\d*C\d*$/i.test(name);
  return plain ? name : `'${name.replace(/'/g, "''")}'`;
}
