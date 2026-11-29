import { parseRange, type CellRange } from './address';

/** Colours Excel uses for references while editing a formula. */
export const REF_COLORS = [
  '#3366CC',
  '#DC3912',
  '#8B3FB5',
  '#109618',
  '#D45500',
  '#0099C6',
  '#B8860B',
  '#DD4477',
];

export interface RefToken {
  start: number;
  end: number;
  text: string;
  sheet?: string;
  range: CellRange;
  color: string;
}

const REF_RE =
  /(?:(?:'(?:[^']|'')+'|[A-Za-z_][\w.]*)!)?(?:\$?[A-Za-z]{1,3}\$?\d{1,7}(?::\$?[A-Za-z]{1,3}\$?\d{1,7})?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d{1,7}:\$?\d{1,7})/y;

/** Finds cell references in formula text (outside string literals), with colours. */
export function scanReferences(text: string): RefToken[] {
  if (!text.startsWith('=')) return [];
  const out: RefToken[] = [];
  const colorOf = new Map<string, string>();
  let i = 1;
  while (i < text.length) {
    const ch = text[i]!;
    if (ch === '"') {
      const end = text.indexOf('"', i + 1);
      i = end < 0 ? text.length : end + 1;
      continue;
    }
    REF_RE.lastIndex = i;
    const m = REF_RE.exec(text);
    if (m && !/[\w(!]/.test(text[i + m[0].length] ?? '')) {
      const parsed = parseRange(m[0]);
      if (parsed) {
        const key = m[0].replace(/\$/g, '').toUpperCase();
        let color = colorOf.get(key);
        if (!color) {
          color = REF_COLORS[colorOf.size % REF_COLORS.length]!;
          colorOf.set(key, color);
        }
        out.push({
          start: i,
          end: i + m[0].length,
          text: m[0],
          sheet: parsed.sheet,
          range: parsed.range,
          color,
        });
        i += m[0].length;
        continue;
      }
    }
    // Skip identifiers and numbers as a whole so "LOG10" is not read as "G10".
    const word = /^[\w.]+/.exec(text.slice(i));
    i += word ? word[0].length : 1;
  }
  return out;
}

/**
 * True when the caret sits where a reference can be inserted by clicking or with the arrow
 * keys (after `=`, an operator, `(` or `,`).
 */
export function canInsertReference(text: string, caret: number): boolean {
  if (!text.startsWith('=')) return false;
  const before = text.slice(0, caret).trimEnd();
  if (!before.length) return false;
  const last = before[before.length - 1]!;
  return '=+-*/^&,(<>:;'.includes(last) && /^\s*(?:[),]|$)/.test(text.slice(caret));
}

/** The reference token that ends at (or contains) the caret, if any. */
export function referenceAt(text: string, caret: number): RefToken | undefined {
  return scanReferences(text).find((r) => caret >= r.start && caret <= r.end);
}

function cycleRef(ref: string): string {
  // A1 -> $A$1 -> A$1 -> $A1 -> A1, for each part of a range.
  return ref.replace(
    /(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})/g,
    (_m, dc: string, c: string, dr: string, r: string) => {
      if (!dc && !dr) return `$${c}$${r}`;
      if (dc && dr) return `${c}$${r}`;
      if (!dc && dr) return `$${c}${r}`;
      return `${c}${r}`;
    },
  );
}

/** F4: toggles absolute/relative on the reference at the caret. */
export function toggleAbsolute(
  text: string,
  caret: number,
): { text: string; caret: number } | undefined {
  const ref = referenceAt(text, caret);
  if (!ref) return undefined;
  const bang = ref.text.lastIndexOf('!');
  const prefix = bang >= 0 ? ref.text.slice(0, bang + 1) : '';
  const next = prefix + cycleRef(ref.text.slice(prefix.length));
  return {
    text: text.slice(0, ref.start) + next + text.slice(ref.end),
    caret: ref.start + next.length,
  };
}

/** Function-name prefix being typed at the caret, for autocomplete. */
export function functionPrefixAt(
  text: string,
  caret: number,
): { start: number; prefix: string } | undefined {
  if (!text.startsWith('=')) return undefined;
  const before = text.slice(0, caret);
  // Not inside a string literal.
  if ((before.match(/"/g)?.length ?? 0) % 2 === 1) return undefined;
  const m = /([A-Za-z_][\w.]*)$/.exec(before);
  if (!m) return undefined;
  const start = caret - m[1]!.length;
  const prev = text[start - 1] ?? '';
  if (!'=+-*/^&,(<>; '.includes(prev)) return undefined;
  if (/^[A-Za-z]{1,3}\d+$/.test(m[1]!)) return undefined;
  return { start, prefix: m[1]! };
}

/** Innermost function call whose argument list contains the caret, and the argument index. */
export function activeFunction(
  text: string,
  caret: number,
): { name: string; arg: number } | undefined {
  const stack: { name: string; arg: number }[] = [];
  let inString = false;
  for (let i = 0; i < caret && i < text.length; i++) {
    const ch = text[i]!;
    if (ch === '"') inString = !inString;
    if (inString) continue;
    if (ch === '(') {
      const m = /([A-Za-z_][\w.]*)$/.exec(text.slice(0, i));
      stack.push({ name: m ? m[1]!.toUpperCase() : '', arg: 0 });
    } else if (ch === ')') stack.pop();
    else if (ch === ',' && stack.length) stack[stack.length - 1]!.arg++;
  }
  for (let i = stack.length - 1; i >= 0; i--) if (stack[i]!.name) return stack[i];
  return undefined;
}
