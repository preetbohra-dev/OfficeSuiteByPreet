/*
 * OpenFormula (ODF) ↔ Excel formula syntax. They share functions and operators; the
 * differences are references (`[.A1]`, `[Sheet2.A1:.B2]` vs `A1`, `Sheet2!A1:B2`), the
 * argument separator (`;` vs `,`) and inline arrays (`{1;2|3;4}` vs `{1,2;3,4}`).
 */

/** Calls `fn` on each part of a formula outside string literals and quoted names. */
function outsideStrings(formula: string, fn: (code: string) => string): string {
  let out = '';
  let code = '';
  for (let i = 0; i < formula.length; i++) {
    const ch = formula[i]!;
    if (ch === '"') {
      out += fn(code);
      code = '';
      let j = i + 1;
      while (j < formula.length) {
        if (formula[j] === '"' && formula[j + 1] === '"') j += 2;
        else if (formula[j] === '"') break;
        else j++;
      }
      out += formula.slice(i, j + 1);
      i = j;
    } else {
      code += ch;
    }
  }
  return out + fn(code);
}

/** A sheet name in an ODF reference (unquoted ones cannot contain `.`). */
const SHEET = String.raw`(?:'(?:[^']|'')+'|[^\s.'\[\]:!$]+)`;
/** A sheet name before `!` in an Excel reference. */
const XL_SHEET = String.raw`(?:'(?:[^']|'')+'|[\wÀ-￿][\w.À-￿]*)`;
const CELL = String.raw`\$?[A-Za-z]{1,3}\$?\d+`;

/** One side of an ODF reference: optional `$Sheet` then `.A1`. */
function odfPart(part: string): { sheet?: string; cell: string } {
  const m = new RegExp(String.raw`^\$?(${SHEET})?\.(${CELL})$`).exec(part.trim());
  if (!m) return { cell: part.replace(/^\./, '') };
  return m[1] ? { sheet: m[1], cell: m[2]! } : { cell: m[2]! };
}

/** `of:=SUM([.A1:.B2];[Sheet2.C3])` → `SUM(A1:B2,Sheet2!C3)`. */
export function fromOpenFormula(formula: string): string {
  const body = formula.replace(/^(?:of:)?=/, '');
  return outsideStrings(body, (code) =>
    code
      .replace(/\[([^\]]*)\]/g, (_m, ref: string) => {
        const [a, b] = ref.split(':').map(odfPart) as [
          { sheet?: string; cell: string },
          { sheet?: string; cell: string }?,
        ];
        const sheet = a.sheet ? `${a.sheet}!` : '';
        // shortcut: a 3-D range across sheets keeps only the first sheet.
        return b ? `${sheet}${a.cell}:${b.cell}` : `${sheet}${a.cell}`;
      })
      // Array rows (`|`) become `;` only after the argument separators are converted.
      .replace(/\{([^}]*)\}/g, (_m, inner: string) => `{${inner.replace(/\|/g, '\uE000')}}`)
      .replace(/;/g, ',')
      .replace(/\uE000/g, ';'),
  );
}

/** `SUM(A1:B2,Sheet2!C3)` → `of:=SUM([.A1:.B2];[Sheet2.C3])`. */
export function toOpenFormula(formula: string): string {
  const body = formula.replace(/^=/, '');
  const ref = new RegExp(
    String.raw`(?<![\w.$'])(?:(${XL_SHEET})!)?(${CELL})(?::(${CELL}))?(?![\w(!])`,
    'g',
  );
  return (
    'of:=' +
    outsideStrings(body, (code) =>
      code
        .replace(
          /\{([^}]*)\}/g,
          (_m, inner: string) => `{${inner.replace(/;/g, '|').replace(/,/g, ';')}}`,
        )
        .replace(/,/g, ';')
        .replace(ref, (_m, sheet: string | undefined, a: string, b: string | undefined) => {
          // ODF separates sheet and cell with '.', so a name containing one needs quotes.
          const name =
            sheet && !sheet.startsWith("'") && sheet.includes('.') ? `'${sheet}'` : sheet;
          const start = `${name ?? ''}.${a}`;
          return b ? `[${start}:.${b}]` : `[${start}]`;
        }),
    )
  );
}
