import type { CSSProperties } from 'react';
import { cellKey } from '../model/address';
import type { SpreadsheetDocument } from '../model/document';
import type { Sheet } from '../model/sheet';
import { FONT_FALLBACK, type BorderSide } from '../model/style';

const MAX_PRINT_CELLS = 200_000;

function border(b: BorderSide | undefined): string | undefined {
  if (!b) return undefined;
  const w = b.style === 'medium' ? 2 : b.style === 'thick' ? 3 : b.style === 'double' ? 3 : 1;
  const s =
    b.style === 'dashed'
      ? 'dashed'
      : b.style === 'dotted'
        ? 'dotted'
        : b.style === 'double'
          ? 'double'
          : 'solid';
  return `${w}px ${s} ${b.color ?? '#000'}`;
}

/** The used range of a sheet as an HTML table, shown only when printing. */
export function PrintView({ doc, sheet }: { doc: SpreadsheetDocument; sheet: Sheet }) {
  const used = doc.usedRange(sheet, true);
  if (!used) return <div className="ws-print" />;
  const bottom = Math.min(used.bottom, used.top + Math.floor(MAX_PRINT_CELLS / (used.right + 1)));
  const rows: number[] = [];
  for (let r = 0; r <= bottom; r++) if (!sheet.rows.isHidden(r)) rows.push(r);
  const cols: number[] = [];
  for (let c = 0; c <= used.right; c++) if (!sheet.cols.isHidden(c)) cols.push(c);
  const covered = new Set<number>();
  for (const m of sheet.merges)
    for (let r = m.top; r <= m.bottom; r++)
      for (let c = m.left; c <= m.right; c++)
        if (r !== m.top || c !== m.left) covered.add(cellKey(r, c));
  return (
    <div className="ws-print" aria-hidden="true">
      <table style={{ fontFamily: FONT_FALLBACK }}>
        <colgroup>
          {cols.map((c) => (
            <col key={c} style={{ width: sheet.cols.size(c) }} />
          ))}
        </colgroup>
        <tbody>
          {rows.map((r) => (
            <tr key={r} style={{ height: sheet.rows.size(r) }}>
              {cols.map((c) => {
                if (covered.has(cellKey(r, c))) return null;
                const m = doc.mergeAt(sheet, r, c);
                const s = doc.getStyle(sheet, r, c);
                const d = doc.getDisplay(sheet, r, c);
                const style: CSSProperties = {
                  fontWeight: s.bold ? 700 : undefined,
                  fontStyle: s.italic ? 'italic' : undefined,
                  textDecoration:
                    [s.underline && 'underline', s.strike && 'line-through']
                      .filter(Boolean)
                      .join(' ') || undefined,
                  fontFamily: s.font,
                  fontSize: s.size ? `${s.size}pt` : undefined,
                  color: d.color ?? s.color,
                  background: s.fill,
                  textAlign:
                    s.hAlign ??
                    (d.kind === 'number'
                      ? 'right'
                      : d.kind === 'boolean' || d.kind === 'error'
                        ? 'center'
                        : 'left'),
                  verticalAlign: s.vAlign === 'middle' ? 'middle' : (s.vAlign ?? 'bottom'),
                  whiteSpace: s.wrap ? 'pre-wrap' : 'pre',
                  borderTop: border(s.borderTop),
                  borderBottom: border(s.borderBottom),
                  borderLeft: border(s.borderLeft),
                  borderRight: border(s.borderRight),
                };
                return (
                  <td
                    key={c}
                    style={style}
                    rowSpan={m ? m.bottom - m.top + 1 : undefined}
                    colSpan={m ? m.right - m.left + 1 : undefined}
                  >
                    {d.text}
                  </td>
                );
              })}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}
