import type { ReactNode } from 'react';

/*
 * Spreadsheet-specific line icons on the same 20x20 grid as @workdeck/ui's. They size
 * themselves from the ribbon button they sit in (16px small, 32px large) through CSS.
 */
function svg(children: ReactNode, fill = false): ReactNode {
  return (
    <svg
      className="wd-icon ws-icon"
      viewBox="0 0 20 20"
      fill={fill ? 'currentColor' : 'none'}
      stroke="currentColor"
      strokeWidth={1.4}
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden="true"
      focusable="false"
    >
      {children}
    </svg>
  );
}

const text = (t: string, size = 11) => (
  <text
    x="10"
    y="14"
    textAnchor="middle"
    fontSize={size}
    fontWeight={600}
    fill="currentColor"
    stroke="none"
    fontFamily="Segoe UI, system-ui, sans-serif"
  >
    {t}
  </text>
);

export const SheetIcons = {
  autoSum: svg(<path d="M15 4H5l6 6-6 6h10" />),
  fill: svg(<path d="M10 3v11M6 10l4 4 4-4M4 17h12" />),
  clear: svg(<path d="M4 16h12M7 13l6-9 3 2-6 9H7z" />),
  wrap: svg(<path d="M3 5h14M3 10h11a3 3 0 010 6h-3M12 14l-2 2 2 2M3 15h5" />),
  merge: svg(<path d="M2 4h16v12H2zM6 10H2m16 0h-4M8 8l-2 2 2 2M12 8l2 2-2 2" />),
  filter: svg(<path d="M3 4h14l-5.5 6.5V16l-3 1.5v-7z" />),
  sortAsc: svg(
    <>
      <path d="M14 4v12M11 13l3 3 3-3" />
      {
        <text x="6" y="9" textAnchor="middle" fontSize="7" fill="currentColor" stroke="none">
          A
        </text>
      }
      {
        <text x="6" y="17" textAnchor="middle" fontSize="7" fill="currentColor" stroke="none">
          Z
        </text>
      }
    </>,
  ),
  sortDesc: svg(
    <>
      <path d="M14 4v12M11 13l3 3 3-3" />
      {
        <text x="6" y="9" textAnchor="middle" fontSize="7" fill="currentColor" stroke="none">
          Z
        </text>
      }
      {
        <text x="6" y="17" textAnchor="middle" fontSize="7" fill="currentColor" stroke="none">
          A
        </text>
      }
    </>,
  ),
  freeze: svg(<path d="M3 3h14v14H3zM3 7h14M7 3v14" />),
  columnChart: svg(<path d="M3 17h14M5 17v-6h2v6M9 17V5h2v12M13 17V9h2v8" />),
  barChart: svg(<path d="M3 3v14M3 5h6v2H3M3 9h12v2H3M3 13h8v2H3" />),
  lineChart: svg(<path d="M3 17h14M3 3v14M4 14l4-5 3 3 5-7" />),
  pieChart: svg(<path d="M10 3a7 7 0 107 7h-7zM12 2v6h6a6 6 0 00-6-6z" />),
  scatterChart: svg(
    <>
      <path d="M3 17h14M3 3v14" />
      <circle cx="7" cy="12" r="1" />
      <circle cx="10" cy="8" r="1" />
      <circle cx="13" cy="10" r="1" />
      <circle cx="15" cy="5" r="1" />
    </>,
  ),
  areaChart: svg(<path d="M3 17h14M3 16l4-6 3 3 6-8v11z" />),
  insertCells: svg(<path d="M3 3h14v14H3zM3 10h14M10 3v14M14 6v4M12 8h4" />),
  deleteCells: svg(<path d="M3 3h14v14H3zM3 10h14M10 3v14M12 6l4 4M16 6l-4 4" />),
  formatCells: svg(<path d="M3 3h14v14H3zM3 8h14M8 3v14" />),
  condFormat: svg(<path d="M3 3h14v14H3zM3 8h14M3 13h14M8 3v14" />),
  currency: svg(text('$', 13)),
  percent: svg(text('%', 12)),
  comma: svg(text(',', 15)),
  incDecimal: svg(text('.0→', 8)),
  decDecimal: svg(text('←.0', 8)),
  alignTop: svg(<path d="M3 3h14M7 7h6M7 10h6M10 7v10" />),
  alignMiddle: svg(<path d="M3 10h14M6 6h8M6 14h8" />),
  alignBottom: svg(<path d="M3 17h14M7 13h6M7 10h6M10 3v10" />),
  fx: svg(text('fx', 11)),
  names: svg(<path d="M3 6h14v8H3zM6 10h8" />),
  calc: svg(<path d="M5 2h10v16H5zM7 5h6v3H7zM7 11h1M10 11h1M13 11h0M7 14h1M10 14h1M13 14h0" />),
  headings: svg(<path d="M3 3h14v14H3zM3 7h14M7 3v14" />),
  zoomSel: svg(<path d="M8.5 3a5.5 5.5 0 104 9.3L17 17M6 8.5h5M8.5 6v5" />),
  hundred: svg(text('100', 8)),
  insertRow: svg(<path d="M3 4h14M3 16h14M10 7v6M7 10h6" />),
  logical: svg(text('?', 13)),
  textFn: svg(text('A', 13)),
  dateFn: svg(<path d="M3 5h14v12H3zM3 9h14M7 3v4M13 3v4" />),
  lookupFn: svg(<path d="M8.5 3a5.5 5.5 0 104 9.3L17 17" />),
  mathFn: svg(text('θ', 13)),
  moreFn: svg(text('…', 13)),
  painter: svg(<path d="M4 3h10v4H4zM14 5h2v4h-6v3M9 12h2v5H9z" />),
  macros: svg(<path d="M7 6l-4 4 4 4M13 6l4 4-4 4M11 4l-2 12" />),
  record: svg(<circle cx="10" cy="10" r="5" />, true),
};
