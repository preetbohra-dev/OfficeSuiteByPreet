import type { ReactNode } from 'react';

/*
 * Workdeck's own line icons, drawn on a 20x20 grid with `currentColor` strokes so they
 * follow every theme (including high contrast). Kept deliberately small: apps can pass
 * any ReactNode as a control icon, e.g. a Fluent UI System Icon, where they need more.
 */

const T = (text: string, extra?: ReactNode, style?: Record<string, string | number>) => (
  <>
    <text
      x="10"
      y="14.5"
      textAnchor="middle"
      fontSize="13"
      fontFamily="Georgia, 'Times New Roman', serif"
      fill="currentColor"
      stroke="none"
      style={style}
    >
      {text}
    </text>
    {extra}
  </>
);

const lines = (...ys: [number, number, number][]) =>
  ys.map(([y, x1, x2], i) => <path key={i} d={`M${x1} ${y}H${x2}`} />);

const GLYPHS = {
  save: (
    <>
      <path d="M4 3h10l3 3v11H4z" />
      <path d="M7 3v4h6V3M7 17v-5h7v5" />
    </>
  ),
  undo: <path d="M7 5 3 9l4 4M3 9h9a5 5 0 0 1 0 10h-2" />,
  redo: <path d="m13 5 4 4-4 4M17 9H8a5 5 0 0 0 0 10h2" />,
  cut: (
    <>
      <circle cx="6" cy="14.5" r="2.5" />
      <circle cx="14" cy="14.5" r="2.5" />
      <path d="M7.5 12.5 14 3M12.5 12.5 6 3" />
    </>
  ),
  copy: (
    <>
      <rect x="7" y="6" width="9" height="11" rx="1" />
      <path d="M4 13V4a1 1 0 0 1 1-1h7" />
    </>
  ),
  paste: (
    <>
      <path d="M7 4H5a1 1 0 0 0-1 1v12a1 1 0 0 0 1 1h4" />
      <path d="M13 4h2a1 1 0 0 1 1 1v3" />
      <rect x="7" y="2.5" width="6" height="3" rx="1" />
      <rect x="10" y="10" width="7" height="8" rx="1" />
    </>
  ),
  formatPainter: (
    <>
      <rect x="4" y="3" width="11" height="5" rx="1" />
      <path d="M15 5.5h2v4h-7v2.5M9 12h2v6H9z" />
    </>
  ),
  bold: T('B', null, { fontWeight: 700, fontFamily: 'Arial, sans-serif' }),
  italic: T('I', null, { fontStyle: 'italic' }),
  underline: T('U', <path d="M5 18h10" />),
  strikethrough: T('S', <path d="M4 10.5h12" />),
  subscript: (
    <>
      {T('x', null, { fontSize: 12 })}
      <path d="M15 17.5h3" />
    </>
  ),
  superscript: (
    <>
      {T('x', null, { fontSize: 12 })}
      <path d="M15 4.5h3" />
    </>
  ),
  fontColor: T('A', null, { fontFamily: 'Arial, sans-serif' }),
  highlight: <path d="m6 13 6-9 3 2-6 9zM6 13l-1 3h3M9 15" />,
  clearFormat: (
    <>
      {T('A', null, { fontFamily: 'Arial, sans-serif' })}
      <path d="m12 12 5 5M17 12l-5 5" />
    </>
  ),
  growFont: (
    <>
      {T('A', null, { fontSize: 14, fontFamily: 'Arial, sans-serif' })}
      <path d="m15 6 2-2.5L19 6" />
    </>
  ),
  shrinkFont: (
    <>
      {T('A', null, { fontSize: 11, fontFamily: 'Arial, sans-serif' })}
      <path d="m15 3.5 2 2.5 2-2.5" />
    </>
  ),
  alignLeft: lines([4, 3, 17], [8, 3, 12], [12, 3, 17], [16, 3, 12]),
  alignCenter: lines([4, 3, 17], [8, 6, 14], [12, 3, 17], [16, 6, 14]),
  alignRight: lines([4, 3, 17], [8, 8, 17], [12, 3, 17], [16, 8, 17]),
  justify: lines([4, 3, 17], [8, 3, 17], [12, 3, 17], [16, 3, 17]),
  bulletList: (
    <>
      <circle cx="4" cy="5" r="1" />
      <circle cx="4" cy="10" r="1" />
      <circle cx="4" cy="15" r="1" />
      {lines([5, 8, 17], [10, 8, 17], [15, 8, 17])}
    </>
  ),
  numberList: (
    <>
      <path d="M3 3.5 4 3v4M3 12.5a1 1 0 1 1 1.5 1L3 16h2" />
      {lines([5, 8, 17], [10, 8, 17], [15, 8, 17])}
    </>
  ),
  indent: (
    <>
      {lines([4, 3, 17], [8, 9, 17], [12, 9, 17], [16, 3, 17])}
      <path d="m3 7.5 2.5 2.5L3 12.5" />
    </>
  ),
  outdent: (
    <>
      {lines([4, 3, 17], [8, 9, 17], [12, 9, 17], [16, 3, 17])}
      <path d="M6 7.5 3.5 10 6 12.5" />
    </>
  ),
  lineSpacing: (
    <>
      <path d="m3 6 2-2.5L7 6M3 14l2 2.5L7 14M5 4v12" />
      {lines([5, 10, 17], [10, 10, 17], [15, 10, 17])}
    </>
  ),
  pilcrow: <path d="M9 17V3h6M13 3v14M9 3a3.5 3.5 0 0 0 0 7" />,
  borders: (
    <>
      <rect x="3" y="3" width="14" height="14" />
      <path d="M10 3v14M3 10h14" strokeDasharray="1.5 1.5" />
    </>
  ),
  shading: (
    <>
      <path d="m4 9 6-6 6 6-6 6z" />
      <path d="M16 13c1 1.5 1.5 2.3 1.5 3a1.5 1.5 0 0 1-3 0c0-.7.5-1.5 1.5-3z" />
    </>
  ),
  sort: <path d="M6 3v14M3 14l3 3 3-3M12 5h5M12 10h4M12 15h3" />,
  styles: (
    <>
      <rect x="3" y="3" width="14" height="14" rx="1" />
      {T('Aa', null, { fontSize: 8 })}
    </>
  ),
  find: (
    <>
      <circle cx="8.5" cy="8.5" r="5" />
      <path d="m12.5 12.5 5 5" />
    </>
  ),
  replace: <path d="M4 7h10l-3-3M16 13H6l3 3" />,
  select: <path d="m5 3 10 7-4.5 1L13 16l-2 1-2.5-5L5 15z" />,
  table: (
    <>
      <rect x="3" y="4" width="14" height="12" />
      <path d="M3 8h14M3 12h14M8 4v12M12.5 4v12" />
    </>
  ),
  picture: (
    <>
      <rect x="3" y="4" width="14" height="12" rx="1" />
      <circle cx="7.5" cy="8" r="1.5" />
      <path d="m3 15 5-4 3 2 3-3 3 3" />
    </>
  ),
  shapes: (
    <>
      <circle cx="7" cy="7" r="4" />
      <rect x="9" y="9" width="8" height="8" />
    </>
  ),
  chart: <path d="M3 17h14M5 17v-6M9 17V5M13 17v-9" />,
  link: (
    <>
      <path d="M8.5 11.5a3 3 0 0 0 4.2 0l3-3a3 3 0 0 0-4.2-4.2L10 5.8" />
      <path d="M11.5 8.5a3 3 0 0 0-4.2 0l-3 3a3 3 0 0 0 4.2 4.2l1.5-1.5" />
    </>
  ),
  comment: <path d="M3 4h14v10H9l-4 3v-3H3z" />,
  header: (
    <>
      <rect x="4" y="3" width="12" height="14" />
      <path d="M4 7h12" />
      <path d="M6.5 5h5" strokeWidth="2" />
    </>
  ),
  footer: (
    <>
      <rect x="4" y="3" width="12" height="14" />
      <path d="M4 13h12" />
      <path d="M6.5 15h5" strokeWidth="2" />
    </>
  ),
  pageNumber: (
    <>
      <path d="M5 3h7l3 3v11H5z" />
      {T('#', null, { fontSize: 9, fontFamily: 'Arial, sans-serif' })}
    </>
  ),
  textBox: (
    <>
      <rect x="3" y="4" width="14" height="12" strokeDasharray="2 1.5" />
      <path d="M7 7.5h6M10 7.5v6" />
    </>
  ),
  symbol: T('Ω'),
  equation: T('π'),
  margins: (
    <>
      <rect x="4" y="3" width="12" height="14" />
      <rect x="6.5" y="5.5" width="7" height="9" strokeDasharray="1.5 1.2" />
    </>
  ),
  orientation: (
    <>
      <rect x="3" y="6" width="9" height="11" />
      <path d="M8 3h9v9" strokeDasharray="1.5 1.2" />
    </>
  ),
  pageSize: (
    <>
      <path d="M5 3h7l3 3v11H5z" />
      <path d="M8 13h4M8 10h4" />
    </>
  ),
  columns: (
    <>
      <rect x="3" y="3" width="6" height="14" />
      <rect x="11" y="3" width="6" height="14" />
    </>
  ),
  breaks: <path d="M4 3v5h12V3M4 17v-5h12v5M2 10h3M8 10h4M15 10h3" />,
  spelling: (
    <>
      {T('abc', null, { fontSize: 7.5, fontFamily: 'Arial, sans-serif' })}
      <path d="m7 15 2 2 4-4" />
    </>
  ),
  wordCount: (
    <>
      <rect x="3" y="4" width="14" height="12" rx="1" />
      {T('123', null, { fontSize: 7, fontFamily: 'Arial, sans-serif' })}
    </>
  ),
  trackChanges: (
    <>
      <path d="M4 3h8l3 3v4M4 3v14h6" />
      <path d="m11 17 1-3 5-5 2 2-5 5z" />
    </>
  ),
  accept: <path d="m4 10 4 4 8-8" />,
  reject: <path d="m5 5 10 10M15 5 5 15" />,
  zoom: (
    <>
      <circle cx="8.5" cy="8.5" r="5" />
      <path d="m12.5 12.5 5 5M6.5 8.5h4M8.5 6.5v4" />
    </>
  ),
  ruler: (
    <>
      <rect x="2" y="7" width="16" height="6" />
      <path d="M5 7v2M8 7v3M11 7v2M14 7v3" />
    </>
  ),
  gridlines: <path d="M3 3h14v14H3zM3 7.7h14M3 12.3h14M7.7 3v14M12.3 3v14" />,
  readMode: (
    <>
      <path d="M10 5c-2-1.5-5-1.5-7 0v11c2-1.5 5-1.5 7 0 2-1.5 5-1.5 7 0V5c-2-1.5-5-1.5-7 0z" />
      <path d="M10 5v11" />
    </>
  ),
  printLayout: (
    <>
      <path d="M5 3h10v14H5z" />
      {lines([6, 7, 13], [9, 7, 13], [12, 7, 11])}
    </>
  ),
  webLayout: (
    <>
      <circle cx="10" cy="10" r="7" />
      <path d="M3 10h14M10 3c-3 3.5-3 10.5 0 14M10 3c3 3.5 3 10.5 0 14" />
    </>
  ),
  newWindow: (
    <>
      <rect x="3" y="5" width="11" height="11" />
      <path d="M7 5V3h10v10h-3" />
    </>
  ),
  chevronDown: <path d="m5 8 5 5 5-5" />,
  chevronUp: <path d="m5 12 5-5 5 5" />,
  chevronLeft: <path d="m12 5-5 5 5 5" />,
  chevronRight: <path d="m8 5 5 5-5 5" />,
  pin: <path d="M8 3h4l-.5 5 3 3H5.5l3-3zM10 11v6" />,
  close: <path d="m5 5 10 10M15 5 5 15" />,
  back: <path d="M16 10H4M9 5l-5 5 5 5" />,
  search: (
    <>
      <circle cx="8.5" cy="8.5" r="5" />
      <path d="m12.5 12.5 5 5" />
    </>
  ),
  check: <path d="m4 10 4 4 8-8" />,
  plus: <path d="M10 4v12M4 10h12" />,
  minus: <path d="M4 10h12" />,
  dialogLauncher: <path d="M4 4h5M4 4v5M4 4l9 9M8 13h5v-5" />,
  more: (
    <>
      <circle cx="5" cy="10" r="1" />
      <circle cx="10" cy="10" r="1" />
      <circle cx="15" cy="10" r="1" />
    </>
  ),
  file: <path d="M5 3h7l3 3v11H5zM12 3v3h3" />,
  newDocument: <path d="M5 3h7l3 3v11H5zM12 3v3h3M10 9v6M7 12h6" />,
  folderOpen: <path d="M3 5h5l2 2h6v2M3 5v11h12l3-7H6l-3 7" />,
  print: (
    <>
      <path d="M6 7V3h8v4M6 14H3V7h14v7h-3" />
      <rect x="6" y="11" width="8" height="6" />
    </>
  ),
  export: <path d="M10 13V3M6 7l4-4 4 4M4 12v5h12v-5" />,
  info: (
    <>
      <circle cx="10" cy="10" r="7" />
      <path d="M10 9v5M10 6.5v.5" />
    </>
  ),
  settings: (
    <>
      <circle cx="10" cy="10" r="2.5" />
      <path d="M10 2.5v2.5M10 15v2.5M2.5 10H5M15 10h2.5M4.7 4.7l1.8 1.8M13.5 13.5l1.8 1.8M4.7 15.3l1.8-1.8M13.5 6.5l1.8-1.8" />
    </>
  ),
  home: <path d="M3 9.5 10 3l7 6.5M5 8v9h4v-5h2v5h4V8" />,
  colorPalette: (
    <>
      <path d="M10 3a7 7 0 1 0 0 14c1 0 1.5-.8 1-1.8-.6-1 .1-2.2 1.2-2.2H15a2 2 0 0 0 2-2c0-4.4-3-8-7-8z" />
      <circle cx="6.5" cy="9" r="1" />
      <circle cx="9" cy="6" r="1" />
      <circle cx="13" cy="7" r="1" />
    </>
  ),
  eraser: <path d="m3 13 7-7 6 6-5 5H7zM8 17h9" />,
  sparkle: (
    <path d="M10 3v4M10 13v4M3 10h4M13 10h4M5.5 5.5 8 8M12 12l2.5 2.5M14.5 5.5 12 8M8 12l-2.5 2.5" />
  ),
  window: (
    <>
      <rect x="3" y="4" width="14" height="12" rx="1" />
      <path d="M3 7h14" />
    </>
  ),
} satisfies Record<string, ReactNode>;

export type IconName = keyof typeof GLYPHS;

export const iconNames = Object.keys(GLYPHS) as IconName[];

export interface IconProps {
  name: IconName;
  /** Pixel size; 16 for small controls, 32 for large ribbon buttons. */
  size?: number;
  className?: string;
  /** Accessible label. Icons are decorative (aria-hidden) unless one is given. */
  title?: string;
}

export function Icon({ name, size = 16, className, title }: IconProps) {
  return (
    <svg
      className={className ? `wd-icon ${className}` : 'wd-icon'}
      width={size}
      height={size}
      viewBox="0 0 20 20"
      fill="none"
      stroke="currentColor"
      strokeWidth={size >= 28 ? 1.1 : 1.4}
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden={title ? undefined : true}
      role={title ? 'img' : undefined}
      aria-label={title}
      focusable="false"
    >
      {GLYPHS[name]}
    </svg>
  );
}

/** Either a named built-in icon or any custom node (e.g. a Fluent icon component). */
export type IconSource = IconName | ReactNode;

export function renderIcon(icon: IconSource | undefined, size: number): ReactNode {
  if (icon === undefined || icon === null) return null;
  if (typeof icon === 'string' && icon in GLYPHS)
    return <Icon name={icon as IconName} size={size} />;
  return icon;
}
