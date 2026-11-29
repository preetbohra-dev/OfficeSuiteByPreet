/**
 * Built-in paragraph styles. The same numbers drive the editing surface's CSS, the layout engine
 * and the styles.xml the docx writer emits, so all three agree. Lengths are points.
 */
export interface ParagraphStyleDef {
  id: string;
  /** Display name, as Word shows it. */
  name: string;
  fontFamily?: string;
  fontSize: number;
  bold?: boolean;
  italic?: boolean;
  /** CSS colour. */
  color?: string;
  spaceBefore: number;
  spaceAfter: number;
  /** Multiple of single line spacing. */
  lineSpacing: number;
  indentLeft?: number;
  indentRight?: number;
  align?: 'left' | 'center' | 'right' | 'justify';
  /** Shortcut in @workdeck/core syntax. */
  shortcut?: string;
  /** Used by features (like the table of contents), not offered in the styles gallery. */
  hidden?: boolean;
}

export const DEFAULT_FONT_FAMILY = 'Calibri';

/** Fallbacks for fonts Workdeck does not bundle yet (Carlito is metric-compatible with Calibri). */
export function cssFontFamily(family: string): string {
  const quoted = /[\s,]/.test(family) ? `"${family}"` : family;
  return family === 'Calibri'
    ? `${quoted}, Carlito, "Segoe UI", sans-serif`
    : `${quoted}, ${DEFAULT_FONT_FAMILY}, sans-serif`;
}

/** Table of contents entry styles, one per heading level. */
const TOC_STYLES: ParagraphStyleDef[] = [1, 2, 3].map((level) => ({
  id: `TOC${level}`,
  name: `TOC ${level}`,
  fontSize: 11,
  spaceBefore: 0,
  spaceAfter: 5,
  lineSpacing: 1.08,
  indentLeft: (level - 1) * 11,
  hidden: true,
}));

export const PARAGRAPH_STYLES: ParagraphStyleDef[] = [
  { id: 'Normal', name: 'Normal', fontSize: 11, spaceBefore: 0, spaceAfter: 8, lineSpacing: 1.08 },
  {
    id: 'NoSpacing',
    name: 'No Spacing',
    fontSize: 11,
    spaceBefore: 0,
    spaceAfter: 0,
    lineSpacing: 1,
  },
  {
    id: 'Heading1',
    name: 'Heading 1',
    fontSize: 16,
    bold: true,
    color: '#3730A3',
    spaceBefore: 12,
    spaceAfter: 0,
    lineSpacing: 1.08,
    shortcut: 'Mod+Alt+1',
  },
  {
    id: 'Heading2',
    name: 'Heading 2',
    fontSize: 13,
    bold: true,
    color: '#3730A3',
    spaceBefore: 2,
    spaceAfter: 0,
    lineSpacing: 1.08,
    shortcut: 'Mod+Alt+2',
  },
  {
    id: 'Heading3',
    name: 'Heading 3',
    fontSize: 12,
    bold: true,
    color: '#3730A3',
    spaceBefore: 2,
    spaceAfter: 0,
    lineSpacing: 1.08,
    shortcut: 'Mod+Alt+3',
  },
  { id: 'Title', name: 'Title', fontSize: 28, spaceBefore: 0, spaceAfter: 0, lineSpacing: 1 },
  {
    id: 'Quote',
    name: 'Quote',
    fontSize: 11,
    italic: true,
    color: '#404040',
    spaceBefore: 10,
    spaceAfter: 8,
    lineSpacing: 1.08,
    indentLeft: 43.2,
    indentRight: 43.2,
    align: 'center',
  },
  ...TOC_STYLES,
];

const BY_ID = new Map(PARAGRAPH_STYLES.map((s) => [s.id, s]));

/** The style for an id; unknown ids (from imported files) render as Normal. */
export function paragraphStyle(id: string | null | undefined): ParagraphStyleDef {
  return BY_ID.get(id ?? 'Normal') ?? PARAGRAPH_STYLES[0]!;
}

export function isKnownStyle(id: string): boolean {
  return BY_ID.has(id);
}

/** CSS line-height factor per unit of line spacing (the measurer reports the same line box). */
export const LINE_HEIGHT_FACTOR = 1.2;
