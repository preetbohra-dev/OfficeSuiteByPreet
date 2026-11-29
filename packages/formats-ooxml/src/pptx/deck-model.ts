import type { CoreProperties } from '../core-properties';

/*
 * A fuller presentation model than `PptxPresentation`: positioned shapes with geometry,
 * fills, outlines and formatted text, pictures, tables, groups, notes, layouts, the theme
 * and transitions. Read with `readPptxDeck`, written with `writePptxDeck`. All lengths are
 * EMU (914400 per inch, 12700 per point) and rotations are degrees.
 */

/** `srgb` is six hex digits (no `#`); `scheme` is a theme slot such as `accent1` or `tx1`. */
export type PptxColor = { srgb: string } | { scheme: string };

export interface PptxGradientStop {
  /** 0 to 1 along the gradient. */
  pos: number;
  color: PptxColor;
}

export type PptxFill =
  | { type: 'none' }
  | { type: 'solid'; color: PptxColor }
  | {
      type: 'gradient';
      stops: PptxGradientStop[];
      /** Linear gradients: direction in clockwise degrees (0 = left to right). */
      angle?: number;
      /** Radial (`circle`) and other path gradients spread from the centre instead. */
      path?: 'circle' | 'rect' | 'shape';
    };

export interface PptxLine {
  /** Absent = inherit from the shape style; `{ type: 'none' }` = no line. */
  fill?: PptxFill;
  /** Width in EMU. */
  width?: number;
  /** Arrowheads (`triangle`, `arrow`, `stealth`, `oval`, `diamond`). */
  headEnd?: string;
  tailEnd?: string;
  /** Preset dash, e.g. `dash`, `sysDot`. */
  dash?: string;
}

export interface PptxTransform {
  x: number;
  y: number;
  cx: number;
  cy: number;
  /** Clockwise degrees. */
  rot?: number;
  flipH?: boolean;
  flipV?: boolean;
}

export interface PptxRun {
  text: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  /** Points. */
  size?: number;
  /** Latin typeface. `+mj-lt` / `+mn-lt` refer to the theme fonts. */
  font?: string;
  color?: PptxColor;
}

export type PptxBullet = { type: 'none' } | { type: 'char'; char: string } | { type: 'autoNum' };

export interface PptxParagraph {
  runs: PptxRun[];
  align?: 'l' | 'ctr' | 'r' | 'just';
  /** Outline level 0–8. */
  level?: number;
  bullet?: PptxBullet;
}

export interface PptxTextBody {
  paragraphs: PptxParagraph[];
  anchor?: 't' | 'ctr' | 'b';
}

export interface PptxPlaceholderRef {
  /** ST_PlaceholderType; `obj` when unspecified. */
  type: string;
  idx?: number;
}

interface DrawingBase {
  id: number;
  name: string;
  xfrm?: PptxTransform;
}

export interface PptxShapeDrawing extends DrawingBase {
  kind: 'sp';
  placeholder?: PptxPlaceholderRef;
  /** `p:cNvSpPr txBox="1"`. */
  textBox?: boolean;
  /** Preset geometry name (`rect`, `ellipse`, `rightArrow`, …); absent for placeholders. */
  geometry?: string;
  /** Preset adjust values by guide name (`adj`, `adj1`…), raw ST_GeomGuideFormula numbers. */
  adjust?: Record<string, number>;
  fill?: PptxFill;
  line?: PptxLine;
  text?: PptxTextBody;
  /** True for `p:cxnSp` connectors (straight lines and arrows). */
  connector?: boolean;
}

export interface PptxPictureDrawing extends DrawingBase {
  kind: 'pic';
  description?: string;
  image: { data: Uint8Array; contentType: string };
}

export interface PptxTableCell {
  text: PptxTextBody;
  fill?: PptxFill;
}

export interface PptxTableDrawing extends DrawingBase {
  kind: 'table';
  /** Column widths in EMU. */
  columns: number[];
  rows: { height: number; cells: PptxTableCell[] }[];
}

export interface PptxGroupDrawing extends DrawingBase {
  kind: 'group';
  /** Children positioned in slide coordinates (the group's child transform is applied). */
  children: PptxDrawing[];
}

/** A related part carried along with preserved markup, with its own relationships. */
export interface PptxCarriedRelationship {
  id: string;
  type: string;
  /** External target (hyperlinks); otherwise `part` holds the internal target. */
  external?: string;
  part?: {
    name: string;
    contentType: string;
    data: Uint8Array;
    relationships: PptxCarriedRelationship[];
  };
  /** Points back at a part already carried higher up the tree (a layout's master). */
  back?: string;
}

export type PptxCarriedPart = NonNullable<PptxCarriedRelationship['part']>;

/** One layout of a carried design, with what Workdeck needs to draw slides that use it. */
export interface PptxDesignLayout {
  /** Part name in the file it was read from; slides refer to it by `layoutPart`. */
  part: string;
  /** ST_SlideLayoutType. */
  type: string;
  name: string;
  /** The layout's background, else the master's. */
  background?: PptxFill;
  /** Background picture, then master (unless the layout hides it) and layout drawings, without placeholders. */
  drawings: PptxDrawing[];
  placeholders: PptxLayoutPlaceholder[];
}

/**
 * A slide master with its layouts and theme from a template, kept verbatim so its design
 * (backgrounds, logos, text styles) survives a save.
 */
export interface PptxDesign {
  /** The master part, carrying its layouts, theme and images. */
  master: PptxCarriedPart;
  layouts: PptxDesignLayout[];
}

/**
 * Drawing markup this model does not understand (charts, SmartArt, media, ink…), kept
 * verbatim with the parts it references so it survives a save.
 */
export interface PptxUnknownDrawing extends DrawingBase {
  kind: 'unknown';
  /** Serialized element (no XML declaration). */
  xml: string;
  relationships: PptxCarriedRelationship[];
}

export type PptxDrawing =
  PptxShapeDrawing | PptxPictureDrawing | PptxTableDrawing | PptxGroupDrawing | PptxUnknownDrawing;

export type PptxTransitionType = 'fade' | 'push' | 'wipe' | 'split' | 'cut' | 'other';

export interface PptxTransition {
  type: PptxTransitionType;
  /** Milliseconds. */
  duration?: number;
  /** `l`/`r`/`u`/`d` for push and wipe; `horz-in`, `vert-out`… for split. */
  direction?: string;
}

export interface PptxAnimation {
  /** Target shape id (`p:cNvPr/@id`). */
  shapeId: number;
  presetClass: 'entr' | 'exit';
  /** PowerPoint preset id: 1 appear/disappear, 2 fly, 10 fade, 53 zoom. */
  presetId: number;
  trigger: 'onClick' | 'withPrevious' | 'afterPrevious';
  /** Milliseconds. */
  duration?: number;
  /** Fly direction preset subtype (`l`/`r`/`u`/`d`). */
  direction?: string;
}

export interface PptxDeckSlide {
  /** Layout type (ST_SlideLayoutType) of the slide's layout, e.g. `title`, `obj`, `blank`. */
  layoutType?: string;
  /** The `PptxDesignLayout.part` of the slide's layout, when the deck carries a design. */
  layoutPart?: string;
  layoutName?: string;
  hidden?: boolean;
  background?: PptxFill;
  drawings: PptxDrawing[];
  /** Speaker notes, paragraphs joined with `\n`. */
  notes?: string;
  transition?: PptxTransition;
  animations?: PptxAnimation[];
}

export interface PptxThemeColors {
  dk1: string;
  lt1: string;
  dk2: string;
  lt2: string;
  accent1: string;
  accent2: string;
  accent3: string;
  accent4: string;
  accent5: string;
  accent6: string;
  hlink: string;
  folHlink: string;
}

export interface PptxTheme {
  name: string;
  /** Six hex digits per slot. */
  colors: PptxThemeColors;
  majorFont: string;
  minorFont: string;
}

export interface PptxLayoutPlaceholder {
  type: string;
  idx?: number;
  xfrm: PptxTransform;
}

export interface PptxLayoutDefinition {
  /** ST_SlideLayoutType. */
  type: string;
  name: string;
  placeholders: PptxLayoutPlaceholder[];
}

export interface PptxDeck {
  slideSize: { cx: number; cy: number };
  theme: PptxTheme;
  slides: PptxDeckSlide[];
  /**
   * Layouts written into the file; slides pick theirs by `layoutType`. When absent the
   * writer emits a standard set (title, obj, secHead, twoObj, twoTxTwoObj, titleOnly,
   * blank). Ignored by the reader's output, which reports the layouts it found.
   */
  layouts?: PptxLayoutDefinition[];
  /** The file's own master and layouts; when present they are written instead of `layouts`. */
  design?: PptxDesign;
  coreProperties?: CoreProperties;
}

export const THEME_COLOR_SLOTS = [
  'dk1',
  'lt1',
  'dk2',
  'lt2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
  'hlink',
  'folHlink',
] as const satisfies readonly (keyof PptxThemeColors)[];
