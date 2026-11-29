/*
 * The Slides document model. Lengths are points (1/72 in): a 16:9 slide is 960 × 540.
 * Rotations are clockwise degrees. Colours are `#RRGGBB` or a theme slot name
 * (`accent1`, `tx1`, `bg1`, …) resolved against the presentation theme.
 *
 * The model is plain JSON-safe data so whole-document snapshots are cheap to clone for
 * undo. Image bytes live outside it in a media store, referenced by id.
 */

export type ColorValue = string;

export type ThemeColorSlot =
  | 'dk1'
  | 'lt1'
  | 'dk2'
  | 'lt2'
  | 'accent1'
  | 'accent2'
  | 'accent3'
  | 'accent4'
  | 'accent5'
  | 'accent6'
  | 'hlink'
  | 'folHlink';

export interface Theme {
  id: string;
  name: string;
  colors: Record<ThemeColorSlot, string>;
  /** Heading font. */
  majorFont: string;
  /** Body font. */
  minorFont: string;
}

export interface TextRun {
  text: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  /** Points. Absent = the placeholder's default size. */
  size?: number;
  font?: string;
  color?: ColorValue;
}

export type ParagraphAlign = 'left' | 'center' | 'right' | 'justify';

/** `undefined` inherits from the placeholder role (body text is bulleted). */
export type BulletStyle = 'none' | 'bullet' | 'number';

export interface Paragraph {
  runs: TextRun[];
  align?: ParagraphAlign;
  bullet?: BulletStyle;
  /** Indent level 0–8. */
  level?: number;
}

export type VerticalAnchor = 'top' | 'middle' | 'bottom';

export interface TextBody {
  paragraphs: Paragraph[];
  anchor?: VerticalAnchor;
}

export interface GradientFill {
  type: 'gradient';
  /** Colour stops, `position` 0 to 1. */
  stops: { position: number; color: ColorValue }[];
  /** Clockwise degrees; 0 runs left to right, 90 top to bottom. */
  angle: number;
  /** Spreads from the centre instead of along `angle`. */
  radial?: boolean;
}

export type Fill = { type: 'none' } | { type: 'solid'; color: ColorValue } | GradientFill;

export interface Outline {
  /** `null` = no outline. */
  color: ColorValue | null;
  width: number;
  headEnd?: 'triangle';
  tailEnd?: 'triangle';
  dash?: string;
}

export type PlaceholderRole = 'title' | 'ctrTitle' | 'subTitle' | 'body' | 'obj';

export interface PlaceholderRef {
  role: PlaceholderRole;
  idx?: number;
}

export type Geometry =
  | 'rect'
  | 'roundRect'
  | 'ellipse'
  | 'triangle'
  | 'line'
  | 'rightArrow'
  | 'star5'
  | 'wedgeRectCallout';

export interface ShapeBase {
  id: string;
  name: string;
  x: number;
  y: number;
  w: number;
  h: number;
  rotation: number;
  flipH?: boolean;
  flipV?: boolean;
}

export interface AutoShape extends ShapeBase {
  type: 'shape';
  /** One of `Geometry`, or a preset name read from a file and kept as-is. */
  geometry: Geometry | (string & {});
  adjust?: Record<string, number>;
  fill: Fill;
  outline: Outline;
  text?: TextBody;
  placeholder?: PlaceholderRef;
  /** A text box (no fill/outline by default, grows with its text in PowerPoint). */
  textBox?: boolean;
}

export interface ImageShape extends ShapeBase {
  type: 'image';
  mediaId: string;
  description?: string;
}

export interface TableCell {
  text: TextBody;
  fill?: Fill;
}

export interface TableShape extends ShapeBase {
  type: 'table';
  /** Column widths, summing to `w`. */
  columns: number[];
  rows: { height: number; cells: TableCell[] }[];
}

/** Children are positioned in slide coordinates; the group box is their bounds. */
export interface GroupShape extends ShapeBase {
  type: 'group';
  children: Shape[];
}

/** File content Workdeck cannot edit (charts, SmartArt…), kept verbatim for saving. */
export interface PreservedShape extends ShapeBase {
  type: 'preserved';
  /** Id in the media store of the preserved markup and its parts. */
  payloadId: string;
  label: string;
}

export type Shape = AutoShape | ImageShape | TableShape | GroupShape | PreservedShape;

export type TransitionType = 'none' | 'fade' | 'push' | 'wipe' | 'split';
/** Direction of movement: `u` moves up (enters from the bottom), `l` moves left, … */
export type Direction = 'l' | 'r' | 'u' | 'd';
export type SplitDirection = 'horz-out' | 'horz-in' | 'vert-out' | 'vert-in';

export interface Transition {
  type: TransitionType;
  /** Milliseconds. */
  duration: number;
  /** Push/Wipe: a `Direction`; Split: a `SplitDirection`. */
  direction?: Direction | SplitDirection;
}

export type AnimationEffect = 'appear' | 'fade' | 'fly' | 'zoom';
export type AnimationTrigger = 'onClick' | 'withPrevious' | 'afterPrevious';

export interface Animation {
  id: string;
  shapeId: string;
  kind: 'entrance' | 'exit';
  effect: AnimationEffect;
  trigger: AnimationTrigger;
  /** Milliseconds. */
  duration: number;
  /** Fly In/Out: the side it enters from or leaves to (`u` = top, `d` = bottom). */
  direction?: Direction;
}

export type LayoutId =
  'title' | 'titleContent' | 'section' | 'twoContent' | 'comparison' | 'titleOnly' | 'blank';

export interface Slide {
  id: string;
  layout: LayoutId;
  shapes: Shape[];
  notes: string;
  /** Background colour or gradient; absent = the layout's, else the theme background (`bg1`). */
  background?: ColorValue | GradientFill;
  /** Id of the `DesignLayout` the slide uses, when the presentation has a design. */
  design?: string;
  hidden?: boolean;
  transition?: Transition;
  animations: Animation[];
}

export interface SlideSize {
  width: number;
  height: number;
}

/** A placeholder box of a layout. */
export interface LayoutPlaceholder extends PlaceholderRef {
  x: number;
  y: number;
  w: number;
  h: number;
  prompt: string;
  name: string;
}

/** A layout of a template's design: what is drawn behind slides using it, and where text goes. */
export interface DesignLayout {
  id: string;
  name: string;
  /** The closest built-in layout, used to pick this one for New Slide and Layout. */
  layout: LayoutId;
  background?: Fill;
  /** Logos, bars and pictures from the master and layout; not selectable on slides. */
  shapes: Shape[];
  placeholders: LayoutPlaceholder[];
}

/** A template's slide master and layouts, read from a file and saved back as they were. */
export interface Design {
  /** Media store payload holding the file's master parts. */
  payloadId: string;
  layouts: DesignLayout[];
}

export interface Presentation {
  size: SlideSize;
  theme: Theme;
  slides: Slide[];
  title?: string;
  design?: Design;
}

export const SLIDE_16_9: SlideSize = { width: 960, height: 540 };
export const SLIDE_4_3: SlideSize = { width: 720, height: 540 };
