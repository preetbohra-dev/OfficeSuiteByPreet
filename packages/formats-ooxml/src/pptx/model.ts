import type { CoreProperties } from '../core-properties';

export interface PptxPlaceholder {
  /** ST_PlaceholderType, e.g. `title`, `ctrTitle`, `body`, `subTitle`; `obj` when unspecified. */
  type: string;
  idx?: number;
}

export interface PptxShape {
  id?: number;
  name: string;
  placeholder?: PptxPlaceholder;
  /** Text of each paragraph; line breaks inside a paragraph are `\n`. */
  paragraphs: string[];
  /** Paragraphs joined with `\n`. */
  text: string;
}

export interface PptxSlide {
  /** Absolute part name of the slide. */
  partName: string;
  hidden: boolean;
  /** Text-bearing shapes in drawing order (groups are flattened). */
  shapes: PptxShape[];
}

export interface PptxPresentation {
  /** Slides in presentation order. */
  slides: PptxSlide[];
  /** Slide size in EMU. */
  slideSize?: { cx: number; cy: number };
  coreProperties: CoreProperties;
}
