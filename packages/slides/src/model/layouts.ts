import type {
  AutoShape,
  DesignLayout,
  LayoutId,
  LayoutPlaceholder,
  Presentation,
  Slide,
  ParagraphAlign,
  PlaceholderRole,
  SlideSize,
  VerticalAnchor,
} from './types';

export type PlaceholderSpec = LayoutPlaceholder;

/** The design layout a slide is drawn on, if the presentation has a design. */
export function designLayout(
  deck: Presentation,
  slide: Pick<Slide, 'design'>,
): DesignLayout | undefined {
  return slide.design ? deck.design?.layouts.find((l) => l.id === slide.design) : undefined;
}

/** The design's first layout standing in for a built-in one. */
export function designLayoutFor(deck: Presentation, layout: LayoutId): DesignLayout | undefined {
  return deck.design?.layouts.find((l) => l.layout === layout);
}

/** Placeholder boxes for a slide: its design layout's, else the built-in layout's. */
export function placeholdersFor(
  deck: Presentation,
  slide: Pick<Slide, 'layout' | 'design'>,
): PlaceholderSpec[] {
  return designLayout(deck, slide)?.placeholders ?? layoutPlaceholders(slide.layout, deck.size);
}

export interface LayoutInfo {
  id: LayoutId;
  name: string;
  /** ST_SlideLayoutType written to and read from .pptx. */
  pptxType: string;
}

export const LAYOUTS: LayoutInfo[] = [
  { id: 'title', name: 'Title Slide', pptxType: 'title' },
  { id: 'titleContent', name: 'Title and Content', pptxType: 'obj' },
  { id: 'section', name: 'Section Header', pptxType: 'secHead' },
  { id: 'twoContent', name: 'Two Content', pptxType: 'twoObj' },
  { id: 'comparison', name: 'Comparison', pptxType: 'twoTxTwoObj' },
  { id: 'titleOnly', name: 'Title Only', pptxType: 'titleOnly' },
  { id: 'blank', name: 'Blank', pptxType: 'blank' },
];

export function layoutInfo(id: LayoutId): LayoutInfo {
  return LAYOUTS.find((l) => l.id === id) ?? LAYOUTS[1]!;
}

/** Maps a file's layout type to the closest built-in layout. */
export function layoutFromPptxType(type: string | undefined): LayoutId {
  switch (type) {
    case 'title':
      return 'title';
    case 'secHead':
      return 'section';
    case 'twoObj':
    case 'twoColTx':
      return 'twoContent';
    case 'twoTxTwoObj':
      return 'comparison';
    case 'titleOnly':
      return 'titleOnly';
    case 'blank':
      return 'blank';
    default:
      return 'titleContent';
  }
}

const TITLE_PROMPT = 'Click to add title';
const TEXT_PROMPT = 'Click to add text';

/** Placeholder boxes of a layout for the given slide size. */
export function layoutPlaceholders(layout: LayoutId, size: SlideSize): PlaceholderSpec[] {
  const { width: W, height: H } = size;
  const m = W * 0.0667;
  const w = W - 2 * m;
  const r = (n: number) => Math.round(n * 100) / 100;
  const box = (x: number, y: number, bw: number, bh: number) => ({
    x: r(x),
    y: r(y),
    w: r(bw),
    h: r(bh),
  });
  const title = (): PlaceholderSpec => ({
    role: 'title',
    name: 'Title',
    prompt: TITLE_PROMPT,
    ...box(m, H * 0.06, w, H * 0.18),
  });
  const bodyY = H * 0.27;
  const bodyH = H * 0.66;
  const half = (w - m * 0.5) / 2;
  const right = m + half + m * 0.5;
  switch (layout) {
    case 'title':
      return [
        {
          role: 'ctrTitle',
          name: 'Title',
          prompt: TITLE_PROMPT,
          ...box(m * 1.5, H * 0.24, W - 3 * m, H * 0.3),
        },
        {
          role: 'subTitle',
          idx: 1,
          name: 'Subtitle',
          prompt: 'Click to add subtitle',
          ...box(m * 1.5, H * 0.56, W - 3 * m, H * 0.18),
        },
      ];
    case 'titleContent':
      return [
        title(),
        { role: 'obj', idx: 1, name: 'Content', prompt: TEXT_PROMPT, ...box(m, bodyY, w, bodyH) },
      ];
    case 'section':
      return [
        { role: 'title', name: 'Title', prompt: TITLE_PROMPT, ...box(m, H * 0.3, w, H * 0.3) },
        {
          role: 'body',
          idx: 1,
          name: 'Text',
          prompt: TEXT_PROMPT,
          ...box(m, H * 0.62, w, H * 0.14),
        },
      ];
    case 'twoContent':
      return [
        title(),
        {
          role: 'obj',
          idx: 1,
          name: 'Content Left',
          prompt: TEXT_PROMPT,
          ...box(m, bodyY, half, bodyH),
        },
        {
          role: 'obj',
          idx: 2,
          name: 'Content Right',
          prompt: TEXT_PROMPT,
          ...box(right, bodyY, half, bodyH),
        },
      ];
    case 'comparison':
      return [
        title(),
        {
          role: 'body',
          idx: 1,
          name: 'Heading Left',
          prompt: TEXT_PROMPT,
          ...box(m, bodyY, half, H * 0.1),
        },
        {
          role: 'obj',
          idx: 2,
          name: 'Content Left',
          prompt: TEXT_PROMPT,
          ...box(m, bodyY + H * 0.12, half, bodyH - H * 0.12),
        },
        {
          role: 'body',
          idx: 3,
          name: 'Heading Right',
          prompt: TEXT_PROMPT,
          ...box(right, bodyY, half, H * 0.1),
        },
        {
          role: 'obj',
          idx: 4,
          name: 'Content Right',
          prompt: TEXT_PROMPT,
          ...box(right, bodyY + H * 0.12, half, bodyH - H * 0.12),
        },
      ];
    case 'titleOnly':
      return [title()];
    case 'blank':
      return [];
  }
}

export interface TextDefaults {
  size: number;
  align: ParagraphAlign;
  anchor: VerticalAnchor;
  bullet: boolean;
  /** Theme colour slot or hex. */
  color: string;
  /** `major` = heading font. */
  font: 'major' | 'minor';
  bold?: boolean;
}

const BODY_SIZES = [28, 24, 20, 18, 18, 18, 18, 18, 18];

/** Default formatting a shape's text inherits (placeholder role, text box, or shape). */
export function textDefaults(shape: AutoShape | null, layout?: LayoutId, level = 0): TextDefaults {
  const role: PlaceholderRole | undefined = shape?.placeholder?.role;
  switch (role) {
    case 'ctrTitle':
      return {
        size: 54,
        align: 'center',
        anchor: 'bottom',
        bullet: false,
        color: 'tx1',
        font: 'major',
      };
    case 'subTitle':
      return {
        size: 24,
        align: 'center',
        anchor: 'top',
        bullet: false,
        color: 'tx2',
        font: 'minor',
      };
    case 'title':
      return {
        size: layout === 'section' ? 48 : 40,
        align: 'left',
        anchor: layout === 'section' ? 'bottom' : 'middle',
        bullet: false,
        color: 'tx1',
        font: 'major',
      };
    case 'body':
    case 'obj': {
      const heading = layout === 'comparison' && (shape?.placeholder?.idx ?? 0) % 2 === 1;
      if (layout === 'section' || heading) {
        return {
          size: heading ? 24 : 20,
          align: 'left',
          anchor: heading ? 'bottom' : 'top',
          bullet: false,
          color: heading ? 'tx1' : 'tx2',
          font: 'minor',
          bold: heading,
        };
      }
      return {
        size: BODY_SIZES[level] ?? 18,
        align: 'left',
        anchor: 'top',
        bullet: true,
        color: 'tx1',
        font: 'minor',
      };
    }
    default:
      if (!shape || shape.textBox) {
        return {
          size: 18,
          align: 'left',
          anchor: 'top',
          bullet: false,
          color: 'tx1',
          font: 'minor',
        };
      }
      return {
        size: 18,
        align: 'center',
        anchor: 'middle',
        bullet: false,
        color: shape.fill.type === 'solid' ? 'lt1' : 'tx1',
        font: 'minor',
      };
  }
}
