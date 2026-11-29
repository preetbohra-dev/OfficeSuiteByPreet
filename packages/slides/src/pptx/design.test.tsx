import { OpcPackage, REL } from '@workdeck/formats-ooxml';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it } from 'vitest';
import {
  addSlide,
  createAutoShape,
  createPresentation,
  dropDesign,
  setLayout,
  setSlideSize,
} from '../model/ops';
import { MediaStore } from '../model/store';
import { THEMES } from '../model/themes';
import { SLIDE_4_3, type AutoShape, type GradientFill } from '../model/types';
import { paint, SlideView } from '../render/SlideView';
import { exportPptx, importPptx } from './convert';

const MASTER = '/ppt/slideMasters/slideMaster1.xml';

/** A template: the master gets a red brand bar and a gradient background. */
function template(): Uint8Array {
  const pkg = OpcPackage.open(exportPptx(createPresentation(), new MediaStore()));
  const xml = new TextDecoder().decode(pkg.readPart(MASTER));
  const bar =
    '<p:sp><p:nvSpPr><p:cNvPr id="90" name="Brand bar"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="12192000" cy="254000"/></a:xfrm>' +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="AA0000"/></a:solidFill></p:spPr></p:sp>';
  const bg =
    '<p:bg><p:bgPr><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FFFFFF"/></a:gs>' +
    '<a:gs pos="100000"><a:srgbClr val="D0E0F0"/></a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill><a:effectLst/></p:bgPr></p:bg>';
  pkg.writePart(
    MASTER,
    xml
      .replace(/<p:bg>.*?<\/p:bg>/, '')
      .replace(/<p:cSld[^>]*>/, (m) => m + bg)
      .replace('</p:spTree>', bar + '</p:spTree>'),
  );
  return pkg.save();
}

describe('template designs', () => {
  it('shows the template background and brand bar behind every slide', () => {
    const media = new MediaStore();
    const deck = importPptx(template(), media);
    expect(deck.design!.layouts).toHaveLength(7);
    const slide = deck.slides[0]!;
    expect(slide.design).toBe('/ppt/slideLayouts/slideLayout1.xml');
    const first = deck.design!.layouts[0]!;
    expect(first.shapes.map((s) => s.name)).toEqual(['Brand bar']);
    expect(first.background).toMatchObject({ type: 'gradient', angle: 90 });
    expect(first.placeholders.map((p) => p.name)).toEqual(['Title', 'Subtitle']);
    const html = renderToStaticMarkup(<SlideView slide={slide} deck={deck} media={media} />);
    expect(html).toContain('class="wd-sl-design"');
    expect(html).toContain('<linearGradient');
    expect(html).toContain('fill="#AA0000"');
  });

  it('gives new slides and layout changes the template layout and its placeholder boxes', () => {
    const deck = importPptx(template(), new MediaStore());
    const content = deck.design!.layouts.find((l) => l.layout === 'titleContent')!;
    const slide = addSlide(deck, 'titleContent');
    expect(slide.design).toBe(content.id);
    expect(slide.shapes.map((s) => [s.name, s.x, s.y])).toEqual(
      content.placeholders.map((p) => [p.name, p.x, p.y]),
    );
    setLayout(deck, slide.id, 'blank');
    expect(slide.design).toBe(deck.design!.layouts.find((l) => l.layout === 'blank')!.id);
    expect(slide.shapes).toHaveLength(0);
  });

  it('saves the template master back unchanged', () => {
    const original = OpcPackage.open(template());
    const media = new MediaStore();
    const deck = importPptx(template(), media);
    addSlide(deck, 'section');
    const pkg = OpcPackage.open(exportPptx(deck, media));
    expect(pkg.readPart(MASTER)).toEqual(original.readPart(MASTER));
    expect(pkg.findRelatedPart('/ppt/slides/slide2.xml', REL.slideLayout)).toBe(
      deck.design!.layouts.find((l) => l.layout === 'section')!.id,
    );
    const again = importPptx(pkg.save(), new MediaStore());
    expect(again.slides.map((s) => s.layout)).toEqual(['title', 'section']);
    expect(again.design!.layouts[0]!.shapes.map((s) => s.name)).toEqual(['Brand bar']);
  });

  it('drops the design for a new theme or slide size, and without its saved parts', () => {
    const media = new MediaStore();
    const deck = importPptx(template(), media);
    const copy = structuredClone(deck);
    dropDesign(copy);
    expect(copy.design).toBeUndefined();
    expect(copy.slides.every((s) => s.design === undefined)).toBe(true);
    setSlideSize(deck, SLIDE_4_3);
    expect(deck.design).toBeUndefined();

    // A design whose parts are missing from the media store saves with the standard layouts.
    const orphan = importPptx(template(), new MediaStore());
    const bytes = exportPptx(orphan, new MediaStore());
    const pkg = OpcPackage.open(bytes);
    expect(new TextDecoder().decode(pkg.readPart(MASTER))).not.toContain('Brand bar');
    expect(importPptx(bytes, new MediaStore()).design).toBeUndefined();
  });

  it('does not invent a design for plain files', () => {
    expect(
      importPptx(exportPptx(createPresentation(), new MediaStore()), new MediaStore()).design,
    ).toBeUndefined();
  });
});

describe('gradients', () => {
  const gradient: GradientFill = {
    type: 'gradient',
    angle: 0,
    stops: [
      { position: 0, color: '#FFFFFF' },
      { position: 1, color: 'accent1' },
    ],
  };

  it('saves and reopens gradient shape fills and slide backgrounds', () => {
    const media = new MediaStore();
    const deck = createPresentation({ theme: THEMES[0] });
    const shape = createAutoShape('rect', { x: 10, y: 10, w: 100, h: 50 });
    shape.fill = gradient;
    deck.slides[0]!.shapes.push(shape);
    deck.slides[0]!.background = { ...gradient, radial: true };
    const back = importPptx(exportPptx(deck, media), new MediaStore());
    const s = back.slides[0]!.shapes.find((x) => x.name === shape.name) as AutoShape;
    expect(s.fill).toEqual(gradient);
    expect(back.slides[0]!.background).toEqual({ ...gradient, radial: true });
  });

  it('paints linear gradients along their angle and radial ones from the centre', () => {
    const theme = THEMES[0]!;
    const down = paint(theme, { ...gradient, angle: 90 }, 'g1');
    expect(down.value).toBe('url(#g1)');
    const html = renderToStaticMarkup(<svg>{down.def}</svg>);
    expect(html).toContain('x1="0.5" y1="0" x2="0.5" y2="1"');
    expect(html).toContain(`stop-color="${theme.colors.accent1}"`);
    expect(
      renderToStaticMarkup(<svg>{paint(theme, { ...gradient, radial: true }, 'g2').def}</svg>),
    ).toContain('<radialGradient id="g2"');
    expect(paint(theme, { type: 'none' }, 'x')).toEqual({ value: 'none' });
    expect(paint(theme, 'accent1', 'x').def).toBeUndefined();
  });
});
