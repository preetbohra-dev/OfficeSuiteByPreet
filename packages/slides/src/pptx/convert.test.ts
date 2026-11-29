import { describe, expect, it } from 'vitest';
import { readPptx } from '@workdeck/formats-ooxml';
import {
  addAnimation,
  addSlide,
  createArrow,
  createAutoShape,
  createImage,
  createPresentation,
  createTable,
  createTextBox,
  groupShapes,
  textFrom,
} from '../model/ops';
import { MediaStore } from '../model/store';
import { THEMES } from '../model/themes';
import type { AutoShape, Presentation, Shape } from '../model/types';
import { exportOdp, exportPptx, importOdp, importPptx } from './convert';

const PNG = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 5, 6, 7]);

function build(media: MediaStore): Presentation {
  const p = createPresentation({ theme: THEMES[3] });
  p.title = 'Quarterly';
  const title = p.slides[0]!;
  (title.shapes[0] as AutoShape).text = {
    paragraphs: [
      {
        runs: [
          { text: 'Big ', bold: true, size: 60, color: 'accent1' },
          {
            text: 'news',
            italic: true,
            underline: true,
            strike: true,
            font: 'Georgia',
            color: '#123456',
          },
        ],
        align: 'center',
      },
    ],
  };
  title.notes = 'Say hello\nThen continue';
  title.transition = { type: 'fade', duration: 600 };

  const content = addSlide(p, 'titleContent');
  (content.shapes[0] as AutoShape).text = textFrom('Agenda');
  (content.shapes[1] as AutoShape).text = {
    paragraphs: [
      { runs: [{ text: 'One' }] },
      { runs: [{ text: 'Two' }], level: 1 },
      { runs: [{ text: 'Plain' }], bullet: 'none' },
      { runs: [{ text: 'Numbered' }], bullet: 'number' },
    ],
    anchor: 'middle',
  };
  content.background = '#F5F5DC';
  content.hidden = true;
  content.transition = { type: 'push', duration: 900, direction: 'l' };

  const shapes = addSlide(p, 'blank');
  const rect = createAutoShape('roundRect', { x: 20, y: 30, w: 200, h: 100 });
  rect.rotation = 15;
  rect.flipV = true;
  rect.outline = { color: '#FF0000', width: 2.5 };
  rect.text = textFrom('Inside');
  const star = createAutoShape('star5', { x: 300, y: 30, w: 80, h: 80 });
  star.fill = { type: 'solid', color: 'accent3' };
  const arrow = createArrow({ x: 10, y: 400, w: 300, h: 0 });
  const text = createTextBox({ x: 500, y: 300, w: 200, h: 40 }, 'Note');
  const picture = createImage(
    media.add(PNG, 'image/png'),
    { x: 600, y: 50, w: 120, h: 90 },
    'Logo',
  );
  const table = createTable(2, 3, { x: 100, y: 200, w: 300, h: 60 });
  table.rows[0]!.cells[1]!.text = textFrom('Head');
  table.rows[1]!.cells[2]!.fill = { type: 'solid', color: '#ABCDEF' };
  const left = createAutoShape('ellipse', { x: 700, y: 400, w: 50, h: 50 });
  const right = createAutoShape('triangle', { x: 800, y: 400, w: 50, h: 50 });
  shapes.shapes.push(rect, star, arrow, text, picture, table, left, right);
  groupShapes(shapes, [left.id, right.id]);
  addAnimation(shapes, rect.id, {
    kind: 'entrance',
    effect: 'fly',
    trigger: 'onClick',
    duration: 500,
    direction: 'l',
  });
  addAnimation(shapes, star.id, {
    kind: 'entrance',
    effect: 'zoom',
    trigger: 'withPrevious',
    duration: 700,
  });
  addAnimation(shapes, picture.id, {
    kind: 'exit',
    effect: 'fade',
    trigger: 'afterPrevious',
    duration: 300,
  });
  addAnimation(shapes, text.id, {
    kind: 'entrance',
    effect: 'appear',
    trigger: 'onClick',
    duration: 500,
  });
  shapes.transition = { type: 'split', duration: 1200, direction: 'vert-in' };
  return p;
}

/** Replaces generated ids with stable positional ones so two decks can be compared. */
function normalise(p: Presentation): unknown {
  const copy = structuredClone(p);
  for (const slide of copy.slides) {
    const map = new Map<string, string>();
    let n = 0;
    const visit = (s: Shape) => {
      const id = `s${n++}`;
      map.set(s.id, id);
      s.id = id;
      if (s.type === 'image') s.mediaId = 'media';
      if (s.type === 'group') s.children.forEach(visit);
    };
    slide.shapes.forEach(visit);
    slide.id = 'slide';
    slide.animations.forEach((a, i) => {
      a.id = `a${i}`;
      a.shapeId = map.get(a.shapeId) ?? a.shapeId;
    });
  }
  return copy;
}

describe('pptx round trip', () => {
  it('write → read gives the same model', () => {
    const media = new MediaStore();
    const original = build(media);
    const bytes = exportPptx(original, media);
    const media2 = new MediaStore();
    const back = importPptx(bytes, media2);
    expect(normalise(back)).toEqual(normalise(original));
    const picture = back.slides[2]!.shapes.find((s) => s.type === 'image')!;
    expect(picture.type === 'image' && media2.get(picture.mediaId)?.data).toEqual(PNG);
    expect(back.theme.id).toBe(THEMES[3]!.id);
  });

  it('keeps slides, text, shapes and pictures through .odp', () => {
    const media = new MediaStore();
    const original = build(media);
    const media2 = new MediaStore();
    const back = importOdp(exportOdp(original, media), media2);
    expect(back.slides.map((s) => s.layout)).toEqual(original.slides.map((s) => s.layout));
    const text = (p: Presentation) =>
      p.slides.map((s) =>
        s.shapes.flatMap((sh) =>
          sh.type === 'shape'
            ? (sh.text?.paragraphs ?? []).map((x) => x.runs.map((r) => r.text).join(''))
            : [],
        ),
      );
    expect(text(back)).toEqual(text(original));
    const picture = back.slides[2]!.shapes.find((s) => s.type === 'image')!;
    expect(picture.type === 'image' && media2.get(picture.mediaId)?.data).toEqual(PNG);
    expect(back.slides.map((s) => s.notes)).toEqual(original.slides.map((s) => s.notes));
  });

  it('is readable by the plain text reader', () => {
    const media = new MediaStore();
    const bytes = exportPptx(build(media), media);
    const pres = readPptx(bytes);
    expect(pres.slides).toHaveLength(3);
    expect(pres.slides[1]!.hidden).toBe(true);
    expect(pres.slides[0]!.shapes[0]!.text).toBe('Big news');
  });

  it('round-trips a 4:3 deck and a custom theme', () => {
    const media = new MediaStore();
    const p = createPresentation({ size: { width: 720, height: 540 } });
    p.theme = { ...structuredClone(THEMES[0]!), id: 'file-mine', name: 'Mine' };
    p.theme.colors.accent1 = '#010203';
    const back = importPptx(exportPptx(p, media), new MediaStore());
    expect(back.size).toEqual({ width: 720, height: 540 });
    expect(back.theme).toEqual(p.theme);
  });
});
