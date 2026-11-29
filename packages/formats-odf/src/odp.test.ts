import { writeZip, type PptxDeck, type PptxShapeDrawing } from '@workdeck/formats-ooxml';
import { describe, expect, it } from 'vitest';
import { ODP_THEME, readOdp, writeOdp } from './odp';
import { MIMETYPES, ODF_XMLNS } from './package';

const PNG = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 7, 7]);
const enc = (s: string) => new TextEncoder().encode(s);
const PT = 12700;

function deck(): PptxDeck {
  return {
    slideSize: { cx: 960 * PT, cy: 540 * PT },
    theme: ODP_THEME,
    coreProperties: { title: 'Pitch' },
    slides: [
      {
        layoutType: 'title',
        background: { type: 'solid', color: { srgb: '102030' } },
        notes: 'Say hello\nThen smile',
        drawings: [
          {
            kind: 'sp',
            id: 2,
            name: 'Title 1',
            placeholder: { type: 'title' },
            xfrm: { x: 72 * PT, y: 100 * PT, cx: 800 * PT, cy: 100 * PT },
            text: {
              anchor: 'b',
              paragraphs: [
                {
                  align: 'ctr',
                  runs: [
                    { text: 'Big ', bold: true, size: 44, color: { srgb: 'FF0000' } },
                    { text: 'idea', italic: true, font: 'Georgia' },
                  ],
                },
              ],
            },
          },
          {
            kind: 'sp',
            id: 3,
            name: 'Subtitle 2',
            placeholder: { type: 'subTitle' },
            xfrm: { x: 72 * PT, y: 220 * PT, cx: 800 * PT, cy: 60 * PT },
            text: { paragraphs: [{ runs: [{ text: 'by us' }] }] },
          },
        ],
      },
      {
        layoutType: 'blank',
        hidden: true,
        background: {
          type: 'gradient',
          angle: 90,
          stops: [
            { pos: 0, color: { srgb: 'FFFFFF' } },
            { pos: 1, color: { srgb: '000080' } },
          ],
        },
        drawings: [
          {
            kind: 'sp',
            id: 2,
            name: 'Box',
            geometry: 'roundRect',
            xfrm: { x: 100 * PT, y: 100 * PT, cx: 200 * PT, cy: 100 * PT, rot: 30 },
            fill: { type: 'solid', color: { scheme: 'accent2' } },
            line: {
              fill: { type: 'solid', color: { srgb: '00FF00' } },
              width: 2 * PT,
              dash: 'dash',
            },
            text: {
              anchor: 'ctr',
              paragraphs: [
                { runs: [{ text: 'one' }], bullet: { type: 'char', char: '•' } },
                { runs: [{ text: 'one.a' }], bullet: { type: 'char', char: '•' }, level: 1 },
                { runs: [{ text: 'step' }], bullet: { type: 'autoNum' } },
              ],
            },
          },
          {
            kind: 'sp',
            id: 3,
            name: 'Arrow',
            geometry: 'line',
            connector: true,
            xfrm: { x: 400 * PT, y: 50 * PT, cx: 100 * PT, cy: 80 * PT, flipH: true },
            line: { fill: { type: 'solid', color: { srgb: '000000' } }, width: PT },
          },
          {
            kind: 'pic',
            id: 4,
            name: 'Logo',
            xfrm: { x: 0, y: 0, cx: 50 * PT, cy: 50 * PT },
            image: { data: PNG, contentType: 'image/png' },
          },
          {
            kind: 'table',
            id: 5,
            name: 'Grid',
            xfrm: { x: 500 * PT, y: 300 * PT, cx: 200 * PT, cy: 60 * PT },
            columns: [100 * PT, 100 * PT],
            rows: [
              {
                height: 30 * PT,
                cells: [
                  {
                    text: { paragraphs: [{ runs: [{ text: 'a' }] }] },
                    fill: { type: 'solid', color: { srgb: 'EEEEEE' } },
                  },
                  { text: { paragraphs: [{ runs: [{ text: 'b' }] }] } },
                ],
              },
            ],
          },
          {
            kind: 'group',
            id: 6,
            name: 'Group',
            children: [
              {
                kind: 'sp',
                id: 7,
                name: 'Dot',
                geometry: 'ellipse',
                xfrm: { x: 10 * PT, y: 400 * PT, cx: 20 * PT, cy: 20 * PT },
                fill: {
                  type: 'gradient',
                  path: 'circle',
                  stops: [
                    { pos: 0, color: { srgb: 'FFFF00' } },
                    { pos: 1, color: { srgb: 'FF8800' } },
                  ],
                },
              },
            ],
          },
        ],
      },
    ],
  };
}

const near = (a: number | undefined, b: number) => Math.abs((a ?? NaN) - b) < 0.02 * PT;

describe('writeOdp / readOdp', () => {
  it('round-trips slides, placeholders, text, shapes, pictures, tables, groups and notes', () => {
    const back = readOdp(writeOdp(deck()));
    expect(back.slideSize).toEqual({ cx: 960 * PT, cy: 540 * PT });
    expect(back.coreProperties?.title).toBe('Pitch');
    const [one, two] = back.slides as [PptxDeck['slides'][0], PptxDeck['slides'][0]];
    expect(one.layoutType).toBe('title');
    expect(one.notes).toBe('Say hello\nThen smile');
    expect(one.background).toEqual({ type: 'solid', color: { srgb: '102030' } });
    const title = one.drawings[0] as PptxShapeDrawing;
    expect(title.placeholder).toEqual({ type: 'title' });
    expect(title.xfrm).toEqual({ x: 72 * PT, y: 100 * PT, cx: 800 * PT, cy: 100 * PT });
    expect(title.text).toEqual({
      anchor: 'b',
      paragraphs: [
        {
          align: 'ctr',
          runs: [
            { text: 'Big ', bold: true, size: 44, color: { srgb: 'FF0000' } },
            { text: 'idea', italic: true, font: 'Georgia' },
          ],
        },
      ],
    });
    expect((one.drawings[1] as PptxShapeDrawing).placeholder).toEqual({ type: 'subTitle' });

    expect(two.hidden).toBe(true);
    expect(two.background).toEqual({
      type: 'gradient',
      angle: 90,
      stops: [
        { pos: 0, color: { srgb: 'FFFFFF' } },
        { pos: 1, color: { srgb: '000080' } },
      ],
    });
    const box = two.drawings[0] as PptxShapeDrawing;
    expect(box.geometry).toBe('roundRect');
    expect(box.xfrm!.rot).toBeCloseTo(30);
    expect(near(box.xfrm!.x, 100 * PT) && near(box.xfrm!.y, 100 * PT)).toBe(true);
    expect(box.fill).toEqual({ type: 'solid', color: { srgb: ODP_THEME.colors.accent2 } });
    expect(box.line).toEqual({
      fill: { type: 'solid', color: { srgb: '00FF00' } },
      width: 2 * PT,
      dash: 'dash',
    });
    expect(box.text!.paragraphs.map((p) => [p.runs[0]?.text, p.level, p.bullet?.type])).toEqual([
      ['one', undefined, 'char'],
      ['one.a', 1, 'char'],
      ['step', undefined, 'autoNum'],
    ]);
    const arrow = two.drawings[1] as PptxShapeDrawing;
    expect(arrow).toMatchObject({
      geometry: 'line',
      connector: true,
      xfrm: { x: 400 * PT, cx: 100 * PT, flipH: true },
    });
    expect(two.drawings[2]).toMatchObject({
      kind: 'pic',
      image: { data: PNG, contentType: 'image/png' },
    });
    const grid = two.drawings[3]!;
    expect(grid).toMatchObject({ kind: 'table', columns: [100 * PT, 100 * PT] });
    if (grid.kind !== 'table') throw new Error('table');
    expect(grid.rows[0]!.cells.map((c) => [c.text.paragraphs[0]!.runs[0]!.text, c.fill])).toEqual([
      ['a', { type: 'solid', color: { srgb: 'EEEEEE' } }],
      ['b', undefined],
    ]);
    const group = two.drawings[4]!;
    expect(group.kind).toBe('group');
    if (group.kind !== 'group') throw new Error('group');
    expect((group.children[0] as PptxShapeDrawing).fill).toMatchObject({
      type: 'gradient',
      path: 'circle',
    });
  });

  it('writes an empty deck', () => {
    const empty = readOdp(writeOdp({ ...deck(), slides: [] }));
    expect(empty.slides).toEqual([]);
  });
});

describe('readOdp on LibreOffice files', () => {
  it('reads rotated shapes, style gradients, unknown custom shapes and page size', () => {
    const ns = Object.entries(ODF_XMLNS)
      .map(([k, v]) => `${k}="${v}"`)
      .join(' ');
    const styles =
      `<office:document-styles ${ns}><office:styles><draw:gradient draw:name="g1" draw:style="linear" draw:start-color="#ffffff" draw:end-color="#000000" draw:angle="900"/></office:styles>` +
      '<office:automatic-styles><style:page-layout style:name="PM1"><style:page-layout-properties fo:page-width="28cm" fo:page-height="15.75cm"/></style:page-layout></office:automatic-styles>' +
      '<office:master-styles><style:master-page style:name="Default" style:page-layout-name="PM1"/></office:master-styles></office:document-styles>';
    const content =
      `<office:document-content ${ns}><office:automatic-styles>` +
      '<style:style style:name="gr1" style:family="graphic"><style:graphic-properties draw:fill="gradient" draw:fill-gradient-name="g1" draw:stroke="none"/></style:style>' +
      '</office:automatic-styles><office:body><office:presentation><draw:page draw:name="p1">' +
      '<draw:custom-shape draw:style-name="gr1" svg:width="4cm" svg:height="2cm" draw:transform="rotate (1.5707963) translate (1cm 5cm)"><text:p>Hi</text:p><draw:enhanced-geometry draw:type="mso-spt100"/></draw:custom-shape>' +
      '<draw:rect svg:x="1cm" svg:y="1cm" svg:width="1cm" svg:height="1cm"/>' +
      '</draw:page></office:presentation></office:body></office:document-content>';
    const bytes = writeZip([
      { name: 'mimetype', data: enc(MIMETYPES.odp) },
      { name: 'content.xml', data: enc(content) },
      { name: 'styles.xml', data: enc(styles) },
    ]);
    const deck = readOdp(bytes);
    expect(deck.slideSize.cx).toBeCloseTo((28 / 2.54) * 72 * PT, -2);
    const [shape, rect] = deck.slides[0]!.drawings as [PptxShapeDrawing, PptxShapeDrawing];
    expect(shape.geometry).toBe('rect');
    expect(shape.xfrm!.rot).toBeCloseTo(270);
    expect(shape.fill).toEqual({
      type: 'gradient',
      angle: 0,
      stops: [
        { pos: 0, color: { srgb: 'FFFFFF' } },
        { pos: 1, color: { srgb: '000000' } },
      ],
    });
    expect(shape.line).toEqual({ fill: { type: 'none' } });
    expect(shape.text?.paragraphs[0]!.runs[0]!.text).toBe('Hi');
    expect(rect.geometry).toBe('rect');
    expect(deck.slides[0]!.layoutType).toBe('blank');
  });

  it('rejects other OpenDocument types', () => {
    const odt = writeZip([
      { name: 'mimetype', data: enc(MIMETYPES.odt) },
      { name: 'content.xml', data: enc('<x/>') },
    ]);
    expect(() => readOdp(odt)).toThrow(/Expected/);
  });
});
