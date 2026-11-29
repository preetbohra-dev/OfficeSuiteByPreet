import { describe, expect, it } from 'vitest';
import { detectDocument } from '../detect';
import { CT, REL } from '../namespaces';
import { OpcPackage } from '../opc';
import { contentTypes, R_TYPE, rels, XML_DECL, zipOf } from '../test-fixtures';
import type { PptxDeck, PptxDesignLayout } from './deck-model';
import { readPptxDeck } from './deck-reader';
import { PPTX_REL, standardPptxLayouts, writePptxDeck } from './deck-writer';
import { readPptx } from './reader';

const PNG = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 1, 2, 3, 4]);

function sampleDeck(): PptxDeck {
  return {
    slideSize: { cx: 12192000, cy: 6858000 },
    theme: {
      name: 'Harbor',
      colors: {
        dk1: '111111',
        lt1: 'FFFFFF',
        dk2: '1B2B3C',
        lt2: 'EEEEEE',
        accent1: '2266AA',
        accent2: 'CC5500',
        accent3: '888888',
        accent4: 'DDAA00',
        accent5: '3399CC',
        accent6: '558833',
        hlink: '0044CC',
        folHlink: '663399',
      },
      majorFont: 'Georgia',
      minorFont: 'Verdana',
    },
    coreProperties: { title: 'Round trip' },
    slides: [
      {
        layoutType: 'title',
        drawings: [
          {
            kind: 'sp',
            id: 2,
            name: 'Title 1',
            placeholder: { type: 'ctrTitle' },
            xfrm: { x: 1270000, y: 1270000, cx: 9652000, cy: 2540000 },
            text: {
              paragraphs: [
                {
                  align: 'ctr',
                  runs: [
                    { text: 'Hello ', bold: true, size: 40, color: { scheme: 'accent1' } },
                    { text: 'world', italic: true, underline: true, font: 'Georgia' },
                  ],
                },
              ],
            },
          },
          {
            kind: 'sp',
            id: 3,
            name: 'Subtitle 2',
            placeholder: { type: 'subTitle', idx: 1 },
            xfrm: { x: 1270000, y: 4064000, cx: 9652000, cy: 1270000 },
            text: { paragraphs: [{ runs: [{ text: 'Sub', strike: true }] }] },
          },
        ],
        notes: 'First line\nSecond line',
        transition: { type: 'push', duration: 800, direction: 'l' },
      },
      {
        layoutType: 'obj',
        hidden: true,
        background: { type: 'solid', color: { srgb: 'F0E0D0' } },
        drawings: [
          {
            kind: 'sp',
            id: 4,
            name: 'Star',
            geometry: 'star5',
            xfrm: { x: 635000, y: 635000, cx: 1270000, cy: 1270000, rot: 45, flipH: true },
            fill: { type: 'solid', color: { srgb: 'FF8800' } },
            line: { fill: { type: 'solid', color: { scheme: 'tx1' } }, width: 25400 },
            text: {
              anchor: 'ctr',
              paragraphs: [
                {
                  level: 1,
                  bullet: { type: 'char', char: '•' },
                  runs: [{ text: 'Point' }],
                },
                { bullet: { type: 'autoNum' }, runs: [{ text: 'Numbered' }] },
                { bullet: { type: 'none' }, runs: [] },
              ],
            },
          },
          {
            kind: 'sp',
            id: 5,
            name: 'Arrow',
            connector: true,
            geometry: 'line',
            xfrm: { x: 0, y: 0, cx: 2540000, cy: 0 },
            line: {
              fill: { type: 'solid', color: { srgb: '000000' } },
              width: 12700,
              tailEnd: 'triangle',
            },
          },
          {
            kind: 'sp',
            id: 6,
            name: 'Rounded',
            geometry: 'roundRect',
            adjust: { adj: 25000 },
            xfrm: { x: 100, y: 200, cx: 300, cy: 400 },
            fill: { type: 'none' },
            line: { fill: { type: 'none' } },
          },
          {
            kind: 'pic',
            id: 7,
            name: 'Picture 6',
            description: 'A logo',
            image: { data: PNG, contentType: 'image/png' },
            xfrm: { x: 1000, y: 2000, cx: 3000, cy: 4000 },
          },
          {
            kind: 'table',
            id: 8,
            name: 'Table 7',
            xfrm: { x: 0, y: 3000000, cx: 4000000, cy: 740000 },
            columns: [2000000, 2000000],
            rows: [
              {
                height: 370000,
                cells: [
                  {
                    text: { paragraphs: [{ runs: [{ text: 'A1', bold: true }] }] },
                    fill: { type: 'solid', color: { scheme: 'accent1' } },
                  },
                  { text: { paragraphs: [{ runs: [{ text: 'B1' }] }] } },
                ],
              },
              {
                height: 370000,
                cells: [
                  { text: { paragraphs: [{ runs: [{ text: 'A2' }] }] } },
                  { text: { paragraphs: [{ runs: [] }] } },
                ],
              },
            ],
          },
          {
            kind: 'group',
            id: 9,
            name: 'Group 8',
            xfrm: { x: 5000000, y: 5000000, cx: 2000000, cy: 1000000 },
            children: [
              {
                kind: 'sp',
                id: 10,
                name: 'Box',
                textBox: true,
                geometry: 'rect',
                xfrm: { x: 5000000, y: 5000000, cx: 1000000, cy: 1000000 },
                text: { paragraphs: [{ runs: [{ text: 'in group' }] }] },
              },
              {
                kind: 'sp',
                id: 11,
                name: 'Oval',
                geometry: 'ellipse',
                xfrm: { x: 6000000, y: 5000000, cx: 1000000, cy: 1000000 },
                fill: { type: 'solid', color: { srgb: '00AA00' } },
              },
            ],
          },
        ],
        transition: { type: 'split', duration: 1500, direction: 'vert-in' },
        animations: [
          { shapeId: 4, presetClass: 'entr', presetId: 10, trigger: 'onClick', duration: 500 },
          {
            shapeId: 5,
            presetClass: 'entr',
            presetId: 2,
            trigger: 'withPrevious',
            duration: 750,
            direction: 'l',
          },
          {
            shapeId: 7,
            presetClass: 'exit',
            presetId: 53,
            trigger: 'afterPrevious',
            duration: 400,
          },
          { shapeId: 6, presetClass: 'entr', presetId: 1, trigger: 'onClick' },
        ],
      },
    ],
  };
}

describe('writePptxDeck / readPptxDeck', () => {
  it('round-trips shapes, text, pictures, tables, groups, notes, transitions and animations', () => {
    const deck = sampleDeck();
    const bytes = writePptxDeck(deck);
    expect(detectDocument(bytes).kind).toBe('pptx');
    const pkg = OpcPackage.open(bytes);
    for (const part of pkg.partNames) expect(pkg.getContentType(part), part).toBeDefined();
    expect(pkg.findRelatedPart('/ppt/slides/slide1.xml', PPTX_REL.notesSlide)).toBe(
      '/ppt/notesSlides/notesSlide1.xml',
    );
    expect(pkg.findRelatedPart('/ppt/slides/slide2.xml', REL.image)).toBe('/ppt/media/image1.png');

    const back = readPptxDeck(bytes);
    expect(back.slideSize).toEqual(deck.slideSize);
    expect(back.theme).toEqual(deck.theme);
    expect(back.coreProperties?.title).toBe('Round trip');
    expect(back.slides.map((s) => s.layoutType)).toEqual(['title', 'obj']);
    expect(back.slides.map((s) => s.layoutName)).toEqual(['Title Slide', 'Title and Content']);
    expect(back.layouts?.length).toBe(2);
    for (let i = 0; i < deck.slides.length; i++) {
      const rest = { ...back.slides[i]! };
      delete rest.layoutName;
      delete rest.layoutPart;
      expect(rest).toEqual(deck.slides[i]);
    }
    // The simple text reader still understands the output.
    expect(readPptx(bytes).slides[0]!.shapes.map((s) => s.text)).toEqual(['Hello world', 'Sub']);
  });

  it('writes the standard layouts and an empty deck', () => {
    const size = { cx: 9144000, cy: 6858000 };
    const bytes = writePptxDeck({ slideSize: size, theme: sampleDeck().theme, slides: [] });
    const pkg = OpcPackage.open(bytes);
    const layouts = pkg.getRelationshipsByType(
      '/ppt/slideMasters/slideMaster1.xml',
      REL.slideLayout,
    );
    expect(layouts.length).toBe(standardPptxLayouts(size).length);
    expect(readPptxDeck(bytes).slides).toEqual([]);
    expect(readPptxDeck(bytes).slideSize).toEqual(size);
  });
});

const NSDECL =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
  'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" ' +
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' +
  'xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"';

describe('readPptxDeck on foreign files', () => {
  const chartFrame =
    '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="9" name="Chart 1"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>' +
    '<p:xfrm><a:off x="100" y="200"/><a:ext cx="300" cy="400"/></p:xfrm>' +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
    '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId5"/>' +
    '</a:graphicData></a:graphic></p:graphicFrame>';

  const file = () =>
    zipOf({
      '[Content_Types].xml': contentTypes({
        '/ppt/presentation.xml': CT.pptxMain,
        '/ppt/slides/slide1.xml': CT.pptxSlide,
        '/ppt/slideLayouts/slideLayout1.xml': CT.pptxSlideLayout,
        '/ppt/slideMasters/slideMaster1.xml': CT.pptxSlideMaster,
        '/ppt/charts/chart1.xml':
          'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
        '/ppt/embeddings/data.bin': 'application/octet-stream',
      }),
      '_rels/.rels': rels([['rId1', R_TYPE + 'officeDocument', 'ppt/presentation.xml']]),
      'ppt/presentation.xml': `${XML_DECL}<p:presentation ${NSDECL}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/></p:presentation>`,
      'ppt/_rels/presentation.xml.rels': rels([
        ['rId1', R_TYPE + 'slideMaster', 'slideMasters/slideMaster1.xml'],
        ['rId2', R_TYPE + 'slide', 'slides/slide1.xml'],
      ]),
      'ppt/slideMasters/slideMaster1.xml': `${XML_DECL}<p:sldMaster ${NSDECL}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="T"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="11" y="22"/><a:ext cx="33" cy="44"/></a:xfrm></p:spPr></p:sp></p:spTree></p:cSld></p:sldMaster>`,
      'ppt/slideLayouts/slideLayout1.xml': `${XML_DECL}<p:sldLayout ${NSDECL} type="obj"><p:cSld name="Custom"><p:spTree><p:nvGrpSpPr/><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="3" name="B"/><p:cNvSpPr/><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="5" y="6"/><a:ext cx="7" cy="8"/></a:xfrm></p:spPr></p:sp></p:spTree></p:cSld></p:sldLayout>`,
      'ppt/slideLayouts/_rels/slideLayout1.xml.rels': rels([
        ['rId1', R_TYPE + 'slideMaster', '../slideMasters/slideMaster1.xml'],
      ]),
      'ppt/slides/slide1.xml':
        `${XML_DECL}<p:sld ${NSDECL}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>` +
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>T</a:t></a:r></a:p></p:txBody></p:sp>' +
        '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Body"/><p:cNvSpPr/><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>' +
        '<p:sp><p:nvSpPr><p:cNvPr id="4" name="Styled"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
        '<p:style><a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent2"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>' +
        '<p:txBody><a:bodyPr/><a:p><a:r><a:t>x</a:t></a:r></a:p></p:txBody></p:sp>' +
        chartFrame +
        '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="20" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="1000" y="1000"/><a:ext cx="200" cy="200"/><a:chOff x="0" y="0"/><a:chExt cx="100" cy="100"/></a:xfrm></p:grpSpPr>' +
        '<p:sp><p:nvSpPr><p:cNvPr id="21" name="C"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="50" y="0"/><a:ext cx="50" cy="100"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp></p:grpSp>' +
        '</p:spTree></p:cSld>' +
        '<mc:AlternateContent><mc:Choice Requires="p14"><p:transition spd="slow" p14:dur="2000"><p:wipe dir="r"/></p:transition></mc:Choice><mc:Fallback><p:transition spd="slow"><p:wipe dir="r"/></p:transition></mc:Fallback></mc:AlternateContent>' +
        '</p:sld>',
      'ppt/slides/_rels/slide1.xml.rels': rels([
        ['rId1', R_TYPE + 'slideLayout', '../slideLayouts/slideLayout1.xml'],
        ['rId5', R_TYPE + 'chart', '../charts/chart1.xml'],
      ]),
      'ppt/charts/chart1.xml': `${XML_DECL}<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>`,
      'ppt/charts/_rels/chart1.xml.rels': rels([
        ['rId1', R_TYPE + 'package', '../embeddings/data.bin'],
      ]),
      'ppt/embeddings/data.bin': new Uint8Array([9, 8, 7]),
    });

  it('inherits placeholder positions, resolves style colours, groups and transitions', () => {
    const deck = readPptxDeck(file());
    const [slide] = deck.slides;
    expect(slide!.layoutType).toBe('obj');
    expect(slide!.layoutName).toBe('Custom');
    const [title, body, styled, chart, group] = slide!.drawings;
    expect(title!.xfrm).toEqual({ x: 11, y: 22, cx: 33, cy: 44 });
    expect(body!.xfrm).toEqual({ x: 5, y: 6, cx: 7, cy: 8 });
    expect(styled).toMatchObject({
      fill: { type: 'solid', color: { scheme: 'accent2' } },
      line: { fill: { type: 'solid', color: { scheme: 'accent1' } }, width: 12700 },
    });
    expect(styled!.kind === 'sp' && styled!.text!.paragraphs[0]!.runs[0]!.color).toEqual({
      scheme: 'lt1',
    });
    expect(chart).toMatchObject({ kind: 'unknown', id: 9, xfrm: { x: 100, y: 200 } });
    expect(group!.kind === 'group' && group!.children[0]!.xfrm).toEqual({
      x: 1100,
      y: 1000,
      cx: 100,
      cy: 200,
    });
    expect(slide!.transition).toEqual({ type: 'wipe', duration: 2000, direction: 'r' });
  });

  it('carries unknown drawings and the parts they reference through a save', () => {
    const deck = readPptxDeck(file());
    const chart = deck.slides[0]!.drawings[3]!;
    if (chart.kind !== 'unknown') throw new Error('expected unknown');
    chart.xfrm = { x: 500, y: 600, cx: 300, cy: 400 };
    const bytes = writePptxDeck(deck);
    const pkg = OpcPackage.open(bytes);
    const chartRel = pkg
      .getRelationships('/ppt/slides/slide1.xml')
      .find((r) => r.type === R_TYPE + 'chart');
    expect(chartRel?.targetPart).toBe('/ppt/charts/chart1.xml');
    expect(pkg.readPart('/ppt/embeddings/data.bin')).toEqual(new Uint8Array([9, 8, 7]));
    const slideXml = new TextDecoder().decode(pkg.readPart('/ppt/slides/slide1.xml'));
    expect(slideXml).toContain(`r:id="${chartRel!.id}"`);
    expect(slideXml).toContain('<a:off x="500" y="600"/>');
    const again = readPptxDeck(bytes).slides[0]!.drawings[3]!;
    expect(again).toMatchObject({ kind: 'unknown', xfrm: { x: 500, y: 600 } });
  });
});

describe('template designs and gradients', () => {
  /** A deck whose master has a logo bar and gradient background; layout 2 has a picture background and hides the master shapes. */
  function template(): Uint8Array {
    const pkg = OpcPackage.open(writePptxDeck({ ...sampleDeck(), slides: sampleDeck().slides }));
    const master = '/ppt/slideMasters/slideMaster1.xml';
    const layout2 = '/ppt/slideLayouts/slideLayout2.xml';
    const text = (part: string) => new TextDecoder().decode(pkg.readPart(part));
    const bar =
      '<p:sp><p:nvSpPr><p:cNvPr id="90" name="Brand bar"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
      '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="12192000" cy="300000"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="AA0000"/></a:solidFill></p:spPr></p:sp>';
    const gradient =
      '<p:bg><p:bgPr><a:gradFill><a:gsLst><a:gs pos="100000"><a:srgbClr val="000033"/></a:gs>' +
      '<a:gs pos="0"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill><a:effectLst/></p:bgPr></p:bg>';
    pkg.writePart(
      master,
      text(master)
        .replace(/<p:cSld[^>]*>/, (m) => m + gradient)
        .replace('</p:spTree>', bar + '</p:spTree>'),
    );
    pkg.writePart('/ppt/media/bg.png', PNG, 'image/png');
    const rel = pkg.addRelationship(layout2, REL.image, '/ppt/media/bg.png');
    pkg.writePart(
      layout2,
      text(layout2)
        .replace('<p:sldLayout ', '<p:sldLayout showMasterSp="0" ')
        .replace(
          /<p:cSld[^>]*>/,
          (m) =>
            m +
            `<p:bg><p:bgPr><a:blipFill><a:blip r:embed="${rel.id}"/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>`,
        ),
    );
    return pkg.save();
  }

  it('reads each layout with its decorations, background and placeholder boxes', () => {
    const { design, slides } = readPptxDeck(template());
    expect(design!.layouts.map((l) => l.type)).toEqual(
      standardPptxLayouts(sampleDeck().slideSize).map((l) => l.type),
    );
    const [title, content] = design!.layouts as [PptxDesignLayout, PptxDesignLayout];
    expect([title.name, content.name]).toEqual(['Title Slide', 'Title and Content']);
    expect(title.background).toEqual({
      type: 'gradient',
      angle: 90,
      stops: [
        { pos: 0, color: { srgb: 'FFFFFF' } },
        { pos: 1, color: { srgb: '000033' } },
      ],
    });
    expect(title.drawings.map((d) => d.name)).toEqual(['Brand bar']);
    expect(content.drawings.map((d) => [d.kind, d.name])).toEqual([['pic', 'Background']]);
    expect(content.drawings[0]!.xfrm).toEqual({ x: 0, y: 0, cx: 12192000, cy: 6858000 });
    expect(content.placeholders.map((p) => p.type)).toEqual(['title', 'obj']);
    expect(slides.map((s) => s.layoutPart)).toEqual([title.part, content.part]);
  });

  it('writes the template master and layouts back unchanged, slides still on their layouts', () => {
    const original = OpcPackage.open(template());
    const deck = readPptxDeck(original);
    deck.slides.reverse();
    const pkg = OpcPackage.open(writePptxDeck(deck));
    const master = '/ppt/slideMasters/slideMaster1.xml';
    expect(pkg.readPart(master)).toEqual(original.readPart(master));
    expect(pkg.readPart('/ppt/slideLayouts/slideLayout2.xml')).toEqual(
      original.readPart('/ppt/slideLayouts/slideLayout2.xml'),
    );
    expect(pkg.findRelatedPart('/ppt/slideLayouts/slideLayout2.xml', REL.slideMaster)).toBe(master);
    expect(pkg.findRelatedPart('/ppt/slides/slide1.xml', REL.slideLayout)).toBe(
      '/ppt/slideLayouts/slideLayout2.xml',
    );
    expect(pkg.findRelatedPart('/ppt/presentation.xml', REL.theme)).toBe('/ppt/theme/theme1.xml');
    // The slide picture does not overwrite the layout's background picture.
    expect(pkg.readPart('/ppt/media/bg.png')).toEqual(PNG);
    const back = readPptxDeck(pkg.save());
    expect(back.design!.layouts[1]!.drawings[0]!.kind).toBe('pic');
    expect(back.slides.map((s) => s.layoutType)).toEqual(['obj', 'title']);
  });

  it('round-trips gradient shape fills, linear and radial', () => {
    const deck = sampleDeck();
    const shape = deck.slides[0]!.drawings[0]!;
    if (shape.kind !== 'sp') throw new Error('expected sp');
    shape.fill = {
      type: 'gradient',
      angle: 45,
      stops: [
        { pos: 0, color: { scheme: 'accent1' } },
        { pos: 0.5, color: { srgb: '00FF00' } },
      ],
    };
    deck.slides[1]!.background = {
      type: 'gradient',
      path: 'circle',
      stops: [{ pos: 0, color: { srgb: 'FFFFFF' } }],
    };
    const back = readPptxDeck(writePptxDeck(deck));
    expect((back.slides[0]!.drawings[0] as { fill?: unknown }).fill).toEqual(shape.fill);
    expect(back.slides[1]!.background).toEqual(deck.slides[1]!.background);
  });

  it('has no design for a file without layouts', () => {
    const pkg = OpcPackage.open(writePptxDeck(sampleDeck()));
    for (const r of pkg.getRelationshipsByType(
      '/ppt/slideMasters/slideMaster1.xml',
      REL.slideLayout,
    ))
      pkg.removeRelationship('/ppt/slideMasters/slideMaster1.xml', r.id);
    expect(readPptxDeck(pkg.save()).design).toBeUndefined();
  });
});
