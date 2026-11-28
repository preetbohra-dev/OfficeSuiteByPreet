import { describe, expect, it } from 'vitest';
import { detectDocument } from '../detect';
import { CT, REL } from '../namespaces';
import { OpcPackage } from '../opc';
import { contentTypes, R_TYPE, rels, XML_DECL, zipOf } from '../test-fixtures';
import { readPptx } from './reader';
import { writePptx } from './writer';

const NSDECL =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
  'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" ' +
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';

const sp = (id: number, name: string, ph: string, paras: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr>${ph}</p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/>${paras}</p:txBody></p:sp>`;

describe('readPptx', () => {
  it('reads slides in sldIdLst order with text by shape', () => {
    const slide = (body: string, show = '') =>
      `${XML_DECL}<p:sld ${NSDECL}${show}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>${body}</p:spTree></p:cSld></p:sld>`;
    const bytes = zipOf({
      '[Content_Types].xml': contentTypes({
        '/ppt/presentation.xml': CT.pptxMain,
        '/ppt/slides/slide1.xml': CT.pptxSlide,
        '/ppt/slides/slide2.xml': CT.pptxSlide,
      }),
      '_rels/.rels': rels([['rId1', R_TYPE + 'officeDocument', 'ppt/presentation.xml']]),
      'ppt/presentation.xml': `${XML_DECL}<p:presentation ${NSDECL}><p:sldIdLst><p:sldId id="257" r:id="rId8"/><p:sldId id="256" r:id="rId7"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/></p:presentation>`,
      'ppt/_rels/presentation.xml.rels': rels([
        ['rId7', R_TYPE + 'slide', 'slides/slide1.xml'],
        ['rId8', R_TYPE + 'slide', 'slides/slide2.xml'],
      ]),
      'ppt/slides/slide1.xml': slide(
        sp(2, 'Title 1', '<p:ph type="ctrTitle"/>', '<a:p><a:r><a:t>First</a:t></a:r></a:p>'),
      ),
      'ppt/slides/slide2.xml': slide(
        sp(
          2,
          'Title 1',
          '<p:ph type="title"/>',
          '<a:p><a:r><a:t>Sec</a:t></a:r><a:r><a:rPr b="1"/><a:t>ond</a:t></a:r></a:p>',
        ) +
          sp(
            3,
            'Body',
            '<p:ph idx="1"/>',
            '<a:p><a:r><a:t>line</a:t></a:r><a:br/><a:r><a:t>break</a:t></a:r></a:p><a:p><a:fld type="slidenum"><a:t>2</a:t></a:fld></a:p><a:p/>',
          ) +
          `<p:grpSp><p:nvGrpSpPr/><p:grpSpPr/>${sp(5, 'Grouped', '', '<a:p><a:r><a:t>in group</a:t></a:r></a:p>')}</p:grpSp>` +
          `<mc:AlternateContent><mc:Choice Requires="p14">${sp(6, 'New', '', '<a:p><a:r><a:t>choice</a:t></a:r></a:p>')}</mc:Choice><mc:Fallback>${sp(6, 'Old', '', '<a:p><a:r><a:t>fallback</a:t></a:r></a:p>')}</mc:Fallback></mc:AlternateContent>` +
          `<p:pic><p:nvPicPr><p:cNvPr id="9" name="Picture"/></p:nvPicPr></p:pic>`,
        ' show="0"',
      ),
    });
    const pres = readPptx(bytes);
    expect(pres.slideSize).toEqual({ cx: 9144000, cy: 6858000 });
    expect(pres.slides.map((s) => [s.partName, s.hidden])).toEqual([
      ['/ppt/slides/slide2.xml', true],
      ['/ppt/slides/slide1.xml', false],
    ]);
    const [second, first] = pres.slides;
    expect(first!.shapes).toEqual([
      {
        id: 2,
        name: 'Title 1',
        placeholder: { type: 'ctrTitle' },
        paragraphs: ['First'],
        text: 'First',
      },
    ]);
    expect(second!.shapes.map((s) => [s.name, s.placeholder, s.paragraphs])).toEqual([
      ['Title 1', { type: 'title' }, ['Second']],
      ['Body', { type: 'obj', idx: 1 }, ['line\nbreak', '2', '']],
      ['Grouped', undefined, ['in group']],
      ['Old', undefined, ['fallback']],
    ]);
  });
});

describe('writePptx', () => {
  it('writes title + body slides that read back', () => {
    const bytes = writePptx({
      slides: [
        { title: 'Welcome', body: 'First point\nSecond point' },
        { title: 'Only a title' },
        { body: ['a & b', '', '<c>'] },
      ],
      coreProperties: { title: 'Deck' },
    });
    expect(detectDocument(bytes).kind).toBe('pptx');
    const pkg = OpcPackage.open(bytes);
    for (const part of pkg.partNames) expect(pkg.getContentType(part), part).toBeDefined();
    expect(pkg.findRelatedPart('/ppt/presentation.xml', REL.slideMaster)).toBe(
      '/ppt/slideMasters/slideMaster1.xml',
    );
    expect(pkg.findRelatedPart('/ppt/slideMasters/slideMaster1.xml', REL.theme)).toBe(
      '/ppt/theme/theme1.xml',
    );
    expect(pkg.findRelatedPart('/ppt/slides/slide1.xml', REL.slideLayout)).toBe(
      '/ppt/slideLayouts/slideLayout1.xml',
    );
    expect(pkg.findRelatedPart('/ppt/slideLayouts/slideLayout1.xml', REL.slideMaster)).toBe(
      '/ppt/slideMasters/slideMaster1.xml',
    );

    const pres = readPptx(bytes);
    expect(pres.coreProperties.title).toBe('Deck');
    expect(pres.slideSize).toEqual({ cx: 12192000, cy: 6858000 });
    expect(
      pres.slides.map((s) => s.shapes.map((sh) => [sh.placeholder?.type, sh.paragraphs])),
    ).toEqual([
      [
        ['title', ['Welcome']],
        ['obj', ['First point', 'Second point']],
      ],
      [['title', ['Only a title']]],
      [['obj', ['a & b', '', '<c>']]],
    ]);
  });

  it('writes a presentation without slides', () => {
    expect(readPptx(writePptx({ slides: [] })).slides).toEqual([]);
  });
});
