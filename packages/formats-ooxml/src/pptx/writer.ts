import { addDocProps, type CoreProperties } from '../core-properties';
import { CT, NS, REL } from '../namespaces';
import { OpcPackage } from '../opc';
import { createDocument, el, type XmlElement } from '../xml';

export interface PptxSlideInput {
  title?: string;
  /** Body paragraphs; a single string is split on `\n`. */
  body?: string | string[];
}

export interface PptxWriteInput {
  slides: PptxSlideInput[];
  coreProperties?: CoreProperties;
  /** Slide size in EMU; defaults to 16:9 (12192000 × 6858000). */
  slideSize?: { cx: number; cy: number };
}

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const PML = 'application/vnd.openxmlformats-officedocument.presentationml.';
const NSATTRS = { 'xmlns:a': NS.a, 'xmlns:r': NS.r, 'xmlns:p': NS.p };

const THEME = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="${NS.a}" name="Office Theme"><a:themeElements><a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4><a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme><a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`;

function groupProps(): XmlElement[] {
  return [
    el('p:nvGrpSpPr', {}, el('p:cNvPr', { id: 1, name: '' }), el('p:cNvGrpSpPr'), el('p:nvPr')),
    el(
      'p:grpSpPr',
      {},
      el(
        'a:xfrm',
        {},
        el('a:off', { x: 0, y: 0 }),
        el('a:ext', { cx: 0, cy: 0 }),
        el('a:chOff', { x: 0, y: 0 }),
        el('a:chExt', { cx: 0, cy: 0 }),
      ),
    ),
  ];
}

type Box = { x: number; y: number; cx: number; cy: number };

function placeholder(
  id: number,
  name: string,
  ph: Record<string, string | number>,
  paragraphs: string[],
  box?: Box,
  bodyPr: Record<string, string> = {},
): XmlElement {
  const spPr = box
    ? el(
        'p:spPr',
        {},
        el(
          'a:xfrm',
          {},
          el('a:off', { x: box.x, y: box.y }),
          el('a:ext', { cx: box.cx, cy: box.cy }),
        ),
        el('a:prstGeom', { prst: 'rect' }, el('a:avLst')),
      )
    : el('p:spPr');
  const paras = paragraphs.length
    ? paragraphs.map((text) =>
        el(
          'a:p',
          {},
          text
            ? el('a:r', {}, el('a:rPr', { lang: 'en-US', dirty: 0 }), el('a:t', {}, text))
            : el('a:endParaRPr', { lang: 'en-US', dirty: 0 }),
        ),
      )
    : [el('a:p', {}, el('a:endParaRPr', { lang: 'en-US' }))];
  return el(
    'p:sp',
    {},
    el(
      'p:nvSpPr',
      {},
      el('p:cNvPr', { id, name }),
      el('p:cNvSpPr', {}, el('a:spLocks', { noGrp: 1 })),
      el('p:nvPr', {}, el('p:ph', ph)),
    ),
    spPr,
    el('p:txBody', {}, el('a:bodyPr', bodyPr), el('a:lstStyle'), paras),
  );
}

function level(lvl: number, sz: number, bullet: boolean, extra: Record<string, number> = {}) {
  return el(
    `a:lvl${lvl}pPr`,
    bullet
      ? { marL: 228600 + (lvl - 1) * 457200, indent: -228600, algn: 'l', ...extra }
      : { algn: 'l', ...extra },
    el('a:lnSpc', {}, el('a:spcPct', { val: 90000 })),
    bullet
      ? [el('a:buFont', { typeface: 'Arial' }), el('a:buChar', { char: '•' })]
      : el('a:buNone'),
    el(
      'a:defRPr',
      { sz, kern: 1200 },
      el('a:solidFill', {}, el('a:schemeClr', { val: 'tx1' })),
      el('a:latin', { typeface: bullet ? '+mn-lt' : '+mj-lt' }),
    ),
  );
}

function masterXml(size: { cx: number; cy: number }, layoutRelId: string): XmlElement {
  const margin = Math.round(size.cx * 0.06875);
  const width = size.cx - margin * 2;
  const titleBox = {
    x: margin,
    y: Math.round(size.cy * 0.0532),
    cx: width,
    cy: Math.round(size.cy * 0.1933),
  };
  const bodyY = Math.round(size.cy * 0.2662);
  const bodyBox = { x: margin, y: bodyY, cx: width, cy: Math.round(size.cy * 0.9 - bodyY) };
  return el(
    'p:sldMaster',
    NSATTRS,
    el(
      'p:cSld',
      {},
      el('p:bg', {}, el('p:bgRef', { idx: 1001 }, el('a:schemeClr', { val: 'bg1' }))),
      el(
        'p:spTree',
        {},
        groupProps(),
        placeholder(2, 'Title Placeholder 1', { type: 'title' }, [], titleBox, { anchor: 'ctr' }),
        placeholder(3, 'Text Placeholder 2', { type: 'body', idx: 1 }, [], bodyBox),
      ),
    ),
    el('p:clrMap', {
      bg1: 'lt1',
      tx1: 'dk1',
      bg2: 'lt2',
      tx2: 'dk2',
      accent1: 'accent1',
      accent2: 'accent2',
      accent3: 'accent3',
      accent4: 'accent4',
      accent5: 'accent5',
      accent6: 'accent6',
      hlink: 'hlink',
      folHlink: 'folHlink',
    }),
    el('p:sldLayoutIdLst', {}, el('p:sldLayoutId', { id: 2147483649, 'r:id': layoutRelId })),
    el(
      'p:txStyles',
      {},
      el('p:titleStyle', {}, level(1, 4400, false)),
      el(
        'p:bodyStyle',
        {},
        [1, 2, 3].map((l) => level(l, 2800 - (l - 1) * 400, true)),
      ),
      el('p:otherStyle', {}, el('a:defPPr', {}, el('a:defRPr', { lang: 'en-US' }))),
    ),
  );
}

function layoutXml(): XmlElement {
  return el(
    'p:sldLayout',
    { ...NSATTRS, type: 'obj', preserve: 1 },
    el(
      'p:cSld',
      { name: 'Title and Content' },
      el(
        'p:spTree',
        {},
        groupProps(),
        placeholder(2, 'Title 1', { type: 'title' }, []),
        placeholder(3, 'Content Placeholder 2', { idx: 1 }, []),
      ),
    ),
    el('p:clrMapOvr', {}, el('a:masterClrMapping')),
  );
}

function slideXml(slide: PptxSlideInput): XmlElement {
  const body = typeof slide.body === 'string' ? slide.body.split('\n') : slide.body;
  return el(
    'p:sld',
    NSATTRS,
    el(
      'p:cSld',
      {},
      el(
        'p:spTree',
        {},
        groupProps(),
        slide.title !== undefined && placeholder(2, 'Title 1', { type: 'title' }, [slide.title]),
        body !== undefined && placeholder(3, 'Content Placeholder 2', { idx: 1 }, body),
      ),
    ),
    el('p:clrMapOvr', {}, el('a:masterClrMapping')),
  );
}

/** Creates a new .pptx package with title + body text slides. */
export function createPptxPackage(input: PptxWriteInput): OpcPackage {
  const size = input.slideSize ?? { cx: 12192000, cy: 6858000 };
  const pkg = OpcPackage.create();
  const pres = '/ppt/presentation.xml';
  const master = '/ppt/slideMasters/slideMaster1.xml';
  const layout = '/ppt/slideLayouts/slideLayout1.xml';
  const theme = '/ppt/theme/theme1.xml';

  const layoutRel = pkg.addRelationship(master, REL.slideLayout, layout);
  pkg.writeXml(master, createDocument(masterXml(size, layoutRel.id)), CT.pptxSlideMaster);
  pkg.addRelationship(master, REL.theme, theme);
  pkg.writeXml(layout, createDocument(layoutXml()), CT.pptxSlideLayout);
  pkg.addRelationship(layout, REL.slideMaster, master);
  pkg.writePart(theme, THEME, CT.theme);

  const masterRel = pkg.addRelationship(pres, REL.slideMaster, master);
  const slideIds = input.slides.map((slide, i) => {
    const part = `/ppt/slides/slide${i + 1}.xml`;
    pkg.writeXml(part, createDocument(slideXml(slide)), CT.pptxSlide);
    pkg.addRelationship(part, REL.slideLayout, layout);
    const rel = pkg.addRelationship(pres, REL.slide, part);
    return el('p:sldId', { id: 256 + i, 'r:id': rel.id });
  });
  pkg.writeXml(
    '/ppt/presProps.xml',
    createDocument(el('p:presentationPr', NSATTRS)),
    PML + 'presProps+xml',
  );
  pkg.addRelationship(pres, R + 'presProps', '/ppt/presProps.xml');
  pkg.writeXml(
    '/ppt/tableStyles.xml',
    createDocument(
      el('a:tblStyleLst', { 'xmlns:a': NS.a, def: '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}' }),
    ),
    PML + 'tableStyles+xml',
  );
  pkg.addRelationship(pres, R + 'tableStyles', '/ppt/tableStyles.xml');
  pkg.addRelationship(pres, REL.theme, theme);

  const presentation = el(
    'p:presentation',
    { ...NSATTRS, saveSubsetFonts: 1 },
    el('p:sldMasterIdLst', {}, el('p:sldMasterId', { id: 2147483648, 'r:id': masterRel.id })),
    slideIds.length > 0 && el('p:sldIdLst', {}, slideIds),
    el('p:sldSz', { cx: size.cx, cy: size.cy }),
    el('p:notesSz', { cx: 6858000, cy: 9144000 }),
  );
  pkg.writeXml(pres, createDocument(presentation), CT.pptxMain);
  pkg.addRelationship('/', REL.officeDocument, pres);
  addDocProps(pkg, input.coreProperties ?? {});
  return pkg;
}

/** Creates a new .pptx file with title + body text slides. */
export function writePptx(input: PptxWriteInput): Uint8Array {
  return createPptxPackage(input).save();
}
