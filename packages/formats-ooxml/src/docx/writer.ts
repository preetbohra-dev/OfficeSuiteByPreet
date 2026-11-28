import { addDocProps, type CoreProperties } from '../core-properties';
import { CT, NS, REL } from '../namespaces';
import { OpcPackage } from '../opc';
import { createDocument, el, type XmlElement } from '../xml';
import type { DocxBlock, DocxParagraph, DocxRun, DocxTable, RunProperties } from './model';

export interface DocxWriteInput {
  blocks: DocxBlock[];
  coreProperties?: CoreProperties;
}

/** Text width of a US Letter page with 1" margins, in twentieths of a point. */
const TEXT_WIDTH = 9360;

function runPropertiesXml(p: RunProperties): XmlElement | undefined {
  const children: XmlElement[] = [];
  if (p.font !== undefined) {
    children.push(el('w:rFonts', { 'w:ascii': p.font, 'w:hAnsi': p.font, 'w:cs': p.font }));
  }
  if (p.bold !== undefined) children.push(el('w:b', p.bold ? {} : { 'w:val': '0' }));
  if (p.italic !== undefined) children.push(el('w:i', p.italic ? {} : { 'w:val': '0' }));
  if (p.color !== undefined) children.push(el('w:color', { 'w:val': p.color }));
  if (p.fontSize !== undefined) {
    const halfPoints = Math.round(p.fontSize * 2);
    children.push(el('w:sz', { 'w:val': halfPoints }), el('w:szCs', { 'w:val': halfPoints }));
  }
  if (p.underline !== undefined) children.push(el('w:u', { 'w:val': p.underline }));
  return children.length ? el('w:rPr', {}, children) : undefined;
}

function runXml(run: DocxRun): XmlElement {
  const children: XmlElement[] = [];
  for (const c of run.content) {
    if (c.type === 'text') {
      const preserve = /^\s|\s$|\s\s/.test(c.text) ? { 'xml:space': 'preserve' } : {};
      children.push(el('w:t', preserve, c.text));
    } else if (c.type === 'tab') {
      children.push(el('w:tab'));
    } else {
      children.push(el('w:br', c.kind === 'line' ? {} : { 'w:type': c.kind }));
    }
  }
  return el('w:r', {}, runPropertiesXml(run.properties), children);
}

function paragraphXml(p: DocxParagraph): XmlElement {
  const styleId =
    p.styleId ?? (p.headingLevel !== undefined ? `Heading${p.headingLevel}` : undefined);
  const pPr = styleId !== undefined ? el('w:pPr', {}, el('w:pStyle', { 'w:val': styleId })) : null;
  return el('w:p', {}, pPr, p.runs.map(runXml));
}

function tableXml(t: DocxTable): XmlElement {
  const columns = Math.max(
    1,
    ...t.rows.map((r) => r.cells.reduce((n, c) => n + (c.gridSpan ?? 1), 0)),
  );
  const colWidth = Math.floor(TEXT_WIDTH / columns);
  const grid = Array.from({ length: columns }, () => el('w:gridCol', { 'w:w': colWidth }));
  const rows = t.rows.map((row) =>
    el(
      'w:tr',
      {},
      row.cells.map((cell) => {
        const span = cell.gridSpan ?? 1;
        const tcPr = el(
          'w:tcPr',
          {},
          el('w:tcW', { 'w:w': colWidth * span, 'w:type': 'dxa' }),
          span > 1 && el('w:gridSpan', { 'w:val': span }),
          cell.vMerge && el('w:vMerge', cell.vMerge === 'restart' ? { 'w:val': 'restart' } : {}),
        );
        const blocks = cell.blocks.map(blockXml);
        // A cell must end with a paragraph.
        if (cell.blocks.at(-1)?.type !== 'paragraph') blocks.push(el('w:p'));
        return el('w:tc', {}, tcPr, blocks);
      }),
    ),
  );
  return el(
    'w:tbl',
    {},
    el(
      'w:tblPr',
      {},
      el('w:tblStyle', { 'w:val': 'TableGrid' }),
      el('w:tblW', { 'w:w': 0, 'w:type': 'auto' }),
      el('w:tblLook', { 'w:val': '04A0' }),
    ),
    el('w:tblGrid', {}, grid),
    rows,
  );
}

function blockXml(block: DocxBlock): XmlElement {
  return block.type === 'paragraph' ? paragraphXml(block) : tableXml(block);
}

function stylesXml(): XmlElement {
  const headingSizes = [32, 26, 24, 22, 22, 22, 22, 22, 22];
  const headings = headingSizes.map((sz, i) =>
    el(
      'w:style',
      { 'w:type': 'paragraph', 'w:styleId': `Heading${i + 1}` },
      el('w:name', { 'w:val': `heading ${i + 1}` }),
      el('w:basedOn', { 'w:val': 'Normal' }),
      el('w:next', { 'w:val': 'Normal' }),
      el('w:uiPriority', { 'w:val': 9 }),
      el('w:qFormat'),
      el(
        'w:pPr',
        {},
        el('w:keepNext'),
        el('w:keepLines'),
        el('w:spacing', { 'w:before': i === 0 ? 240 : 40, 'w:after': 0 }),
        el('w:outlineLvl', { 'w:val': i }),
      ),
      el(
        'w:rPr',
        {},
        el('w:b'),
        el('w:color', { 'w:val': '2F5496' }),
        el('w:sz', { 'w:val': sz }),
        el('w:szCs', { 'w:val': sz }),
      ),
    ),
  );
  return el(
    'w:styles',
    { 'xmlns:w': NS.w },
    el(
      'w:docDefaults',
      {},
      el(
        'w:rPrDefault',
        {},
        el(
          'w:rPr',
          {},
          el('w:rFonts', { 'w:ascii': 'Calibri', 'w:hAnsi': 'Calibri', 'w:cs': 'Calibri' }),
          el('w:sz', { 'w:val': 22 }),
          el('w:szCs', { 'w:val': 22 }),
          el('w:lang', { 'w:val': 'en-US' }),
        ),
      ),
      el(
        'w:pPrDefault',
        {},
        el('w:pPr', {}, el('w:spacing', { 'w:after': 160, 'w:line': 259, 'w:lineRule': 'auto' })),
      ),
    ),
    el(
      'w:style',
      { 'w:type': 'paragraph', 'w:default': 1, 'w:styleId': 'Normal' },
      el('w:name', { 'w:val': 'Normal' }),
      el('w:qFormat'),
    ),
    headings,
    el(
      'w:style',
      { 'w:type': 'paragraph', 'w:styleId': 'Title' },
      el('w:name', { 'w:val': 'Title' }),
      el('w:basedOn', { 'w:val': 'Normal' }),
      el('w:next', { 'w:val': 'Normal' }),
      el('w:qFormat'),
      el('w:rPr', {}, el('w:sz', { 'w:val': 56 }), el('w:szCs', { 'w:val': 56 })),
    ),
    el(
      'w:style',
      { 'w:type': 'character', 'w:default': 1, 'w:styleId': 'DefaultParagraphFont' },
      el('w:name', { 'w:val': 'Default Paragraph Font' }),
      el('w:uiPriority', { 'w:val': 1 }),
      el('w:semiHidden'),
      el('w:unhideWhenUsed'),
    ),
    el(
      'w:style',
      { 'w:type': 'table', 'w:default': 1, 'w:styleId': 'TableNormal' },
      el('w:name', { 'w:val': 'Normal Table' }),
      el('w:semiHidden'),
      el('w:unhideWhenUsed'),
      el(
        'w:tblPr',
        {},
        el('w:tblInd', { 'w:w': 0, 'w:type': 'dxa' }),
        el(
          'w:tblCellMar',
          {},
          el('w:top', { 'w:w': 0, 'w:type': 'dxa' }),
          el('w:left', { 'w:w': 108, 'w:type': 'dxa' }),
          el('w:bottom', { 'w:w': 0, 'w:type': 'dxa' }),
          el('w:right', { 'w:w': 108, 'w:type': 'dxa' }),
        ),
      ),
    ),
    el(
      'w:style',
      { 'w:type': 'table', 'w:styleId': 'TableGrid' },
      el('w:name', { 'w:val': 'Table Grid' }),
      el('w:basedOn', { 'w:val': 'TableNormal' }),
      el('w:uiPriority', { 'w:val': 39 }),
      el(
        'w:tblPr',
        {},
        el(
          'w:tblBorders',
          {},
          ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((side) =>
            el(`w:${side}`, { 'w:val': 'single', 'w:sz': 4, 'w:space': 0, 'w:color': 'auto' }),
          ),
        ),
      ),
    ),
  );
}

/** Creates a new .docx package from paragraphs and tables. */
export function createDocxPackage(input: DocxWriteInput): OpcPackage {
  const pkg = OpcPackage.create();
  const document = el(
    'w:document',
    { 'xmlns:w': NS.w, 'xmlns:r': NS.r },
    el(
      'w:body',
      {},
      input.blocks.map(blockXml),
      el(
        'w:sectPr',
        {},
        el('w:pgSz', { 'w:w': 12240, 'w:h': 15840 }),
        el('w:pgMar', {
          'w:top': 1440,
          'w:right': 1440,
          'w:bottom': 1440,
          'w:left': 1440,
          'w:header': 720,
          'w:footer': 720,
          'w:gutter': 0,
        }),
      ),
    ),
  );
  pkg.writeXml('/word/document.xml', createDocument(document), CT.docxMain);
  pkg.addRelationship('/', REL.officeDocument, '/word/document.xml');
  pkg.writeXml('/word/styles.xml', createDocument(stylesXml()), CT.docxStyles);
  pkg.addRelationship('/word/document.xml', REL.styles, '/word/styles.xml');
  addDocProps(pkg, input.coreProperties ?? {});
  return pkg;
}

/** Creates a new .docx file from paragraphs and tables. */
export function writeDocx(input: DocxWriteInput): Uint8Array {
  return createDocxPackage(input).save();
}
