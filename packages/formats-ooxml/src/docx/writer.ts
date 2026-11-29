import { addDocProps, type CoreProperties } from '../core-properties';
import { CT, NS, REL } from '../namespaces';
import { OpcPackage } from '../opc';
import {
  createDocument,
  el,
  findChild,
  getAttribute,
  localName,
  setAttribute,
  type ChildInput,
  type XmlElement,
  type XmlNode,
} from '../xml';
import type {
  DocxBlock,
  DocxPatchBlock,
  DocxImage,
  DocxParagraph,
  DocxRun,
  DocxSection,
  DocxTable,
  ParagraphProperties,
  RunProperties,
} from './model';
import { commentsRoot, commentXml, readComments, type DocxComment } from './comments';
import { footnotesRoot, footnoteXml, readFootnotes, type DocxFootnote } from './footnotes';
import { headerFooterXml, type DocxHeaderFooter } from './header-footer';
import { DEFAULT_TEXT_WIDTH_TWIPS, HIGHLIGHT_COLORS } from './shared';

export interface DocxWriteInput {
  blocks: DocxBlock[];
  coreProperties?: CoreProperties;
  /** Page setup; US Letter with 1" margins when omitted. */
  section?: DocxSection;
  header?: DocxHeaderFooter;
  footer?: DocxHeaderFooter;
  /** Comments, anchored by the `comments` ids on runs. */
  comments?: DocxComment[];
  /** Footnotes, referenced by `footnote` run content. */
  footnotes?: DocxFootnote[];
  /** Turns Track Changes on for whoever opens the file next. */
  trackRevisions?: boolean;
}

const MAIN = '/word/document.xml';

/** Per-write state: relationships for pictures and links, and the lists in use. */
interface WriteContext {
  pkg: OpcPackage;
  /** The main document part, source of picture and link relationships. */
  main: string;
  /** Added to new list ids so they don't collide with lists already in the package. */
  numIdOffset: number;
  images: number;
  drawings: number;
  links: Map<string, string>;
  numbering: Map<number, Map<number, { format?: string; start?: number }>>;
  /** Last `w:id` given to a tracked change. */
  revisionId: number;
  /** Each written comment's first and last run: its range starts before one and ends after the other. */
  commentBounds: Map<number, { first: DocxRun; last: DocxRun }>;
}

const HIGHLIGHT_BY_RGB = new Map(
  Object.entries(HIGHLIGHT_COLORS).map(([name, rgb]) => [rgb, name] as const),
);

/** The ST_HighlightColor name Word uses for an RGB colour, if there is one. */
export function highlightName(rgb: string): string | undefined {
  return HIGHLIGHT_BY_RGB.get(rgb.toUpperCase());
}

const toTwips = (pt: number | undefined) => (pt === undefined ? undefined : Math.round(pt * 20));
const toggle = (name: string, on: boolean | undefined) =>
  on !== undefined && el(name, on ? {} : { 'w:val': '0' });

function runPropertiesXml(p: RunProperties): XmlElement | undefined {
  const children: ChildInput[] = [];
  if (p.font !== undefined) {
    children.push(el('w:rFonts', { 'w:ascii': p.font, 'w:hAnsi': p.font, 'w:cs': p.font }));
  }
  children.push(
    toggle('w:b', p.bold),
    toggle('w:i', p.italic),
    toggle('w:strike', p.strike),
    p.color !== undefined && el('w:color', { 'w:val': p.color }),
  );
  if (p.fontSize !== undefined) {
    const halfPoints = Math.round(p.fontSize * 2);
    children.push(el('w:sz', { 'w:val': halfPoints }), el('w:szCs', { 'w:val': halfPoints }));
  }
  children.push(
    p.highlight !== undefined && el('w:highlight', { 'w:val': p.highlight }),
    p.underline !== undefined && el('w:u', { 'w:val': p.underline }),
    p.shading !== undefined &&
      el('w:shd', { 'w:val': 'clear', 'w:color': 'auto', 'w:fill': p.shading }),
    p.vertAlign !== undefined && el('w:vertAlign', { 'w:val': p.vertAlign }),
  );
  return children.some(Boolean) ? el('w:rPr', {}, children) : undefined;
}

const IMAGE_EXTENSIONS: Record<string, string> = {
  'image/png': 'png',
  'image/jpeg': 'jpeg',
  'image/gif': 'gif',
  'image/bmp': 'bmp',
  'image/webp': 'webp',
  'image/svg+xml': 'svg',
  'image/tiff': 'tiff',
};

function drawingXml(image: DocxImage, ctx: WriteContext): XmlElement {
  const ext = IMAGE_EXTENSIONS[image.contentType] ?? 'bin';
  let part: string;
  do part = `/word/media/image${++ctx.images}.${ext}`;
  while (ctx.pkg.hasPart(part));
  ctx.pkg.writePart(part, image.data, image.contentType);
  const rel = ctx.pkg.addRelationship(ctx.main, REL.image, part);
  const id = ++ctx.drawings;
  const size = { cx: Math.round(image.width), cy: Math.round(image.height) };
  return el(
    'w:drawing',
    {},
    el(
      'wp:inline',
      { distT: 0, distB: 0, distL: 0, distR: 0 },
      el('wp:extent', size),
      el('wp:effectExtent', { l: 0, t: 0, r: 0, b: 0 }),
      el('wp:docPr', { id, name: `Picture ${id}`, descr: image.description }),
      el(
        'wp:cNvGraphicFramePr',
        {},
        el('a:graphicFrameLocks', { 'xmlns:a': NS.a, noChangeAspect: 1 }),
      ),
      el(
        'a:graphic',
        { 'xmlns:a': NS.a },
        el(
          'a:graphicData',
          { uri: NS.pic },
          el(
            'pic:pic',
            { 'xmlns:pic': NS.pic },
            el(
              'pic:nvPicPr',
              {},
              el('pic:cNvPr', { id: 0, name: part.slice(part.lastIndexOf('/') + 1) }),
              el('pic:cNvPicPr'),
            ),
            el(
              'pic:blipFill',
              {},
              el('a:blip', { 'r:embed': rel.id }),
              el('a:stretch', {}, el('a:fillRect')),
            ),
            el(
              'pic:spPr',
              {},
              el('a:xfrm', {}, el('a:off', { x: 0, y: 0 }), el('a:ext', size)),
              el('a:prstGeom', { prst: 'rect' }, el('a:avLst')),
            ),
          ),
        ),
      ),
    ),
  );
}

function runXml(run: DocxRun, ctx: WriteContext): XmlElement {
  const field =
    run.content.length === 1 && run.content[0]!.type === 'mergeField' ? run.content[0] : undefined;
  if (field) {
    // A merge field, showing «name» until the document is merged.
    return el(
      'w:fldSimple',
      { 'w:instr': ` MERGEFIELD ${/\s/.test(field.name) ? `"${field.name}"` : field.name} ` },
      el('w:r', {}, runPropertiesXml(run.properties), el('w:t', {}, `«${field.name}»`)),
    );
  }
  const children: XmlElement[] = [];
  // Deleted text is kept as w:delText.
  const textName = run.revision?.kind === 'delete' ? 'w:delText' : 'w:t';
  for (const c of run.content) {
    if (c.type === 'text') {
      const preserve = /^\s|\s$|\s\s/.test(c.text) ? { 'xml:space': 'preserve' } : {};
      children.push(el(textName, preserve, c.text));
    } else if (c.type === 'tab') {
      children.push(el('w:tab'));
    } else if (c.type === 'image') {
      children.push(drawingXml(c.image, ctx));
    } else if (c.type === 'footnote') {
      children.push(el('w:footnoteReference', { 'w:id': c.id }));
    } else if (c.type === 'mergeField') {
      children.push(el(textName, {}, `«${c.name}»`));
    } else {
      children.push(el('w:br', c.kind === 'line' ? {} : { 'w:type': c.kind }));
    }
  }
  return el('w:r', {}, runPropertiesXml(run.properties), children);
}

/** A run with the range markers of the comments that start or end at it. */
function withCommentMarkers(run: DocxRun, ctx: WriteContext): XmlElement[] {
  const before: XmlElement[] = [];
  const after: XmlElement[] = [];
  for (const id of run.comments ?? []) {
    const bounds = ctx.commentBounds.get(id);
    if (bounds?.first === run) before.push(el('w:commentRangeStart', { 'w:id': id }));
    if (bounds?.last === run) {
      after.push(
        el('w:commentRangeEnd', { 'w:id': id }),
        el('w:r', {}, el('w:commentReference', { 'w:id': id })),
      );
    }
  }
  return [...before, runXml(run, ctx), ...after];
}

/** First and last run of each comment in `known`, in document order. */
function commentBounds(
  blocks: DocxPatchBlock[],
  known: Set<number>,
): WriteContext['commentBounds'] {
  const out: WriteContext['commentBounds'] = new Map();
  const visit = (block: DocxPatchBlock) => {
    if (block.type === 'table') {
      for (const row of block.rows) for (const cell of row.cells) cell.blocks.forEach(visit);
    } else if (block.type === 'paragraph') {
      for (const run of block.runs) {
        for (const id of run.comments ?? []) {
          if (!known.has(id)) continue;
          const bounds = out.get(id);
          if (bounds) bounds.last = run;
          else out.set(id, { first: run, last: run });
        }
      }
    }
  };
  blocks.forEach(visit);
  return out;
}

/** Writes runs, wrapping consecutive runs of one tracked change in its `w:ins` or `w:del`. */
function withRevisions(runs: DocxRun[], ctx: WriteContext): XmlElement[] {
  const out: XmlElement[] = [];
  const key = (r: DocxRun) => (r.revision ? JSON.stringify(r.revision) : '');
  for (let i = 0; i < runs.length;) {
    const revision = runs[i]!.revision;
    let j = i + 1;
    while (j < runs.length && key(runs[j]!) === key(runs[i]!)) j++;
    const xml = runs.slice(i, j).flatMap((r) => withCommentMarkers(r, ctx));
    if (!revision) out.push(...xml);
    else {
      const name = revision.kind === 'insert' ? 'w:ins' : 'w:del';
      const attrs = {
        'w:id': ++ctx.revisionId,
        'w:author': revision.author,
        'w:date': revision.date,
      };
      out.push(el(name, attrs, xml));
    }
    i = j;
  }
  return out;
}

/** Writes runs, wrapping consecutive runs that share a link in one `w:hyperlink`. */
function runsXml(runs: DocxRun[], ctx: WriteContext): XmlElement[] {
  const out: XmlElement[] = [];
  for (let i = 0; i < runs.length;) {
    const link = runs[i]!.link;
    let j = i + 1;
    while (j < runs.length && runs[j]!.link === link) j++;
    const xml = withRevisions(runs.slice(i, j), ctx);
    if (link === undefined) out.push(...xml);
    else if (link.startsWith('#')) out.push(el('w:hyperlink', { 'w:anchor': link.slice(1) }, xml));
    else {
      let id = ctx.links.get(link);
      if (id === undefined) {
        id = ctx.pkg.addRelationship(ctx.main, REL.hyperlink, link, { external: true }).id;
        ctx.links.set(link, id);
      }
      out.push(el('w:hyperlink', { 'r:id': id, 'w:history': 1 }, xml));
    }
    i = j;
  }
  return out;
}

const JC: Record<NonNullable<ParagraphProperties['align']>, string> = {
  left: 'left',
  center: 'center',
  right: 'right',
  justify: 'both',
};

function paragraphPropertiesXml(p: DocxParagraph, ctx: WriteContext): XmlElement | null {
  const styleId =
    p.styleId ?? (p.headingLevel !== undefined ? `Heading${p.headingLevel}` : undefined);
  const props = p.properties ?? {};
  const children: ChildInput[] = [
    styleId !== undefined && el('w:pStyle', { 'w:val': styleId }),
    toggle('w:keepNext', props.keepNext),
    toggle('w:keepLines', props.keepLines),
    toggle('w:pageBreakBefore', props.pageBreakBefore),
  ];
  if (p.numbering) {
    const { level, format, start, existing } = p.numbering;
    const numId = existing ? p.numbering.numId : p.numbering.numId + ctx.numIdOffset;
    if (!existing) {
      let levels = ctx.numbering.get(numId);
      if (!levels) ctx.numbering.set(numId, (levels = new Map()));
      if (!levels.has(level)) levels.set(level, { format, start });
    }
    children.push(
      el('w:numPr', {}, el('w:ilvl', { 'w:val': level }), el('w:numId', { 'w:val': numId })),
    );
  }
  if (props.tabs?.length) {
    children.push(
      el(
        'w:tabs',
        {},
        props.tabs.map((t) =>
          el('w:tab', { 'w:val': t.align, 'w:leader': t.leader, 'w:pos': toTwips(t.pos) }),
        ),
      ),
    );
  }
  const line = props.lineSpacing;
  if (props.spaceBefore !== undefined || props.spaceAfter !== undefined || line) {
    children.push(
      el('w:spacing', {
        'w:before': toTwips(props.spaceBefore),
        'w:after': toTwips(props.spaceAfter),
        'w:line': line && Math.round(line.value * (line.rule === 'auto' ? 240 : 20)),
        'w:lineRule': line?.rule,
      }),
    );
  }
  const ind = {
    'w:left': toTwips(props.indentLeft),
    'w:right': toTwips(props.indentRight),
    'w:firstLine': toTwips(props.firstLine),
    'w:hanging': toTwips(props.hanging),
  };
  if (Object.values(ind).some((v) => v !== undefined)) children.push(el('w:ind', ind));
  if (props.align !== undefined) children.push(el('w:jc', { 'w:val': JC[props.align] }));
  return children.some(Boolean) ? el('w:pPr', {}, children) : null;
}

function paragraphXml(p: DocxParagraph, ctx: WriteContext): XmlElement {
  return el('w:p', {}, paragraphPropertiesXml(p, ctx), runsXml(p.runs, ctx));
}

function tableXml(t: DocxTable, ctx: WriteContext): XmlElement {
  const columns = Math.max(
    1,
    t.columnWidths?.length ?? 0,
    ...t.rows.map((r) => r.cells.reduce((n, c) => n + (c.gridSpan ?? 1), 0)),
  );
  const fallback = Math.floor(DEFAULT_TEXT_WIDTH_TWIPS / columns);
  const widths = Array.from(
    { length: columns },
    (_, i) => toTwips(t.columnWidths?.[i]) ?? fallback,
  );
  const grid = widths.map((w) => el('w:gridCol', { 'w:w': w }));
  const rows = t.rows.map((row) => {
    let col = 0;
    return el(
      'w:tr',
      {},
      row.header && el('w:trPr', {}, el('w:tblHeader')),
      row.cells.map((cell) => {
        const span = cell.gridSpan ?? 1;
        const width = widths.slice(col, col + span).reduce((a, b) => a + b, 0);
        col += span;
        const tcPr = el(
          'w:tcPr',
          {},
          el('w:tcW', { 'w:w': width, 'w:type': 'dxa' }),
          span > 1 && el('w:gridSpan', { 'w:val': span }),
          cell.vMerge && el('w:vMerge', cell.vMerge === 'restart' ? { 'w:val': 'restart' } : {}),
        );
        const blocks = cell.blocks.map((b) => blockXml(b, ctx));
        // A cell must end with a paragraph.
        if (cell.blocks.at(-1)?.type !== 'paragraph') blocks.push(el('w:p'));
        return el('w:tc', {}, tcPr, blocks);
      }),
    );
  });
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

function blockXml(block: DocxBlock, ctx: WriteContext): XmlElement {
  return block.type === 'paragraph' ? paragraphXml(block, ctx) : tableXml(block, ctx);
}

const BULLETS = ['•', 'o', '▪'];
const ORDERED_FORMATS = ['decimal', 'lowerLetter', 'lowerRoman'];

/** One abstract numbering per list (numId), with the levels the paragraphs asked for. */
function numberingXml(numbering: WriteContext['numbering'], abstractBase = 0): XmlElement {
  const ids = [...numbering.keys()].sort((a, b) => a - b);
  const abstracts = ids.map((numId, i) => {
    const index = abstractBase + i;
    const levels = numbering.get(numId)!;
    const bullet = (levels.get(0)?.format ?? [...levels.values()][0]?.format) === 'bullet';
    return el(
      'w:abstractNum',
      { 'w:abstractNumId': index },
      el('w:multiLevelType', { 'w:val': 'hybridMultilevel' }),
      Array.from({ length: 9 }, (_, lvl) => {
        const def = levels.get(lvl);
        const format = def?.format ?? (bullet ? 'bullet' : ORDERED_FORMATS[lvl % 3]!);
        const text = format === 'bullet' ? BULLETS[lvl % 3]! : `%${lvl + 1}.`;
        return el(
          'w:lvl',
          { 'w:ilvl': lvl },
          el('w:start', { 'w:val': def?.start ?? 1 }),
          el('w:numFmt', { 'w:val': format }),
          el('w:lvlText', { 'w:val': text }),
          el('w:lvlJc', { 'w:val': 'left' }),
          el('w:pPr', {}, el('w:ind', { 'w:left': 720 * (lvl + 1), 'w:hanging': 360 })),
        );
      }),
    );
  });
  const nums = ids.map((numId, i) =>
    el('w:num', { 'w:numId': numId }, el('w:abstractNumId', { 'w:val': abstractBase + i })),
  );
  return el('w:numbering', { 'xmlns:w': NS.w }, abstracts, nums);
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
        el('w:color', { 'w:val': '3730A3' }),
        el('w:sz', { 'w:val': sz }),
        el('w:szCs', { 'w:val': sz }),
      ),
    ),
  );
  const paragraphStyle = (id: string, name: string, ...children: ChildInput[]) =>
    el(
      'w:style',
      { 'w:type': 'paragraph', 'w:styleId': id },
      el('w:name', { 'w:val': name }),
      el('w:basedOn', { 'w:val': 'Normal' }),
      el('w:next', { 'w:val': 'Normal' }),
      el('w:qFormat'),
      children,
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
    paragraphStyle(
      'Title',
      'Title',
      el('w:pPr', {}, el('w:spacing', { 'w:after': 0, 'w:line': 240, 'w:lineRule': 'auto' })),
      el('w:rPr', {}, el('w:sz', { 'w:val': 56 }), el('w:szCs', { 'w:val': 56 })),
    ),
    paragraphStyle(
      'NoSpacing',
      'No Spacing',
      el('w:pPr', {}, el('w:spacing', { 'w:after': 0, 'w:line': 240, 'w:lineRule': 'auto' })),
    ),
    paragraphStyle(
      'Quote',
      'Quote',
      el(
        'w:pPr',
        {},
        el('w:spacing', { 'w:before': 200, 'w:after': 160 }),
        el('w:ind', { 'w:left': 864, 'w:right': 864 }),
        el('w:jc', { 'w:val': 'center' }),
      ),
      el('w:rPr', {}, el('w:i'), el('w:color', { 'w:val': '404040' })),
    ),
    paragraphStyle(
      'FootnoteText',
      'footnote text',
      el('w:pPr', {}, el('w:spacing', { 'w:after': 0, 'w:line': 240, 'w:lineRule': 'auto' })),
      el('w:rPr', {}, el('w:sz', { 'w:val': 20 }), el('w:szCs', { 'w:val': 20 })),
    ),
    // Table of contents entries; Word names these "toc 1".."toc 3".
    [1, 2, 3].map((level) =>
      paragraphStyle(
        `TOC${level}`,
        `toc ${level}`,
        el(
          'w:pPr',
          {},
          el('w:spacing', { 'w:after': 100 }),
          el('w:ind', { 'w:left': (level - 1) * 220 }),
        ),
      ),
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
  pkg.writeXml(MAIN, createDocument(el('w:document')), CT.docxMain);
  pkg.addRelationship('/', REL.officeDocument, MAIN);
  pkg.writeXml('/word/styles.xml', createDocument(stylesXml()), CT.docxStyles);
  pkg.addRelationship(MAIN, REL.styles, '/word/styles.xml');
  const ctx = newContext(pkg, MAIN);
  const comments = input.comments ?? [];
  ctx.commentBounds = commentBounds(input.blocks, new Set(comments.map((c) => c.id)));
  const body = input.blocks.map((b) => blockXml(b, ctx));
  const s = input.section;
  const margins = s?.margins ?? { top: 72, right: 72, bottom: 72, left: 72 };
  const document = el(
    'w:document',
    { 'xmlns:w': NS.w, 'xmlns:r': NS.r, 'xmlns:wp': NS.wp },
    el(
      'w:body',
      {},
      body,
      el(
        'w:sectPr',
        {},
        el('w:pgSz', {
          'w:w': toTwips(s?.pageWidth) ?? 12240,
          'w:h': toTwips(s?.pageHeight) ?? 15840,
          'w:orient': s?.orientation,
        }),
        el('w:pgMar', {
          'w:top': toTwips(margins.top),
          'w:right': toTwips(margins.right),
          'w:bottom': toTwips(margins.bottom),
          'w:left': toTwips(margins.left),
          'w:header': toTwips(s?.headerDistance) ?? 720,
          'w:footer': toTwips(s?.footerDistance) ?? 720,
          'w:gutter': 0,
        }),
      ),
    ),
  );
  // Built with el(), so no parsed namespaces: find the section by name.
  const named = (e: XmlElement, name: string) =>
    e.children.find((c): c is XmlElement => c.type === 'element' && c.name === name)!;
  const sectPr = named(named(document, 'w:body'), 'w:sectPr');
  if (input.header) setDefaultHeaderFooter(pkg, MAIN, sectPr, 'header', input.header);
  if (input.footer) setDefaultHeaderFooter(pkg, MAIN, sectPr, 'footer', input.footer);
  pkg.writeXml(MAIN, createDocument(document));
  if (ctx.numbering.size) {
    const numbering = createDocument(numberingXml(ctx.numbering));
    pkg.writeXml('/word/numbering.xml', numbering, CT.docxNumbering);
    pkg.addRelationship(MAIN, REL.numbering, '/word/numbering.xml');
  }
  if (comments.length) {
    pkg.writeXml(
      '/word/comments.xml',
      createDocument(commentsRoot(comments.map(commentXml))),
      CT.docxComments,
    );
    pkg.addRelationship(MAIN, REL.comments, '/word/comments.xml');
  }
  if (input.trackRevisions) setTrackRevisions(pkg, MAIN, true);
  if (input.footnotes?.length) {
    const root = footnotesRoot(input.footnotes.map(footnoteXml));
    pkg.writeXml('/word/footnotes.xml', createDocument(root), CT.docxFootnotes);
    pkg.addRelationship(MAIN, REL.footnotes, '/word/footnotes.xml');
  }
  addDocProps(pkg, input.coreProperties ?? {});
  return pkg;
}

/** Creates a new .docx file from paragraphs and tables. */
export function writeDocx(input: DocxWriteInput): Uint8Array {
  return createDocxPackage(input).save();
}

function newContext(pkg: OpcPackage, main: string, numIdOffset = 0): WriteContext {
  return {
    pkg,
    main,
    numIdOffset,
    images: 0,
    drawings: 0,
    links: new Map(),
    numbering: new Map(),
    commentBounds: new Map(),
    // Clear of the small ids Word gives comments, bookmarks and the changes already in a file.
    revisionId: 100000,
  };
}

export interface DocxPatchInput {
  /** The document body in order: unchanged originals as `raw` blocks, the rest regenerated. */
  blocks: DocxPatchBlock[];
  coreProperties?: CoreProperties;
  /** New page size and margins for the final section; its other settings are kept. */
  section?: DocxSection;
  /** A new default header/footer; `null` removes it, `undefined` keeps the existing one. */
  header?: DocxHeaderFooter | null;
  footer?: DocxHeaderFooter | null;
  /**
   * The comments to keep; `undefined` keeps the comments part as it is. A comment's range must
   * be either wholly inside `raw` blocks or wholly on regenerated runs (`DocxRun.comments`):
   * markers of regenerated comments left between body blocks are dropped.
   */
  comments?: DocxComment[];
  /** The footnotes to keep; `undefined` keeps the footnotes part as it is. */
  footnotes?: DocxFootnote[];
  /** Turns Track Changes on or off; `undefined` leaves the setting alone. */
  trackRevisions?: boolean;
}

/**
 * Points the section's default header (or footer) at a new part holding `value`, or at
 * nothing when `value` is null. The previous part stays in the package, unreferenced.
 */
function setDefaultHeaderFooter(
  pkg: OpcPackage,
  main: string,
  sectPr: XmlElement,
  kind: 'header' | 'footer',
  value: DocxHeaderFooter | null,
): void {
  const reference = `${kind}Reference`;
  sectPr.children = sectPr.children.filter(
    (c) =>
      !(
        c.type === 'element' &&
        localName(c.name) === reference &&
        (getAttribute(c, 'w:type') ?? 'default') === 'default'
      ),
  );
  if (!value) return;
  let n = 1;
  while (pkg.hasPart(`/word/${kind}${n}.xml`)) n++;
  const part = `/word/${kind}${n}.xml`;
  const root = headerFooterXml(kind === 'header' ? 'hdr' : 'ftr', value);
  pkg.writeXml(part, createDocument(root), kind === 'header' ? CT.docxHeader : CT.docxFooter);
  const rel = pkg.addRelationship(main, kind === 'header' ? REL.header : REL.footer, part);
  // References come first in a sectPr, before page size and margins.
  const firstOther = sectPr.children.findIndex(
    (c) => c.type === 'element' && !/Reference$/.test(localName(c.name)),
  );
  sectPr.children.splice(
    firstOther < 0 ? sectPr.children.length : firstOther,
    0,
    el(`w:${reference}`, { 'w:type': 'default', 'r:id': rel.id }),
  );
}

// Body children the reader turns into blocks. Everything else (bookmarks, permissions…) is kept.
const READ_AS_BLOCKS = new Set(['p', 'tbl', 'sdt', 'customXml', 'sectPr']);

function elementsNamed(parent: XmlElement, local: string): XmlElement[] {
  return parent.children.filter(
    (c): c is XmlElement => c.type === 'element' && localName(c.name) === local,
  );
}

function maxIntAttribute(elements: XmlElement[], name: string): number {
  return elements.reduce((max, e) => Math.max(max, Number(getAttribute(e, name)) || 0), 0);
}

/** Adds the lists new content uses to the package's numbering part, after its own. */
function mergeNumbering(pkg: OpcPackage, ctx: WriteContext, abstractBase: number): void {
  if (!ctx.numbering.size) return;
  const added = numberingXml(ctx.numbering, abstractBase);
  const part = pkg.findRelatedPart(ctx.main, REL.numbering);
  if (!part) {
    pkg.writeXml('/word/numbering.xml', createDocument(added), CT.docxNumbering);
    pkg.addRelationship(ctx.main, REL.numbering, '/word/numbering.xml');
    return;
  }
  const doc = pkg.readXml(part);
  const children = doc.root.children;
  const isNamed = (local: string) => (c: XmlNode) =>
    c.type === 'element' && localName(c.name) === local;
  // Schema order: every abstractNum comes before the first num.
  let at = children.findIndex(isNamed('num'));
  if (at < 0) at = children.length;
  children.splice(at, 0, ...elementsNamed(added, 'abstractNum'));
  let end = children.findIndex(isNamed('numIdMacAtCleanup'));
  if (end < 0) end = children.length;
  children.splice(end, 0, ...elementsNamed(added, 'num'));
  pkg.writeXml(part, doc);
}

/** Adds the built-in styles new content may use and the package lacks. */
function mergeStyles(pkg: OpcPackage, main: string): void {
  const part = pkg.findRelatedPart(main, REL.styles);
  if (!part) {
    pkg.writeXml('/word/styles.xml', createDocument(stylesXml()), CT.docxStyles);
    pkg.addRelationship(main, REL.styles, '/word/styles.xml');
    return;
  }
  const doc = pkg.readXml(part);
  const have = new Set(elementsNamed(doc.root, 'style').map((s) => getAttribute(s, 'w:styleId')));
  const missing = elementsNamed(stylesXml(), 'style').filter(
    (s) => !have.has(getAttribute(s, 'w:styleId')),
  );
  if (!missing.length) return;
  doc.root.children.push(...missing);
  pkg.writeXml(part, doc);
}

/** Rewrites the comments part, keeping the original element of each unchanged comment. */
function writeComments(
  pkg: OpcPackage,
  main: string,
  comments: DocxComment[],
  before: DocxComment[],
): void {
  const part = pkg.findRelatedPart(main, REL.comments);
  const original = new Map<number, XmlElement>();
  if (part) {
    const elements = elementsNamed(pkg.readXml(part).root, 'comment');
    // readComments skips elements without a numeric id, so match them up by id.
    for (const e of elements) original.set(Number(getAttribute(e, 'w:id')), e);
  }
  const unchanged = new Map(before.map((c) => [c.id, JSON.stringify(c)]));
  const elements = comments.map((c) =>
    unchanged.get(c.id) === JSON.stringify(c) && original.has(c.id)
      ? original.get(c.id)!
      : commentXml(c),
  );
  if (part) {
    const doc = pkg.readXml(part);
    doc.root.children = elements;
    pkg.writeXml(part, doc);
  } else {
    pkg.writeXml('/word/comments.xml', createDocument(commentsRoot(elements)), CT.docxComments);
    pkg.addRelationship(main, REL.comments, '/word/comments.xml');
  }
}

/**
 * Rewrites the footnotes part with `notes`, keeping separators and the original element of each
 * unchanged note. Leaves the part alone when nothing changed.
 */
function writeFootnotes(pkg: OpcPackage, main: string, notes: DocxFootnote[]): void {
  const part = pkg.findRelatedPart(main, REL.footnotes);
  if (!part) {
    if (!notes.length) return;
    const root = footnotesRoot(notes.map(footnoteXml));
    pkg.writeXml('/word/footnotes.xml', createDocument(root), CT.docxFootnotes);
    pkg.addRelationship(main, REL.footnotes, '/word/footnotes.xml');
    return;
  }
  const doc = pkg.readXml(part);
  const before = readFootnotes(doc.root);
  if (JSON.stringify(before) === JSON.stringify(notes)) return;
  const unchanged = new Map(before.map((f) => [f.id, JSON.stringify(f)]));
  const original = new Map<number, XmlElement>();
  const special: XmlNode[] = [];
  for (const e of elementsNamed(doc.root, 'footnote')) {
    const type = getAttribute(e, 'w:type');
    if (type !== undefined && type !== 'normal') special.push(e);
    else original.set(Number(getAttribute(e, 'w:id')), e);
  }
  doc.root.children = [
    ...special,
    ...notes.map((f) =>
      unchanged.get(f.id) === JSON.stringify(f) && original.has(f.id)
        ? original.get(f.id)!
        : footnoteXml(f),
    ),
  ];
  pkg.writeXml(part, doc);
}

/** Settings that come before `w:trackRevisions` in CT_Settings, whose order Word enforces. */
const BEFORE_TRACK_REVISIONS = new Set(
  (
    'writeProtection view zoom removePersonalInformation removeDateAndTime ' +
    'doNotDisplayPageBoundaries displayBackgroundShape printPostScriptOverText ' +
    'printFractionalCharacterWidth printFormsData embedTrueTypeFonts embedSystemFonts ' +
    'saveSubsetFonts saveFormsData mirrorMargins alignBordersAndEdges ' +
    'bordersDoNotSurroundHeader bordersDoNotSurroundFooter gutterAtTop hideSpellingErrors ' +
    'hideGrammaticalErrors activeWritingStyle proofState formsDesign attachedTemplate linkStyles ' +
    'stylePaneFormatFilter stylePaneSortMethod documentType mailMerge revisionView'
  ).split(' '),
);

/** Adds or removes `w:trackRevisions` in the settings part, creating the part if needed. */
function setTrackRevisions(pkg: OpcPackage, main: string, on: boolean): void {
  const part = pkg.findRelatedPart(main, REL.settings);
  if (!part) {
    if (!on) return;
    const root = el('w:settings', { 'xmlns:w': NS.w }, el('w:trackRevisions'));
    pkg.writeXml('/word/settings.xml', createDocument(root), CT.docxSettings);
    pkg.addRelationship(main, REL.settings, '/word/settings.xml');
    return;
  }
  const doc = pkg.readXml(part);
  const children = doc.root.children;
  const at = children.findIndex(
    (c) => c.type === 'element' && localName(c.name) === 'trackRevisions',
  );
  if (at >= 0 === on) return;
  if (!on) children.splice(at, 1);
  else {
    let insert = 0;
    children.forEach((c, i) => {
      if (c.type === 'element' && BEFORE_TRACK_REVISIONS.has(localName(c.name))) insert = i + 1;
    });
    children.splice(insert, 0, el('w:trackRevisions'));
  }
  pkg.writeXml(part, doc);
}

/** Updates page size and margins in the final section, keeping its other settings. */
function patchSection(body: XmlElement, s: DocxSection): void {
  let sectPr = findChild(body, NS.w, 'sectPr');
  if (!sectPr) body.children.push((sectPr = el('w:sectPr')));
  const section = sectPr;
  const child = (local: string) => {
    let found = findChild(section, NS.w, local);
    if (!found) section.children.push((found = el(`w:${local}`)));
    return found;
  };
  const pgSz = child('pgSz');
  setAttribute(pgSz, 'w:w', String(toTwips(s.pageWidth)));
  setAttribute(pgSz, 'w:h', String(toTwips(s.pageHeight)));
  if (s.orientation === 'landscape') setAttribute(pgSz, 'w:orient', 'landscape');
  else pgSz.attributes = pgSz.attributes.filter((a) => a.name !== 'w:orient');
  const pgMar = child('pgMar');
  for (const side of ['top', 'right', 'bottom', 'left'] as const) {
    setAttribute(pgMar, `w:${side}`, String(toTwips(s.margins[side])));
  }
  for (const [name, value] of [
    ['w:header', '720'],
    ['w:footer', '720'],
    ['w:gutter', '0'],
  ] as const) {
    if (getAttribute(pgMar, name) === undefined) setAttribute(pgMar, name, value);
  }
}

/**
 * Saves edits on top of an existing .docx. Every part the edit doesn't touch (headers, footers,
 * comments, footnotes, settings, theme, custom XML…) is kept, `raw` blocks are written back
 * exactly as read, and only new or changed blocks are generated. New lists, styles, pictures and
 * links are added next to the package's own without renumbering them.
 */
export function patchDocx(original: Uint8Array | OpcPackage, input: DocxPatchInput): Uint8Array {
  const pkg = original instanceof OpcPackage ? original : OpcPackage.open(original);
  const officeDocument = pkg.getRelationshipsByType('/', REL.officeDocument)[0];
  if (!officeDocument) throw new Error('Not a word-processing package');
  const main = pkg.resolveTarget('/', officeDocument.target);
  const doc = pkg.readXml(main);
  const body = findChild(doc.root, NS.w, 'body');
  if (!body) throw new Error('The document has no body');

  const numberingPart = pkg.findRelatedPart(main, REL.numbering);
  const numbering = numberingPart ? pkg.readXml(numberingPart).root : undefined;
  const ctx = newContext(
    pkg,
    main,
    numbering ? maxIntAttribute(elementsNamed(numbering, 'num'), 'w:numId') : 0,
  );
  const abstracts = numbering ? elementsNamed(numbering, 'abstractNum') : [];
  const abstractBase = abstracts.length ? maxIntAttribute(abstracts, 'w:abstractNumId') + 1 : 0;
  const commentsPart = pkg.findRelatedPart(main, REL.comments);
  const before = commentsPart ? readComments(pkg.readXml(commentsPart).root) : [];
  const comments = input.comments ?? before;
  ctx.commentBounds = commentBounds(input.blocks, new Set(comments.map((c) => c.id)));

  const source = body.children;
  const regenerated = (node: XmlElement) =>
    /^commentRange(Start|End)$/.test(localName(node.name)) &&
    ctx.commentBounds.has(Number(getAttribute(node, 'w:id')));
  const kept = source.flatMap((node, index) =>
    node.type === 'element' && !READ_AS_BLOCKS.has(localName(node.name)) && !regenerated(node)
      ? [{ index, node }]
      : [],
  );
  const out: XmlNode[] = [];
  let k = 0;
  for (const block of input.blocks) {
    if (block.type === 'raw') {
      // Markers such as bookmarks stay ahead of the block they preceded.
      while (k < kept.length && kept[k]!.index < block.source) out.push(kept[k++]!.node);
      const node = source[block.source];
      if (node) out.push(node);
    } else out.push(blockXml(block, ctx));
  }
  while (k < kept.length) out.push(kept[k++]!.node);
  const sectPr = findChild(body, NS.w, 'sectPr');
  body.children = sectPr ? [...out, sectPr] : out;
  if (input.section) patchSection(body, input.section);
  for (const kind of ['header', 'footer'] as const) {
    if (input[kind] === undefined) continue;
    let sectPr = findChild(body, NS.w, 'sectPr');
    if (!sectPr) body.children.push((sectPr = el('w:sectPr')));
    setDefaultHeaderFooter(pkg, main, sectPr, kind, input[kind]);
  }
  for (const [prefix, uri] of [
    ['xmlns:r', NS.r],
    ['xmlns:wp', NS.wp],
  ] as const) {
    if (getAttribute(doc.root, prefix) === undefined) setAttribute(doc.root, prefix, uri);
  }
  pkg.writeXml(main, doc);

  mergeNumbering(pkg, ctx, abstractBase);
  mergeStyles(pkg, main);
  if (JSON.stringify(comments) !== JSON.stringify(before))
    writeComments(pkg, main, comments, before);
  if (input.footnotes) writeFootnotes(pkg, main, input.footnotes);
  if (input.trackRevisions !== undefined) setTrackRevisions(pkg, main, input.trackRevisions);
  addDocProps(pkg, input.coreProperties ?? {});
  return pkg.save();
}
