import { describe, expect, it } from 'vitest';
import { detectDocument } from '../detect';
import { CT, REL } from '../namespaces';
import { OpcPackage } from '../opc';
import { contentTypes, R_TYPE, rels, XML_DECL, zipOf } from '../test-fixtures';
import {
  paragraph,
  paragraphText,
  textRun,
  type DocxBlock,
  type DocxParagraph,
  type DocxTable,
} from './model';
import { readDocx } from './reader';
import { highlightName, writeDocx } from './writer';

/** Blocks as written: the reader adds where each came from in the body. */
function withoutSource<T extends { source?: number }>(blocks: T[]): Omit<T, 'source'>[] {
  return blocks.map(({ source: _source, ...block }) => block);
}

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

function docxOf(body: string, styles?: string): Uint8Array {
  const files: Record<string, string> = {
    '[Content_Types].xml': contentTypes({
      '/word/document.xml': CT.docxMain,
      '/word/styles.xml': CT.docxStyles,
      '/docProps/core.xml': CT.coreProperties,
    }),
    '_rels/.rels': rels([
      ['rId1', R_TYPE + 'officeDocument', 'word/document.xml'],
      ['rId2', REL.coreProperties, 'docProps/core.xml'],
    ]),
    'word/document.xml': `${XML_DECL}<w:document xmlns:w="${W_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>${body}<w:sectPr/></w:body></w:document>`,
    'word/_rels/document.xml.rels': rels([['rId1', R_TYPE + 'styles', 'styles.xml']]),
    'docProps/core.xml': `${XML_DECL}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>Report &amp; Co</dc:title><dc:creator>Ada</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">2024-01-02T03:04:05Z</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">2024-02-03T04:05:06Z</dcterms:modified></cp:coreProperties>`,
  };
  if (styles !== undefined) {
    files['word/styles.xml'] = `${XML_DECL}<w:styles xmlns:w="${W_NS}">${styles}</w:styles>`;
  }
  return zipOf(files);
}

describe('readDocx', () => {
  it('reads runs with formatting, breaks, tabs and paragraph styles', () => {
    const doc = readDocx(
      docxOf(
        `<w:p><w:pPr><w:pStyle w:val="Body"/><w:rPr><w:b/></w:rPr></w:pPr>` +
          `<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:b/><w:i w:val="0"/><w:color w:val="FF0000"/><w:sz w:val="28"/><w:u w:val="double"/></w:rPr><w:t xml:space="preserve">Bold </w:t></w:r>` +
          `<w:r><w:t>a</w:t><w:tab/><w:t>b</w:t><w:br/><w:t>c</w:t><w:br w:type="page"/><w:cr/><w:noBreakHyphen/></w:r>` +
          `<w:r><w:rPr><w:b w:val="false"/><w:i/></w:rPr><w:t>x</w:t></w:r>` +
          `</w:p>`,
      ),
    );
    const p = doc.blocks[0] as DocxParagraph;
    expect(p.styleId).toBe('Body');
    expect(p.headingLevel).toBeUndefined();
    expect(p.runs[0]!.properties).toEqual({
      bold: true,
      italic: false,
      underline: 'double',
      fontSize: 14,
      font: 'Arial',
      color: 'FF0000',
    });
    expect(p.runs[1]!.content).toEqual([
      { type: 'text', text: 'a' },
      { type: 'tab' },
      { type: 'text', text: 'b' },
      { type: 'break', kind: 'line' },
      { type: 'text', text: 'c' },
      { type: 'break', kind: 'page' },
      { type: 'break', kind: 'line' },
      { type: 'text', text: '\u2011' },
    ]);
    expect(p.runs[2]!.properties).toEqual({ bold: false, italic: true });
    expect(paragraphText(p)).toBe('Bold a\tb\nc\f\n\u2011x');
    expect(doc.coreProperties).toEqual({
      title: 'Report & Co',
      creator: 'Ada',
      created: '2024-01-02T03:04:05Z',
      modified: '2024-02-03T04:05:06Z',
    });
  });

  it('detects headings from style names, style outline levels and direct outline levels', () => {
    const styles =
      `<w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Normal"/></w:style>` +
      `<w:style w:type="paragraph" w:styleId="berschrift2"><w:name w:val="heading 2"/></w:style>` +
      `<w:style w:type="paragraph" w:styleId="MyHead"><w:name w:val="My Head"/><w:pPr><w:outlineLvl w:val="2"/></w:pPr></w:style>` +
      `<w:style w:type="paragraph" w:styleId="Derived"><w:name w:val="Derived"/><w:basedOn w:val="berschrift2"/></w:style>`;
    const doc = readDocx(
      docxOf(
        `<w:p><w:pPr><w:pStyle w:val="berschrift2"/></w:pPr><w:r><w:t>A</w:t></w:r></w:p>` +
          `<w:p><w:pPr><w:pStyle w:val="MyHead"/></w:pPr></w:p>` +
          `<w:p><w:pPr><w:pStyle w:val="Derived"/></w:pPr></w:p>` +
          `<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:p>` +
          `<w:p><w:pPr><w:pStyle w:val="Normal"/></w:pPr></w:p>`,
        styles,
      ),
    );
    expect(doc.blocks.map((b) => (b as DocxParagraph).headingLevel)).toEqual([
      2,
      3,
      2,
      1,
      undefined,
    ]);
  });

  it('reads mail merge fields, simple and complex, and leaves other fields as their result', () => {
    const doc = readDocx(
      docxOf(
        '<w:p><w:r><w:t xml:space="preserve">Dear </w:t></w:r>' +
          '<w:r><w:rPr><w:b/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r>' +
          '<w:r><w:instrText xml:space="preserve"> MERGEFIELD First_Name \\* MERGEFORMAT </w:instrText></w:r>' +
          '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>«First_Name»</w:t></w:r>' +
          '<w:r><w:fldChar w:fldCharType="end"/></w:r>' +
          '<w:fldSimple w:instr=" MERGEFIELD &quot;Last Name&quot; "><w:r><w:t>«Last Name»</w:t></w:r></w:fldSimple>' +
          '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> DATE </w:instrText></w:r>' +
          '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>today</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>',
      ),
    );
    const runs = (doc.blocks[0] as DocxParagraph).runs;
    expect(runs.flatMap((r) => r.content).filter((c) => c.type !== 'text' || c.text)).toEqual([
      { type: 'text', text: 'Dear ' },
      { type: 'mergeField', name: 'First_Name' },
      { type: 'mergeField', name: 'Last Name' },
      { type: 'text', text: 'today' },
    ]);
    expect(paragraphText(doc.blocks[0] as DocxParagraph)).toBe('Dear «First_Name»«Last Name»today');
  });

  it('falls back to HeadingN style ids when there is no styles part', () => {
    const doc = readDocx(docxOf(`<w:p><w:pPr><w:pStyle w:val="Heading3"/></w:pPr></w:p>`));
    expect((doc.blocks[0] as DocxParagraph).headingLevel).toBe(3);
  });

  it('reads runs inside hyperlinks, tracked changes, content controls and simple fields', () => {
    const doc = readDocx(
      docxOf(
        `<w:p><w:hyperlink r:id="rId9"><w:r><w:t>link</w:t></w:r></w:hyperlink>` +
          `<w:ins w:id="1"><w:r><w:t>+ins</w:t></w:r></w:ins>` +
          `<w:del w:id="2"><w:r><w:delText>gone</w:delText></w:r></w:del>` +
          `<w:sdt><w:sdtPr/><w:sdtContent><w:r><w:t>+sdt</w:t></w:r></w:sdtContent></w:sdt>` +
          `<w:fldSimple w:instr="PAGE"><w:r><w:t>+1</w:t></w:r></w:fldSimple>` +
          `<w:proofErr w:type="spellStart"/><w:bookmarkStart w:id="0" w:name="b"/></w:p>` +
          `<w:sdt><w:sdtContent><w:p><w:r><w:t>block sdt</w:t></w:r></w:p></w:sdtContent></w:sdt>`,
      ),
    );
    expect(doc.blocks.map((b) => paragraphText(b as DocxParagraph))).toEqual([
      'link+insgone+sdt+1',
      'block sdt',
    ]);
    const runs = (doc.blocks[0] as DocxParagraph).runs;
    expect(runs.map((r) => r.revision?.kind)).toEqual([
      undefined,
      'insert',
      'delete',
      undefined,
      undefined,
    ]);
  });

  it('reads tables with spans, vertical merges and nested tables', () => {
    const cell = (text: string, pr = '') =>
      `<w:tc><w:tcPr>${pr}</w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
    const nested = `<w:tbl><w:tr>${cell('inner')}</w:tr></w:tbl>`;
    const doc = readDocx(
      docxOf(
        `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid>` +
          `<w:tr>${cell('wide', '<w:gridSpan w:val="2"/>')}</w:tr>` +
          `<w:tr>${cell('a', '<w:vMerge w:val="restart"/>')}<w:tc>${nested}<w:p/></w:tc></w:tr>` +
          `<w:tr>${cell('', '<w:vMerge/>')}${cell('d')}</w:tr>` +
          `</w:tbl><w:p/>`,
      ),
    );
    const table = doc.blocks[0] as DocxTable;
    expect(table.type).toBe('table');
    expect(table.rows).toHaveLength(3);
    expect(table.rows[0]!.cells[0]!.gridSpan).toBe(2);
    expect(table.rows[1]!.cells[0]!.vMerge).toBe('restart');
    expect(table.rows[2]!.cells[0]!.vMerge).toBe('continue');
    const inner = table.rows[1]!.cells[1]!.blocks[0] as DocxTable;
    expect(paragraphText(inner.rows[0]!.cells[0]!.blocks[0] as DocxParagraph)).toBe('inner');
    expect(doc.blocks[1]!.type).toBe('paragraph');
  });

  it('accepts strict-namespace documents', () => {
    const strict = 'http://purl.oclc.org/ooxml/wordprocessingml/main';
    const bytes = docxOf('').slice();
    const pkg = OpcPackage.open(bytes);
    pkg.writePart(
      '/word/document.xml',
      `<w:document xmlns:w="${strict}"><w:body><w:p><w:r><w:t>strict</w:t></w:r></w:p></w:body></w:document>`,
    );
    expect(paragraphText(readDocx(pkg).blocks[0] as DocxParagraph)).toBe('strict');
  });
});

describe('writeDocx', () => {
  it('writes a valid package that reads back identically', () => {
    const blocks = [
      paragraph('The Title', { headingLevel: 1 }),
      paragraph([
        textRun('Bold, ', { bold: true }),
        textRun('italic ', { italic: true, underline: 'single' }),
        textRun('red 14pt Arial', { color: 'FF0000', fontSize: 14, font: 'Arial' }),
      ]),
      paragraph([textRun('  spaced  \ta\nb\fc & <d>')], { styleId: 'Title' }),
      {
        type: 'table',
        rows: [
          { cells: [{ blocks: [paragraph('A1')] }, { blocks: [paragraph('B1')] }] },
          { cells: [{ blocks: [paragraph('wide')], gridSpan: 2 }] },
        ],
      } satisfies DocxTable,
      paragraph('Sub', { headingLevel: 2 }),
    ];
    const bytes = writeDocx({ blocks, coreProperties: { title: 'Doc', creator: 'Me' } });
    const info = detectDocument(bytes);
    expect(info.kind).toBe('docx');

    const pkg = OpcPackage.open(bytes);
    for (const part of pkg.partNames) expect(pkg.getContentType(part), part).toBeDefined();
    expect(pkg.findRelatedPart('/word/document.xml', REL.styles)).toBe('/word/styles.xml');
    expect(pkg.findRelatedPart('/', REL.coreProperties)).toBe('/docProps/core.xml');
    expect(pkg.findRelatedPart('/', REL.extendedProperties)).toBe('/docProps/app.xml');

    const doc = readDocx(bytes);
    const expected = blocks.map((b) =>
      b.type === 'paragraph' && b.headingLevel !== undefined
        ? { ...b, styleId: `Heading${b.headingLevel}` }
        : b,
    );
    expect(withoutSource(doc.blocks)).toEqual(expected);
    expect(doc.coreProperties.title).toBe('Doc');
    expect(doc.coreProperties.creator).toBe('Me');
    expect(doc.coreProperties.created).toMatch(/^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ$/);
  });

  it('writes an empty document', () => {
    expect(readDocx(writeDocx({ blocks: [] })).blocks).toEqual([]);
  });

  it('survives open → save → read', () => {
    const bytes = writeDocx({ blocks: [paragraph('keep me')] });
    const again = OpcPackage.open(bytes).save();
    expect(paragraphText(readDocx(again).blocks[0] as DocxParagraph)).toBe('keep me');
  });
});

describe('docx paragraph, list, picture and page features', () => {
  const png = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 1, 2, 3]);

  it('round-trips paragraph and run properties, links, lists, pictures and page setup', () => {
    const blocks: DocxBlock[] = [
      {
        type: 'paragraph',
        properties: {
          align: 'justify',
          indentLeft: 36,
          indentRight: 18,
          firstLine: 12,
          spaceBefore: 6,
          spaceAfter: 0,
          lineSpacing: { rule: 'auto', value: 1.5 },
          keepNext: true,
          pageBreakBefore: true,
        },
        runs: [
          textRun('struck', { strike: true, vertAlign: 'superscript', highlight: 'yellow' }),
          textRun('shaded', { shading: 'ABCDEF', vertAlign: 'subscript' }),
        ],
      },
      {
        type: 'paragraph',
        properties: { hanging: 18, lineSpacing: { rule: 'exact', value: 14 } },
        runs: [
          { ...textRun('Workdeck'), link: 'https://example.com/a?b=1&c' },
          { ...textRun(' site', { bold: true }), link: 'https://example.com/a?b=1&c' },
          { ...textRun('top'), link: '#top' },
        ],
      },
      {
        type: 'paragraph',
        numbering: { numId: 1, level: 0, format: 'bullet', start: 1 },
        runs: [textRun('one')],
      },
      {
        type: 'paragraph',
        numbering: { numId: 1, level: 1, format: 'lowerLetter', start: 1 },
        runs: [textRun('nested')],
      },
      {
        type: 'paragraph',
        numbering: { numId: 2, level: 0, format: 'decimal', start: 3 },
        runs: [textRun('three')],
      },
      {
        type: 'paragraph',
        runs: [
          {
            properties: {},
            content: [
              {
                type: 'image',
                image: {
                  data: png,
                  contentType: 'image/png',
                  width: 914400,
                  height: 457200,
                  description: 'A logo',
                },
              },
            ],
          },
        ],
      },
      {
        type: 'table',
        columnWidths: [100, 200],
        rows: [
          { header: true, cells: [{ blocks: [paragraph('H1')] }, { blocks: [paragraph('H2')] }] },
          { cells: [{ blocks: [paragraph('a')] }, { blocks: [paragraph('b')] }] },
        ],
      },
    ];
    const section = {
      pageWidth: 842,
      pageHeight: 595,
      orientation: 'landscape' as const,
      margins: { top: 36, right: 36, bottom: 36, left: 36 },
      headerDistance: 20,
      footerDistance: 20,
    };
    const doc = readDocx(writeDocx({ blocks, section }));
    expect(withoutSource(doc.blocks)).toEqual(blocks);
    expect(doc.section).toEqual(section);
  });

  it('resolves numbering formats through abstract numbering and level overrides', () => {
    const numbering =
      `<w:numbering xmlns:w="${W_NS}">` +
      `<w:abstractNum w:abstractNumId="5"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="upperRoman"/></w:lvl></w:abstractNum>` +
      `<w:num w:numId="7"><w:abstractNumId w:val="5"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="4"/></w:lvlOverride></w:num>` +
      `</w:numbering>`;
    const pkg = OpcPackage.open(
      docxOf(
        `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="7"/></w:numPr></w:pPr><w:r><w:t>x</w:t></w:r></w:p>` +
          `<w:p><w:pPr><w:numPr><w:numId w:val="0"/></w:numPr></w:pPr></w:p>`,
      ),
    );
    pkg.writePart('/word/numbering.xml', numbering, CT.docxNumbering);
    pkg.addRelationship('/word/document.xml', REL.numbering, '/word/numbering.xml');
    const doc = readDocx(pkg);
    expect((doc.blocks[0] as DocxParagraph).numbering).toEqual({
      numId: 7,
      level: 0,
      format: 'upperRoman',
      start: 4,
    });
    expect((doc.blocks[1] as DocxParagraph).numbering).toBeUndefined();
  });

  it('writes a default grid when no column widths are given and reads none back', () => {
    const table: DocxTable = {
      type: 'table',
      rows: [{ cells: [{ blocks: [paragraph('a')] }, { blocks: [paragraph('b')] }] }],
    };
    expect(withoutSource(readDocx(writeDocx({ blocks: [table] })).blocks)[0]).toEqual(table);
  });

  it('maps highlight colours to their Word names', () => {
    expect(highlightName('ffff00')).toBe('yellow');
    expect(highlightName('123456')).toBeUndefined();
  });
});

describe('malformed nesting', () => {
  const nested = (depth: number): string =>
    depth === 0
      ? '<w:p><w:r><w:t>core</w:t></w:r></w:p>'
      : `<w:tbl><w:tr><w:tc>${nested(depth - 1)}</w:tc></w:tr></w:tbl>`;

  it('reads tables nested as deep as Word allows', () => {
    expect(readDocx(docxOf(nested(10))).blocks[0]?.type).toBe('table');
  });

  it('refuses absurdly deep tables with a clear error instead of overflowing the stack', () => {
    expect(() => readDocx(docxOf(nested(70)))).toThrow(/nested more than 63 deep/);
  });
});
