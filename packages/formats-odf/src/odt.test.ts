import {
  OoxmlError,
  textRun,
  writeZip,
  type DocxParagraph,
  type DocxTable,
  type DocxWriteInput,
} from '@workdeck/formats-ooxml';
import { describe, expect, it } from 'vitest';
import { readOdt } from './odt-reader';
import { writeOdt } from './odt-writer';
import { MIMETYPES, ODF_XMLNS, toPt } from './package';

const PNG = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 1, 2, 3]);
const enc = (s: string) => new TextEncoder().encode(s);

function sample(): DocxWriteInput {
  const para = (text: string, extra: Partial<DocxParagraph> = {}): DocxParagraph => ({
    type: 'paragraph',
    runs: [textRun(text)],
    ...extra,
  });
  const table: DocxTable = {
    type: 'table',
    columnWidths: [100, 100, 100],
    rows: [
      {
        header: true,
        cells: [
          { blocks: [para('Wide')], gridSpan: 2 },
          { blocks: [para('Tall')], vMerge: 'restart' },
        ],
      },
      {
        cells: [
          { blocks: [para('a')] },
          { blocks: [para('b')] },
          { blocks: [para('')], vMerge: 'continue' },
        ],
      },
    ],
  };
  return {
    coreProperties: { title: 'Plan', creator: 'Ada' },
    section: {
      pageWidth: 595.3,
      pageHeight: 841.9,
      margins: { top: 50, right: 60, bottom: 50, left: 60 },
    },
    header: { text: 'Page {PAGE} of {NUMPAGES}', align: 'right' },
    comments: [{ id: 1, author: 'Bo', date: '2026-01-02T03:04:05Z', text: 'Check this' }],
    footnotes: [{ id: 1, text: 'A note' }],
    blocks: [
      para('Overview', { headingLevel: 1 }),
      {
        type: 'paragraph',
        properties: {
          align: 'center',
          indentLeft: 36,
          firstLine: 18,
          spaceAfter: 6,
          lineSpacing: { rule: 'auto', value: 1.5 },
        },
        runs: [
          {
            properties: { bold: true, italic: true },
            content: [{ type: 'text', text: 'Bold  italic' }],
          },
          {
            properties: { underline: 'single', fontSize: 14, font: 'Georgia', color: 'FF0000' },
            content: [{ type: 'text', text: ' red' }],
            comments: [1],
          },
          {
            properties: { vertAlign: 'superscript' },
            content: [
              { type: 'tab' },
              { type: 'text', text: '2' },
              { type: 'break', kind: 'line' },
            ],
            comments: [1],
          },
          { properties: {}, content: [{ type: 'footnote', id: 1 }] },
          {
            properties: {},
            content: [{ type: 'text', text: 'site' }],
            link: 'https://example.com/',
          },
        ],
      },
      para('one', { numbering: { numId: 1, level: 0, format: 'decimal' } }),
      para('one.a', { numbering: { numId: 1, level: 1, format: 'lowerLetter' } }),
      para('two', { numbering: { numId: 1, level: 0, format: 'decimal' } }),
      para('dot', { numbering: { numId: 2, level: 0, format: 'bullet' } }),
      table,
      {
        type: 'paragraph',
        runs: [
          {
            properties: {},
            content: [
              {
                type: 'image',
                image: {
                  data: PNG,
                  contentType: 'image/png',
                  width: 914400,
                  height: 457200,
                  description: 'Logo',
                },
              },
            ],
          },
        ],
      },
      para('Quoted', { styleId: 'Quote' }),
    ],
  };
}

describe('writeOdt / readOdt', () => {
  it('stores the mimetype first and uncompressed', () => {
    const bytes = writeOdt(sample());
    const text = new TextDecoder().decode(bytes.subarray(30, 30 + 8 + MIMETYPES.odt.length));
    expect(text).toBe(`mimetype${MIMETYPES.odt}`);
  });

  it('round-trips headings, run formatting, paragraphs, lists, tables, notes and pictures', () => {
    const doc = readOdt(writeOdt(sample()));
    expect(doc.coreProperties).toMatchObject({ title: 'Plan', creator: 'Ada' });
    expect(doc.section).toMatchObject({
      pageWidth: 595.3,
      pageHeight: 841.9,
      margins: { left: 60, top: 50 },
    });
    expect(doc.header).toEqual({ text: 'Page {PAGE} of {NUMPAGES}', align: 'right' });

    const [heading, body, one, oneA, two, dot, table, picture, quote] = doc.blocks as [
      DocxParagraph,
      DocxParagraph,
      DocxParagraph,
      DocxParagraph,
      DocxParagraph,
      DocxParagraph,
      DocxTable,
      DocxParagraph,
      DocxParagraph,
    ];
    expect(heading).toMatchObject({ headingLevel: 1 });
    expect(heading.runs.map((r) => r.content)).toEqual([[{ type: 'text', text: 'Overview' }]]);
    expect(body.properties).toEqual({
      align: 'center',
      indentLeft: 36,
      firstLine: 18,
      spaceAfter: 6,
      lineSpacing: { rule: 'auto', value: 1.5 },
    });
    const runs = body.runs;
    expect(runs[0]).toMatchObject({ properties: { bold: true, italic: true } });
    expect(runs.slice(0, 3).flatMap((r) => r.content)).toEqual([
      { type: 'text', text: 'Bold ' },
      { type: 'text', text: ' ' },
      { type: 'text', text: 'italic' },
    ]);
    expect(runs[0]!.properties).toEqual({ bold: true, italic: true });
    const red = runs.find((r) => r.content.some((c) => c.type === 'text' && c.text === ' red'))!;
    expect(red.properties).toMatchObject({
      underline: 'single',
      fontSize: 14,
      font: 'Georgia',
      color: 'FF0000',
    });
    expect(red.comments).toEqual([1]);
    expect(doc.comments).toEqual([
      { id: 1, author: 'Bo', date: '2026-01-02T03:04:05', text: 'Check this' },
    ]);
    expect(
      runs.some((r) => r.properties.vertAlign === 'superscript' && r.content[0]?.type === 'tab'),
    ).toBe(true);
    expect(runs.find((r) => r.content[0]?.type === 'footnote')!.content).toEqual([
      { type: 'footnote', id: 1 },
    ]);
    expect(doc.footnotes).toEqual([{ id: 1, text: 'A note' }]);
    expect(runs.find((r) => r.link)).toMatchObject({ link: 'https://example.com/' });

    expect([one, oneA, two].map((p) => p.numbering)).toEqual([
      { numId: 1, level: 0, format: 'decimal' },
      { numId: 1, level: 1, format: 'lowerLetter' },
      { numId: 1, level: 0, format: 'decimal' },
    ]);
    expect(dot.numbering).toEqual({ numId: 2, level: 0, format: 'bullet' });

    expect(table.columnWidths).toEqual([100, 100, 100]);
    expect(table.rows[0]).toMatchObject({ header: true });
    expect(table.rows[0]!.cells.map((c) => [c.gridSpan, c.vMerge])).toEqual([
      [2, undefined],
      [undefined, 'restart'],
    ]);
    expect(table.rows[1]!.cells.map((c) => c.vMerge)).toEqual([undefined, undefined, 'continue']);

    const image = picture.runs[0]!.content[0]!;
    expect(image).toMatchObject({
      type: 'image',
      image: { contentType: 'image/png', width: 914400, height: 457200, description: 'Logo' },
    });
    expect(image.type === 'image' && image.image.data).toEqual(PNG);
    expect(quote.styleId).toBe('Quote');
  });

  it('writes an empty document as one empty paragraph and leaves deletions out', () => {
    expect(readOdt(writeOdt({ blocks: [] })).blocks).toEqual([{ type: 'paragraph', runs: [] }]);
    const doc = readOdt(
      writeOdt({
        blocks: [
          {
            type: 'paragraph',
            runs: [
              { properties: {}, content: [{ type: 'text', text: 'kept' }] },
              {
                properties: {},
                content: [{ type: 'text', text: 'gone' }],
                revision: { kind: 'delete', author: 'A' },
              },
            ],
          },
        ],
      }),
    );
    expect((doc.blocks[0] as DocxParagraph).runs.map((r) => r.content)).toEqual([
      [{ type: 'text', text: 'kept' }],
    ]);
  });
});

/** An .odt written by hand the way LibreOffice writes one. */
function libreOffice(
  content: string,
  styles = '',
  extra: Record<string, Uint8Array> = {},
): Uint8Array {
  const ns = Object.entries(ODF_XMLNS)
    .map(([k, v]) => `${k}="${v}"`)
    .join(' ');
  return writeZip([
    { name: 'mimetype', data: enc(MIMETYPES.odt) },
    {
      name: 'content.xml',
      data: enc(
        `<?xml version="1.0"?><office:document-content ${ns}>${content}</office:document-content>`,
      ),
    },
    {
      name: 'styles.xml',
      data: enc(
        `<?xml version="1.0"?><office:document-styles ${ns}>${styles}</office:document-styles>`,
      ),
    },
    ...Object.entries(extra).map(([name, data]) => ({ name, data })),
  ]);
}

describe('readOdt on LibreOffice files', () => {
  it('inherits styles, keeps fonts and reads spaces, lists, covered cells and annotations', () => {
    const styles =
      '<office:font-face-decls><style:font-face style:name="Liberation Serif" svg:font-family="&apos;Liberation Serif&apos;"/></office:font-face-decls>' +
      '<office:styles>' +
      '<style:default-style style:family="paragraph"><style:text-properties style:font-name="Liberation Serif" fo:font-size="12pt"/></style:default-style>' +
      '<style:style style:name="Standard" style:family="paragraph"/>' +
      '<style:style style:name="Heading_20_2" style:family="paragraph" style:parent-style-name="Standard" style:default-outline-level="2"><style:text-properties fo:font-size="130%" fo:font-weight="bold"/></style:style>' +
      '<style:style style:name="Strong" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style>' +
      '<text:list-style style:name="Numbering_20_123"><text:list-level-style-number text:level="1" style:num-format="i" text:start-value="3"/></text:list-style>' +
      '</office:styles>' +
      '<office:automatic-styles><style:page-layout style:name="pm1"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" fo:margin-top="2cm" fo:margin-bottom="2cm" fo:margin-left="2.5cm" fo:margin-right="2.5cm"/></style:page-layout>' +
      '<style:style style:name="MP1" style:family="paragraph"><style:paragraph-properties fo:text-align="center"/></style:style></office:automatic-styles>' +
      '<office:master-styles><style:master-page style:name="Standard" style:page-layout-name="pm1"><style:footer><text:p text:style-name="MP1"><text:page-number>1</text:page-number></text:p></style:footer></style:master-page></office:master-styles>';
    const content =
      '<office:automatic-styles><style:style style:name="P1" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:text-align="end" fo:line-height="115%"/><style:text-properties fo:color="#336699"/></style:style>' +
      '<style:style style:name="T1" style:family="text"><style:text-properties style:text-position="sub 58%"/></style:style></office:automatic-styles>' +
      '<office:body><office:text>' +
      '<text:h text:style-name="Heading_20_2" text:outline-level="2">Intro</text:h>' +
      '<text:p text:style-name="P1">a<text:s text:c="3"/>b <text:span text:style-name="Strong">bold</text:span><text:span text:style-name="T1">2</text:span>' +
      '<office:annotation office:name="c1"><dc:creator>Ann</dc:creator><text:p>Why?</text:p></office:annotation>noted<office:annotation-end office:name="c1"/> after<text:note text:note-class="footnote"><text:note-citation>1</text:note-citation><text:note-body><text:p>Foot</text:p></text:note-body></text:note></text:p>' +
      '<text:list text:style-name="Numbering_20_123"><text:list-item><text:p>third</text:p></text:list-item></text:list>' +
      '<table:table><table:table-column table:number-columns-repeated="2"/><table:table-row><table:table-cell table:number-rows-spanned="2"><text:p>x</text:p></table:table-cell><table:table-cell><text:p>y</text:p></table:table-cell></table:table-row>' +
      '<table:table-row><table:covered-table-cell/><table:table-cell><text:p>z</text:p></table:table-cell></table:table-row></table:table>' +
      '<text:section><text:p>in section</text:p></text:section>' +
      '<text:p><draw:frame svg:width="2cm" svg:height="1cm"><draw:image xlink:href="Pictures/p.png"/></draw:frame></text:p>' +
      '</office:text></office:body>';
    const doc = readOdt(libreOffice(content, styles, { 'Pictures/p.png': PNG }));
    const [h, p, item, table, section, pic] = doc.blocks as [
      DocxParagraph,
      DocxParagraph,
      DocxParagraph,
      DocxTable,
      DocxParagraph,
      DocxParagraph,
    ];
    expect(h.headingLevel).toBe(2);
    // Heading text keeps Writer's heading look: the common style's 130% size is not copied.
    expect(h.runs[0]!.properties).toEqual({});
    expect(p.properties).toEqual({ align: 'right', lineSpacing: { rule: 'auto', value: 1.15 } });
    expect(p.runs[0]!.properties).toEqual({
      font: 'Liberation Serif',
      fontSize: 12,
      color: '336699',
    });
    expect(
      p.runs
        .map((r) => r.content.map((c) => (c.type === 'text' ? c.text : c.type)).join(''))
        .join(''),
    ).toBe('a   b bold2noted afterfootnote');
    expect(
      p.runs.find((r) => r.content[0]?.type === 'text' && r.content[0].text === 'bold')!.properties
        .bold,
    ).toBe(true);
    expect(
      p.runs.find((r) => r.content[0]?.type === 'text' && r.content[0].text === '2')!.properties
        .vertAlign,
    ).toBe('subscript');
    expect(p.runs.filter((r) => r.comments).map((r) => r.content)).toEqual([
      [{ type: 'text', text: 'noted' }],
    ]);
    expect(doc.comments).toEqual([{ id: 1, author: 'Ann', text: 'Why?' }]);
    expect(doc.footnotes).toEqual([{ id: 1, text: 'Foot' }]);
    expect(item.numbering).toEqual({ numId: 1, level: 0, format: 'lowerRoman', start: 3 });
    expect(table.rows.map((r) => r.cells.map((c) => c.vMerge))).toEqual([
      ['restart', undefined],
      ['continue', undefined],
    ]);
    expect(section.runs[0]!.content).toEqual([{ type: 'text', text: 'in section' }]);
    expect(pic.runs[0]!.content[0]).toMatchObject({
      image: { width: Math.round(toPt('2cm')! * 12700) },
    });
    expect(doc.section).toMatchObject({
      pageWidth: toPt('21cm'),
      margins: { left: toPt('2.5cm') },
    });
    expect(doc.footer).toEqual({ text: '{PAGE}', align: 'center' });
  });

  it('rejects files that are not text documents', () => {
    expect(() => readOdt(enc('plain text'))).toThrow(OoxmlError);
    const sheet = writeZip([
      { name: 'mimetype', data: enc(MIMETYPES.ods) },
      { name: 'content.xml', data: enc('<office:document-content/>') },
    ]);
    expect(() => readOdt(sheet)).toThrow(/Expected/);
    const empty = writeZip([{ name: 'mimetype', data: enc(MIMETYPES.odt) }]);
    expect(() => readOdt(empty)).toThrow(/content\.xml/);
  });

  it('converts ODF lengths', () => {
    expect(toPt('1in')).toBe(72);
    expect(toPt('2.54cm')).toBeCloseTo(72);
    expect(toPt('10mm')).toBeCloseTo(28.35, 1);
    expect(toPt('12')).toBe(12);
    expect(toPt('50%')).toBeUndefined();
    expect(toPt(undefined)).toBeUndefined();
  });
});
