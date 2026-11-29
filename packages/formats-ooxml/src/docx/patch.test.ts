import { describe, expect, it } from 'vitest';
import { CT } from '../namespaces';
import { OpcPackage } from '../opc';
import { contentTypes, R_TYPE, rels, XML_DECL, zipOf } from '../test-fixtures';
import { serializeXml } from '../xml';
import { paragraph, type DocxParagraph } from './model';
import { readDocx } from './reader';
import { patchDocx, writeDocx } from './writer';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const HEADER = `${XML_DECL}<w:hdr xmlns:w="${W_NS}"><w:p><w:r><w:t>Company header</w:t></w:r></w:p></w:hdr>`;
const COMMENTS = `${XML_DECL}<w:comments xmlns:w="${W_NS}"><w:comment w:id="0" w:author="Ada"><w:p><w:r><w:t>Check this</w:t></w:r></w:p></w:comment></w:comments>`;

// A document with things Writer does not model: a header, a comment anchored in the first
// paragraph, a body-level bookmark, an existing numbered list and a header reference.
const BODY =
  `<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>Intro</w:t></w:r><w:commentRangeEnd w:id="0"/>` +
  `<w:r><w:commentReference w:id="0"/></w:r></w:p>` +
  `<w:bookmarkStart w:id="7" w:name="Middle"/>` +
  `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>` +
  `<w:p><w:r><w:t>Outro</w:t></w:r></w:p>` +
  `<w:sectPr><w:headerReference w:type="default" r:id="rId9"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>`;

const NUMBERING =
  `${XML_DECL}<w:numbering xmlns:w="${W_NS}">` +
  `<w:abstractNum w:abstractNumId="4"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/></w:lvl></w:abstractNum>` +
  `<w:num w:numId="3"><w:abstractNumId w:val="4"/></w:num></w:numbering>`;

function original(): Uint8Array {
  return zipOf({
    '[Content_Types].xml': contentTypes({
      '/word/document.xml': CT.docxMain,
      '/word/styles.xml': CT.docxStyles,
      '/word/numbering.xml': CT.docxNumbering,
      '/word/header1.xml':
        'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml',
      '/word/comments.xml':
        'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml',
    }),
    '_rels/.rels': rels([['rId1', R_TYPE + 'officeDocument', 'word/document.xml']]),
    'word/document.xml': `${XML_DECL}<w:document xmlns:w="${W_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>${BODY}</w:body></w:document>`,
    'word/_rels/document.xml.rels': rels([
      ['rId1', R_TYPE + 'styles', 'styles.xml'],
      ['rId2', R_TYPE + 'numbering', 'numbering.xml'],
      ['rId9', R_TYPE + 'header', 'header1.xml'],
      ['rId10', R_TYPE + 'comments', 'comments.xml'],
    ]),
    'word/styles.xml': `${XML_DECL}<w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`,
    'word/numbering.xml': NUMBERING,
    'word/header1.xml': HEADER,
    'word/comments.xml': COMMENTS,
  });
}

const text = (bytes: Uint8Array, part: string) =>
  new TextDecoder().decode(OpcPackage.open(bytes).readPart(part));

describe('readDocx sources', () => {
  it('records the body index of direct paragraphs and tables only', () => {
    const doc = readDocx(original());
    expect(doc.blocks.map((b) => b.source)).toEqual([0, 2, 3]);
  });
});

describe('patchDocx', () => {
  it('keeps unchanged blocks and every other part byte for byte', () => {
    const before = original();
    const blocks = readDocx(before).blocks.map((b) => ({
      type: 'raw' as const,
      source: b.source!,
    }));
    const after = patchDocx(before, { blocks });
    expect(text(after, '/word/header1.xml')).toBe(HEADER);
    expect(text(after, '/word/comments.xml')).toBe(COMMENTS);
    expect(text(after, '/word/numbering.xml')).toBe(NUMBERING);
    const document = text(after, '/word/document.xml');
    expect(document).toContain('<w:commentRangeStart w:id="0"/>');
    expect(document).toContain('<w:bookmarkStart w:id="7" w:name="Middle"/>');
    expect(document).toContain('<w:headerReference w:type="default" r:id="rId9"/>');
    expect(document.indexOf('Intro')).toBeLessThan(document.indexOf('Middle'));
    expect(document.indexOf('Middle')).toBeLessThan(document.indexOf('Item'));
  });

  it('regenerates changed blocks, drops deleted ones and adds new lists after existing ones', () => {
    const before = original();
    const changed: DocxParagraph = {
      ...paragraph('Intro, rewritten'),
      numbering: { numId: 1, level: 0, format: 'bullet' },
    };
    const after = patchDocx(before, {
      blocks: [changed, { type: 'raw', source: 2 }],
      section: {
        pageWidth: 595,
        pageHeight: 842,
        margins: { top: 36, right: 36, bottom: 36, left: 36 },
      },
    });
    const doc = readDocx(after);
    expect(doc.blocks.map((b) => (b as DocxParagraph).runs[0]?.content[0])).toEqual([
      { type: 'text', text: 'Intro, rewritten' },
      { type: 'text', text: 'Item' },
    ]);
    // The new list must not reuse numId 3 or abstractNumId 4, which the document already uses.
    const first = doc.blocks[0] as DocxParagraph;
    expect(first.numbering?.numId).toBe(4);
    expect(first.numbering?.format).toBe('bullet');
    expect((doc.blocks[1] as DocxParagraph).numbering?.format).toBe('decimal');
    const numbering = text(after, '/word/numbering.xml');
    expect(numbering).toContain('w:abstractNumId="5"');
    expect(numbering.indexOf('<w:abstractNum w:abstractNumId="5"')).toBeLessThan(
      numbering.indexOf('<w:num '),
    );
    // Page setup changes, header reference and header distance stay.
    expect(doc.section?.pageWidth).toBe(595);
    const document = text(after, '/word/document.xml');
    expect(document).toContain('w:header="708"');
    expect(document).toContain('<w:headerReference');
    expect(document).not.toContain('Outro');
  });

  it('adds missing built-in styles without touching existing ones', () => {
    const after = patchDocx(original(), {
      blocks: [{ ...paragraph('Heading'), styleId: 'Heading1' }],
    });
    const styles = text(after, '/word/styles.xml');
    expect(styles.match(/w:styleId="Normal"/g)).toHaveLength(1);
    expect(styles).toContain('w:styleId="Heading1"');
  });

  it('gives new pictures names that do not overwrite existing media', () => {
    const pkg = OpcPackage.open(original());
    pkg.writePart('/word/media/image1.png', new Uint8Array([1, 2, 3]), 'image/png');
    const png = new Uint8Array([0x89, 0x50, 0x4e, 0x47]);
    const after = OpcPackage.open(
      patchDocx(pkg, {
        blocks: [
          {
            type: 'paragraph',
            runs: [
              {
                properties: {},
                content: [
                  {
                    type: 'image',
                    image: { data: png, contentType: 'image/png', width: 12700, height: 12700 },
                  },
                ],
              },
            ],
          },
        ],
      }),
    );
    expect([...after.readPart('/word/media/image1.png')]).toEqual([1, 2, 3]);
    expect(after.hasPart('/word/media/image2.png')).toBe(true);
  });

  it('ignores raw blocks that point nowhere instead of failing', () => {
    const after = patchDocx(original(), { blocks: [{ type: 'raw', source: 999 }] });
    expect(readDocx(after).blocks).toEqual([]);
  });

  it('rejects packages that are not word-processing documents', () => {
    const notWord = zipOf({
      '[Content_Types].xml': contentTypes({}),
      '_rels/.rels': rels([]),
    });
    expect(() => patchDocx(notWord, { blocks: [] })).toThrow();
  });

  it('round-trips a Workdeck-written file through patching', () => {
    const before = writeDocx({ blocks: [paragraph('one'), paragraph('two')] });
    const read = readDocx(before);
    const after = patchDocx(before, {
      blocks: [{ type: 'raw', source: read.blocks[1]!.source! }, paragraph('three')],
    });
    expect(readDocx(after).blocks.map((b) => (b as DocxParagraph).runs[0]?.content[0])).toEqual([
      { type: 'text', text: 'two' },
      { type: 'text', text: 'three' },
    ]);
    expect(serializeXml(OpcPackage.open(after).readXml('/word/document.xml'))).toContain('two');
  });
});
