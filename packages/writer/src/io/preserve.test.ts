import {
  OpcPackage,
  paragraph,
  readDocx,
  writeDocx,
  type DocxParagraph,
} from '@workdeck/formats-ooxml';
import type { Node } from 'prosemirror-model';
import { describe, expect, it } from 'vitest';
import { schema } from '../schema';
import { docToDocx, docxToDoc } from './docx';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const HEADER = `<?xml version="1.0" encoding="UTF-8"?><w:hdr xmlns:w="${W}"><w:p><w:r><w:t>Header text</w:t></w:r></w:p></w:hdr>`;

/** A Word file with parts Writer doesn't model: a header and a field inside paragraph two. */
function wordFile(): Uint8Array {
  const pkg = OpcPackage.open(
    writeDocx({
      blocks: [
        paragraph('First'),
        paragraph('Second'),
        { ...paragraph('Item one'), numbering: { numId: 1, level: 0, format: 'decimal' } },
        { ...paragraph('Item two'), numbering: { numId: 1, level: 0, format: 'decimal' } },
      ],
    }),
  );
  pkg.writePart(
    '/word/header1.xml',
    HEADER,
    'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml',
  );
  pkg.addRelationship(
    '/word/document.xml',
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header',
    '/word/header1.xml',
  );
  const docXml = new TextDecoder().decode(pkg.readPart('/word/document.xml'));
  // A simple field Writer reads as plain text but cannot write back.
  pkg.writePart(
    '/word/document.xml',
    docXml.replace(
      '<w:t>Second</w:t></w:r>',
      '<w:t>Second</w:t></w:r><w:fldSimple w:instr=" DATE "><w:r><w:t>1/1/2026</w:t></w:r></w:fldSimple>',
    ),
  );
  return pkg.save();
}

const text = (bytes: Uint8Array, part: string) =>
  new TextDecoder().decode(OpcPackage.open(bytes).readPart(part));

/** Replaces the text of the n-th top-level block. */
function retype(doc: Node, index: number, value: string): Node {
  const nodes: Node[] = [];
  doc.forEach((child, _offset, i) =>
    nodes.push(i === index ? child.type.create(child.attrs, schema.text(value)) : child),
  );
  return doc.type.create(doc.attrs, nodes);
}

describe('saving an opened .docx', () => {
  it('keeps unknown parts and unchanged paragraphs exactly', () => {
    const bytes = wordFile();
    const loaded = docxToDoc(bytes);
    const edited = retype(loaded.doc, 0, 'First, edited');
    const saved = docToDocx(edited, loaded.coreProperties, loaded.original);

    expect(text(saved, '/word/header1.xml')).toBe(HEADER);
    const xml = text(saved, '/word/document.xml');
    // The untouched paragraph keeps its field; the edited one is regenerated.
    expect(xml).toContain('<w:fldSimple w:instr=" DATE ">');
    expect(xml).toContain('First, edited');
    expect(xml).not.toContain('>First<');
  });

  it('keeps the original list when an item is edited', () => {
    const loaded = docxToDoc(wordFile());
    let list: Node | undefined;
    loaded.doc.forEach((child) => {
      if (child.type.name === 'ordered_list') list = child;
    });
    expect(list?.attrs.numId).toBe(1);
    // Edit the second list item's text.
    const items: Node[] = [];
    list!.forEach((item, _o, i) =>
      items.push(
        i === 1
          ? item.type.create(
              item.attrs,
              schema.nodes.paragraph!.create(null, schema.text('Item 2')),
            )
          : item,
      ),
    );
    const nodes: Node[] = [];
    loaded.doc.forEach((child) =>
      nodes.push(child === list ? list!.type.create(list!.attrs, items) : child),
    );
    const saved = docToDocx(loaded.doc.type.create(loaded.doc.attrs, nodes), {}, loaded.original);

    const blocks = readDocx(saved).blocks as DocxParagraph[];
    const numbered = blocks.filter((b) => b.numbering);
    expect(numbered.map((b) => b.numbering!.numId)).toEqual([1, 1]);
    expect(numbered.map((b) => b.runs[0]?.content[0])).toEqual([
      { type: 'text', text: 'Item one' },
      { type: 'text', text: 'Item 2' },
    ]);
  });

  it('writes a fresh file when nothing was opened, and copies never keep a stale source', () => {
    const loaded = docxToDoc(wordFile());
    // Duplicating a paragraph with the same source writes the original twice, unchanged.
    const first = loaded.doc.child(0);
    const doubled = loaded.doc.type.create(loaded.doc.attrs, [first, first]);
    const blocks = readDocx(docToDocx(doubled, {}, loaded.original)).blocks as DocxParagraph[];
    expect(blocks.map((b) => b.runs[0]?.content[0])).toEqual([
      { type: 'text', text: 'First' },
      { type: 'text', text: 'First' },
    ]);
    // Without an original the header is not invented.
    const fresh = docToDocx(loaded.doc, {});
    expect(OpcPackage.open(fresh).hasPart('/word/header1.xml')).toBe(false);
  });

  it('does not fail on a damaged original; it falls back to the edited content', () => {
    const loaded = docxToDoc(wordFile());
    const broken = { ...loaded.original!, fingerprints: new Map<number, string[]>() };
    const saved = docToDocx(loaded.doc, {}, broken);
    // Nothing matches, so every block is regenerated, but other parts are still kept.
    expect(text(saved, '/word/header1.xml')).toBe(HEADER);
    expect(readDocx(saved).blocks).toHaveLength(4);
  });
});

describe('saving content controls and page breaks', () => {
  const SDT =
    '<w:sdt><w:sdtPr><w:tag w:val="client"/></w:sdtPr><w:sdtContent>' +
    '<w:p><w:r><w:t>Name</w:t></w:r></w:p><w:p><w:r><w:t>Address</w:t></w:r></w:p>' +
    '</w:sdtContent></w:sdt>';
  const BREAK =
    '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Before</w:t><w:br w:type="page"/><w:t>After</w:t></w:r></w:p>';

  function fileWith(body: string): Uint8Array {
    const pkg = OpcPackage.open(writeDocx({ blocks: [paragraph('x')] }));
    const xml = new TextDecoder().decode(pkg.readPart('/word/document.xml'));
    pkg.writePart(
      '/word/document.xml',
      xml.replace(/<w:body>.*<w:sectPr/s, `<w:body>${body}<w:sectPr`),
    );
    return pkg.save();
  }

  it('keeps an untouched content control and a paragraph with a page break exactly', () => {
    const loaded = docxToDoc(fileWith(SDT + BREAK));
    const xml = text(docToDocx(loaded.doc, {}, loaded.original), '/word/document.xml');
    expect(xml).toContain('<w:tag w:val="client"/>');
    // One paragraph with the break inside it, still bold, not split into three blocks.
    expect(xml).toContain(BREAK);
    expect(xml.match(/<w:p>/g)).toHaveLength(3);
  });

  it('regenerates a content control when one of its paragraphs is edited', () => {
    const loaded = docxToDoc(fileWith(SDT));
    const saved = docToDocx(retype(loaded.doc, 1, 'New address'), {}, loaded.original);
    const blocks = readDocx(saved).blocks as DocxParagraph[];
    expect(blocks.map((b) => b.runs[0]?.content[0])).toEqual([
      { type: 'text', text: 'Name' },
      { type: 'text', text: 'New address' },
    ]);
  });
});

describe('headers and footers', () => {
  const LOGO_HEADER = `<?xml version="1.0" encoding="UTF-8"?><w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:drawing/><w:t>ACME</w:t></w:r></w:p></w:hdr>`;

  function withLogoHeader(): Uint8Array {
    const pkg = OpcPackage.open(writeDocx({ blocks: [paragraph('Body')], header: { text: 'x' } }));
    pkg.writePart('/word/header1.xml', LOGO_HEADER);
    return pkg.save();
  }

  it('loads them as document attributes and leaves an unedited one untouched', () => {
    const loaded = docxToDoc(withLogoHeader());
    expect(loaded.doc.attrs.header).toEqual({ text: 'ACME', complex: true });
    const saved = docToDocx(loaded.doc, {}, loaded.original);
    expect(text(saved, '/word/header1.xml')).toBe(LOGO_HEADER);
  });

  it('writes an edited header as a new part and the document points at it', () => {
    const loaded = docxToDoc(withLogoHeader());
    const doc = loaded.doc.type.create(
      { ...loaded.doc.attrs, header: { text: 'New title', align: 'center' } },
      loaded.doc.content,
    );
    expect(readDocx(docToDocx(doc, {}, loaded.original)).header).toEqual({
      text: 'New title',
      align: 'center',
    });
  });

  it('gives a new document a footer with page numbers', () => {
    const fresh = docxToDoc(writeDocx({ blocks: [paragraph('Body')] })).doc;
    const doc = fresh.type.create(
      { ...fresh.attrs, footer: { text: 'Page {PAGE} of {NUMPAGES}', align: 'center' } },
      fresh.content,
    );
    expect(readDocx(docToDocx(doc, {})).footer).toEqual({
      text: 'Page {PAGE} of {NUMPAGES}',
      align: 'center',
    });
  });
});

describe('table of contents in .docx', () => {
  it('writes entries with a right-aligned dot leader to the page number', () => {
    const fresh = docxToDoc(writeDocx({ blocks: [paragraph('x')] })).doc;
    const toc = schema.nodes.toc!.create(null, [
      schema.nodes.paragraph!.create({ style: 'TOC2' }, [
        schema.text('Results'),
        schema.text('7', [schema.marks.toc_page!.create()]),
      ]),
    ]);
    const blocks = readDocx(docToDocx(fresh.type.create(fresh.attrs, [toc]), {}))
      .blocks as DocxParagraph[];
    expect(blocks[0]!.styleId).toBe('TOC2');
    expect(blocks[0]!.properties?.tabs).toEqual([{ pos: 468, align: 'right', leader: 'dot' }]);
    expect(blocks[0]!.runs.flatMap((r) => r.content)).toEqual([
      { type: 'text', text: 'Results' },
      { type: 'tab' },
      { type: 'text', text: '7' },
    ]);
  });
});
