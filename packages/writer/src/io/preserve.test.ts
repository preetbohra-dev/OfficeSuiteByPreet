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
    const broken = { ...loaded.original!, fingerprints: new Map<number, string>() };
    const saved = docToDocx(loaded.doc, {}, broken);
    // Nothing matches, so every block is regenerated, but other parts are still kept.
    expect(text(saved, '/word/header1.xml')).toBe(HEADER);
    expect(readDocx(saved).blocks).toHaveLength(4);
  });
});
