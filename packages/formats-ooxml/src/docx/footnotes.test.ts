import { describe, expect, it } from 'vitest';
import { CT } from '../namespaces';
import { OpcPackage } from '../opc';
import { contentTypes, R_TYPE, rels, XML_DECL, zipOf } from '../test-fixtures';
import { paragraphText, type DocxParagraph, type DocxRun } from './model';
import { readDocx } from './reader';
import { patchDocx, writeDocx } from './writer';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

const SEPARATORS =
  `<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>` +
  `<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>`;
const note = (id: number, text: string) =>
  `<w:footnote w:id="${id}"><w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> ${text}</w:t></w:r></w:p></w:footnote>`;
const ref = (id: number) => `<w:r><w:footnoteReference w:id="${id}"/></w:r>`;

function docx(body: string, footnotes: string): Uint8Array {
  return zipOf({
    '[Content_Types].xml': contentTypes({
      '/word/document.xml': CT.docxMain,
      '/word/footnotes.xml': CT.docxFootnotes,
    }),
    '_rels/.rels': rels([['rId1', R_TYPE + 'officeDocument', 'word/document.xml']]),
    'word/document.xml': `${XML_DECL}<w:document xmlns:w="${W_NS}"><w:body>${body}</w:body></w:document>`,
    'word/_rels/document.xml.rels': rels([['rId4', R_TYPE + 'footnotes', 'footnotes.xml']]),
    'word/footnotes.xml': `${XML_DECL}<w:footnotes xmlns:w="${W_NS}">${footnotes}</w:footnotes>`,
  });
}

const text = (bytes: Uint8Array, part: string) =>
  new TextDecoder().decode(OpcPackage.open(bytes).readPart(part));
const noteRun = (id: number): DocxRun => ({ properties: {}, content: [{ type: 'footnote', id }] });

describe('footnotes', () => {
  it('reads references and note text, skipping separators', () => {
    const doc = readDocx(
      docx(
        `<w:p><w:r><w:t>Claim</w:t></w:r>${ref(1)}</w:p>`,
        SEPARATORS + note(1, 'Source, p. 4') + note(2, 'Two</w:t></w:r></w:p><w:p><w:r><w:t>lines'),
      ),
    );
    expect(doc.footnotes).toEqual([
      { id: 1, text: 'Source, p. 4' },
      { id: 2, text: 'Two\nlines' },
    ]);
    const p = doc.blocks[0] as DocxParagraph;
    expect(p.runs[1]!.content).toEqual([{ type: 'footnote', id: 1 }]);
    expect(paragraphText(p)).toBe('Claim');
  });

  it('ignores references and notes without a numeric id', () => {
    const doc = readDocx(
      docx(`<w:p><w:r><w:footnoteReference/></w:r></w:p>`, `<w:footnote><w:p/></w:footnote>`),
    );
    expect(doc.footnotes).toEqual([]);
    expect((doc.blocks[0] as DocxParagraph).runs[0]!.content).toEqual([]);
  });

  it('writes notes with separators and reads them back', () => {
    const bytes = writeDocx({
      blocks: [{ type: 'paragraph', runs: [noteRun(1)] }],
      footnotes: [{ id: 1, text: ' padded\nsecond' }],
    });
    expect(readDocx(bytes).footnotes).toEqual([{ id: 1, text: ' padded\nsecond' }]);
    const xml = text(bytes, '/word/footnotes.xml');
    expect(xml).toContain('w:type="separator"');
    expect(text(bytes, '/word/document.xml')).toContain('<w:footnoteReference w:id="1"/>');
    expect(text(bytes, '/word/styles.xml')).toContain('w:styleId="FootnoteText"');
  });

  it('writes no footnotes part when there are none', () => {
    expect(OpcPackage.open(writeDocx({ blocks: [] })).hasPart('/word/footnotes.xml')).toBe(false);
  });

  it('patches: keeps the part when unchanged, else keeps separators and unchanged notes', () => {
    const before = docx(
      `<w:p>${ref(1)}${ref(2)}</w:p>`,
      SEPARATORS + note(1, 'One') + note(2, 'Two'),
    );
    const read = readDocx(before);
    const same = patchDocx(before, {
      blocks: [{ type: 'raw', source: 0 }],
      footnotes: read.footnotes!,
    });
    expect(text(same, '/word/footnotes.xml')).toBe(text(before, '/word/footnotes.xml'));

    const after = patchDocx(before, {
      blocks: [{ type: 'paragraph', runs: [noteRun(1), noteRun(3)] }],
      footnotes: [
        { id: 1, text: 'One' },
        { id: 3, text: 'Three' },
      ],
    });
    const xml = text(after, '/word/footnotes.xml');
    expect(xml).toContain('w:type="continuationSeparator"');
    expect(xml).toContain('<w:t xml:space="preserve"> One</w:t>');
    expect(xml).not.toContain('Two');
    expect(readDocx(after).footnotes).toEqual([
      { id: 1, text: 'One' },
      { id: 3, text: 'Three' },
    ]);
  });

  it('patches a footnotes part into a document without one', () => {
    const before = writeDocx({ blocks: [{ type: 'paragraph', runs: [] }] });
    const after = patchDocx(before, {
      blocks: [{ type: 'paragraph', runs: [noteRun(1)] }],
      footnotes: [{ id: 1, text: 'New' }],
    });
    expect(readDocx(after).footnotes).toEqual([{ id: 1, text: 'New' }]);
    const none = patchDocx(before, { blocks: [], footnotes: [] });
    expect(OpcPackage.open(none).hasPart('/word/footnotes.xml')).toBe(false);
  });
});
