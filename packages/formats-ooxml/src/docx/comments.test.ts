import { describe, expect, it } from 'vitest';
import { CT } from '../namespaces';
import { OpcPackage } from '../opc';
import { contentTypes, R_TYPE, rels, XML_DECL, zipOf } from '../test-fixtures';
import type { DocxComment } from './comments';
import { paragraph, type DocxParagraph, type DocxTable } from './model';
import { readDocx } from './reader';
import { patchDocx, writeDocx } from './writer';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

function docx(body: string, comments?: string): Uint8Array {
  const types: Record<string, string> = { '/word/document.xml': CT.docxMain };
  const docRels: [string, string, string][] = [];
  const files: Record<string, string> = {};
  if (comments !== undefined) {
    types['/word/comments.xml'] = CT.docxComments;
    docRels.push(['rId5', R_TYPE + 'comments', 'comments.xml']);
    files['word/comments.xml'] =
      `${XML_DECL}<w:comments xmlns:w="${W_NS}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">${comments}</w:comments>`;
  }
  return zipOf({
    '[Content_Types].xml': contentTypes(types),
    '_rels/.rels': rels([['rId1', R_TYPE + 'officeDocument', 'word/document.xml']]),
    'word/document.xml': `${XML_DECL}<w:document xmlns:w="${W_NS}"><w:body>${body}</w:body></w:document>`,
    'word/_rels/document.xml.rels': rels(docRels),
    ...files,
  });
}

const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
const ref = (id: number) => `<w:r><w:commentReference w:id="${id}"/></w:r>`;
const comment = (id: number, text: string, extra = '') =>
  `<w:comment w:id="${id}" w:author="Ada" w:initials="AL" w:date="2026-01-02T03:04:05Z"${extra}><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:comment>`;

const runs = (b: unknown) => (b as DocxParagraph).runs;
const text = (bytes: Uint8Array, part: string) =>
  new TextDecoder().decode(OpcPackage.open(bytes).readPart(part));

describe('reading comments', () => {
  it('reads the comment text and marks the runs in its range, across paragraphs', () => {
    const doc = readDocx(
      docx(
        `<w:p>${run('before ')}<w:commentRangeStart w:id="3"/>${run('one')}</w:p>` +
          `<w:p>${run('two')}<w:commentRangeEnd w:id="3"/>${ref(3)}${run(' after')}</w:p>`,
        comment(3, 'Check') + comment(4, 'Line 1</w:t></w:r></w:p><w:p><w:r><w:t>Line 2'),
      ),
    );
    expect(doc.comments).toEqual([
      { id: 3, author: 'Ada', initials: 'AL', date: '2026-01-02T03:04:05Z', text: 'Check' },
      {
        id: 4,
        author: 'Ada',
        initials: 'AL',
        date: '2026-01-02T03:04:05Z',
        text: 'Line 1\nLine 2',
      },
    ]);
    expect(runs(doc.blocks[0]).map((r) => r.comments)).toEqual([undefined, [3]]);
    expect(runs(doc.blocks[1]).map((r) => r.comments)).toEqual([[3], undefined, undefined]);
    expect(doc.blocks.map((b) => b.commentIds)).toEqual([[3], [3]]);
  });

  it('records comments whose markers sit between body blocks or span an empty block', () => {
    const doc = readDocx(
      docx(
        `<w:commentRangeStart w:id="1"/><w:p/><w:p>${run('x')}</w:p><w:commentRangeEnd w:id="1"/>` +
          `<w:p>${ref(1)}</w:p><w:p>${run('free')}</w:p>`,
        comment(1, 'c'),
      ),
    );
    expect(doc.blocks.map((b) => b.commentIds)).toEqual([[1], [1], [1], undefined]);
    expect(runs(doc.blocks[1])[0]!.comments).toEqual([1]);
  });

  it('records comments inside tables on the table', () => {
    const doc = readDocx(
      docx(
        `<w:tbl><w:tr><w:tc><w:p><w:commentRangeStart w:id="2"/>${run('cell')}<w:commentRangeEnd w:id="2"/>${ref(2)}</w:p></w:tc></w:tr></w:tbl>`,
        comment(2, 'c'),
      ),
    );
    const table = doc.blocks[0] as DocxTable;
    expect(table.commentIds).toEqual([2]);
    expect(runs(table.rows[0]!.cells[0]!.blocks[0])[0]!.comments).toEqual([2]);
  });

  it('ignores malformed markers and comments, and a missing comments part', () => {
    const doc = readDocx(
      docx(
        `<w:p><w:commentRangeStart w:id="x"/>${run('a')}<w:commentRangeEnd/></w:p>`,
        `<w:comment w:author="nobody"/>` + comment(9, 'ok'),
      ),
    );
    expect(doc.comments?.map((c) => c.id)).toEqual([9]);
    expect(runs(doc.blocks[0])[0]!.comments).toBeUndefined();
    expect(readDocx(docx(`<w:p>${run('a')}</w:p>`)).comments).toBeUndefined();
  });

  it('keeps reading when a range never ends', () => {
    const doc = readDocx(
      docx(`<w:p><w:commentRangeStart w:id="1"/>${run('a')}</w:p><w:p>${run('b')}</w:p>`),
    );
    expect(doc.blocks.map((b) => runs(b)[0]!.comments)).toEqual([[1], [1]]);
  });
});

const C1: DocxComment = { id: 1, author: 'Grace', date: '2026-02-03T04:05:06Z', text: 'Why?' };

describe('writing comments', () => {
  it('writes ranges, references and the comments part, and reads them back', () => {
    const bytes = writeDocx({
      blocks: [
        {
          type: 'paragraph',
          runs: [
            { properties: {}, content: [{ type: 'text', text: 'plain ' }] },
            { properties: {}, content: [{ type: 'text', text: 'one' }], comments: [1] },
          ],
        },
        {
          type: 'paragraph',
          runs: [
            {
              properties: {},
              content: [{ type: 'text', text: 'two' }],
              comments: [1],
              link: 'https://example.com',
            },
          ],
        },
      ],
      comments: [C1, { id: 2, author: 'Grace', text: ' spaced\n\nlines ' }],
    });
    const doc = readDocx(bytes);
    expect(doc.comments).toEqual([C1, { id: 2, author: 'Grace', text: ' spaced\n\nlines ' }]);
    expect(runs(doc.blocks[0]).map((r) => r.comments)).toEqual([undefined, [1]]);
    expect(runs(doc.blocks[1])[0]!.comments).toEqual([1]);
    const xml = text(bytes, '/word/document.xml');
    expect(xml.match(/commentRangeStart/g)).toHaveLength(1);
    expect(xml.match(/commentRangeEnd/g)).toHaveLength(1);
    expect(xml.match(/commentReference/g)).toHaveLength(1);
  });

  it('writes no markers for comment ids that have no comment', () => {
    const bytes = writeDocx({
      blocks: [{ type: 'paragraph', runs: [{ properties: {}, content: [], comments: [7] }] }],
    });
    expect(text(bytes, '/word/document.xml')).not.toContain('comment');
    expect(OpcPackage.open(bytes).hasPart('/word/comments.xml')).toBe(false);
  });
});

describe('patching comments', () => {
  const body =
    `<w:commentRangeStart w:id="0"/><w:p>${run('kept')}</w:p><w:commentRangeEnd w:id="0"/>` +
    `<w:p>${ref(0)}</w:p>` +
    `<w:p><w:commentRangeStart w:id="1"/>${run('edited')}<w:commentRangeEnd w:id="1"/>${ref(1)}</w:p>`;
  const original = () => docx(body, comment(0, 'Zero', ' w14:paraId="1A"') + comment(1, 'One'));

  it('keeps the comments part byte for byte when the comments did not change', () => {
    const before = original();
    const read = readDocx(before);
    const after = patchDocx(before, {
      blocks: read.blocks.map((b) => ({ type: 'raw' as const, source: b.source! })),
      comments: read.comments!,
    });
    expect(text(after, '/word/comments.xml')).toBe(text(before, '/word/comments.xml'));
  });

  it('regenerates the markers of a rewritten comment and drops its old body-level ones', () => {
    const before = original();
    const read = readDocx(before);
    const rewritten: DocxParagraph = {
      type: 'paragraph',
      runs: [{ properties: {}, content: [{ type: 'text', text: 'new' }], comments: [0] }],
    };
    const after = patchDocx(before, {
      blocks: [rewritten, { type: 'raw', source: read.blocks[2]!.source! }],
      comments: read.comments!,
    });
    const xml = text(after, '/word/document.xml');
    expect(xml.match(/commentRangeStart w:id="0"/g)).toHaveLength(1);
    expect(xml.match(/commentRangeEnd w:id="0"/g)).toHaveLength(1);
    expect(xml.match(/commentReference w:id="0"/g)).toHaveLength(1);
    expect(runs(readDocx(after).blocks[0])[0]!.comments).toEqual([0]);
  });

  it('keeps unchanged comment elements and rewrites edited, added and deleted ones', () => {
    const before = original();
    const read = readDocx(before);
    const after = patchDocx(before, {
      blocks: [
        ...read.blocks.slice(0, 2).map((b) => ({ type: 'raw' as const, source: b.source! })),
        paragraph('no more comment 1'),
      ],
      comments: [read.comments![0]!, { id: 5, author: 'New', text: 'Added' }],
    });
    const comments = text(after, '/word/comments.xml');
    // The kept element still has attributes Workdeck does not model.
    expect(comments).toContain('w14:paraId="1A"');
    expect(comments).not.toContain('One');
    expect(readDocx(after).comments?.map((c) => c.text)).toEqual(['Zero', 'Added']);
  });

  it('adds a comments part to a document that had none', () => {
    const before = docx(`<w:p>${run('a')}</w:p>`);
    const after = patchDocx(before, {
      blocks: [
        {
          type: 'paragraph',
          runs: [{ properties: {}, content: [{ type: 'text', text: 'a' }], comments: [0] }],
        },
      ],
      comments: [{ id: 0, author: 'Me', text: 'First' }],
    });
    const doc = readDocx(after);
    expect(doc.comments).toEqual([{ id: 0, author: 'Me', text: 'First' }]);
    expect(runs(doc.blocks[0])[0]!.comments).toEqual([0]);
  });
});
