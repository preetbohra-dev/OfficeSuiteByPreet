import { describe, expect, it } from 'vitest';
import { CT } from '../namespaces';
import { OpcPackage } from '../opc';
import { contentTypes, R_TYPE, rels, XML_DECL, zipOf } from '../test-fixtures';
import type { DocxParagraph, DocxRun } from './model';
import { readDocx } from './reader';
import { patchDocx, writeDocx } from './writer';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

function docx(body: string, settings?: string): Uint8Array {
  const types: Record<string, string> = { '/word/document.xml': CT.docxMain };
  const docRels: [string, string, string][] = [];
  const files: Record<string, string> = {};
  if (settings !== undefined) {
    types['/word/settings.xml'] = CT.docxSettings;
    docRels.push(['rId3', R_TYPE + 'settings', 'settings.xml']);
    files['word/settings.xml'] =
      `${XML_DECL}<w:settings xmlns:w="${W_NS}">${settings}</w:settings>`;
  }
  return zipOf({
    '[Content_Types].xml': contentTypes(types),
    '_rels/.rels': rels([['rId1', R_TYPE + 'officeDocument', 'word/document.xml']]),
    'word/document.xml': `${XML_DECL}<w:document xmlns:w="${W_NS}"><w:body>${body}</w:body></w:document>`,
    'word/_rels/document.xml.rels': rels(docRels),
    ...files,
  });
}

const text = (bytes: Uint8Array, part: string) =>
  new TextDecoder().decode(OpcPackage.open(bytes).readPart(part));
const run = (t: string, revision?: DocxRun['revision']): DocxRun => ({
  properties: {},
  content: [{ type: 'text', text: t }],
  ...(revision ? { revision } : {}),
});
const ada = { author: 'Ada', date: '2026-03-04T05:06:07Z' };

describe('tracked changes', () => {
  it('reads insertions, deletions and moves with their author and date', () => {
    const doc = readDocx(
      docx(
        `<w:p><w:r><w:t>keep </w:t></w:r>` +
          `<w:ins w:id="1" w:author="Ada" w:date="2026-03-04T05:06:07Z"><w:r><w:t>new</w:t></w:r></w:ins>` +
          `<w:del w:id="2" w:author="Bob"><w:r><w:delText>old</w:delText></w:r></w:del>` +
          `<w:moveFrom w:id="3" w:author="Cy"><w:r><w:t>from</w:t></w:r></w:moveFrom>` +
          `<w:moveTo w:id="4" w:author="Cy"><w:hyperlink w:anchor="x"><w:r><w:t>to</w:t></w:r></w:hyperlink></w:moveTo></w:p>`,
      ),
    );
    const runs = (doc.blocks[0] as DocxParagraph).runs;
    expect(runs.map((r) => [r.content[0], r.revision, r.link])).toEqual([
      [{ type: 'text', text: 'keep ' }, undefined, undefined],
      [{ type: 'text', text: 'new' }, { kind: 'insert', ...ada }, undefined],
      [{ type: 'text', text: 'old' }, { kind: 'delete', author: 'Bob' }, undefined],
      [{ type: 'text', text: 'from' }, { kind: 'delete', author: 'Cy' }, undefined],
      [{ type: 'text', text: 'to' }, { kind: 'insert', author: 'Cy' }, '#x'],
    ]);
    expect(doc.trackRevisions).toBeUndefined();
  });

  it('writes changes as w:ins and w:del with delText, grouping runs of one change', () => {
    const bytes = writeDocx({
      blocks: [
        {
          type: 'paragraph',
          runs: [
            run('a'),
            run('b', { kind: 'insert', ...ada }),
            run('c', { kind: 'insert', ...ada }),
            run('d', { kind: 'delete', author: 'Ada' }),
            { ...run('e', { kind: 'delete', author: 'Ada' }), link: 'https://x.test' },
          ],
        },
      ],
    });
    const xml = text(bytes, '/word/document.xml');
    expect(xml.match(/<w:ins /g)).toHaveLength(1);
    expect(xml.match(/<w:del /g)).toHaveLength(2);
    expect(xml).toContain('<w:delText>d</w:delText>');
    // Inside the hyperlink, not around it.
    expect(xml).toMatch(/<w:hyperlink[^>]*><w:del /);
    const runs = (readDocx(bytes).blocks[0] as DocxParagraph).runs;
    expect(runs.map((r) => r.revision?.kind)).toEqual([
      undefined,
      'insert',
      'insert',
      'delete',
      'delete',
    ]);
    expect(OpcPackage.open(bytes).hasPart('/word/settings.xml')).toBe(false);
  });

  it('reads and writes the Track Changes setting', () => {
    const on = writeDocx({ blocks: [], trackRevisions: true });
    expect(readDocx(on).trackRevisions).toBe(true);
    expect(readDocx(docx('', '<w:trackRevisions w:val="false"/>')).trackRevisions).toBeUndefined();
  });

  it('patches the setting in place, in schema order, and only when it changes', () => {
    const before = docx('<w:p/>', '<w:zoom w:percent="100"/><w:defaultTabStop w:val="720"/>');
    const same = patchDocx(before, { blocks: [{ type: 'raw', source: 0 }], trackRevisions: false });
    expect(text(same, '/word/settings.xml')).toBe(text(before, '/word/settings.xml'));
    const on = patchDocx(before, { blocks: [{ type: 'raw', source: 0 }], trackRevisions: true });
    expect(text(on, '/word/settings.xml')).toContain(
      '<w:zoom w:percent="100"/><w:trackRevisions/><w:defaultTabStop',
    );
    const off = patchDocx(on, { blocks: [{ type: 'raw', source: 0 }], trackRevisions: false });
    expect(text(off, '/word/settings.xml')).not.toContain('trackRevisions');
    const created = patchDocx(docx('<w:p/>'), { blocks: [], trackRevisions: true });
    expect(readDocx(created).trackRevisions).toBe(true);
    const untouched = patchDocx(docx('<w:p/>'), { blocks: [], trackRevisions: false });
    expect(OpcPackage.open(untouched).hasPart('/word/settings.xml')).toBe(false);
  });
});
