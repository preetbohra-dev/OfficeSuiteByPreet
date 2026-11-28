import { zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { OoxmlError } from './errors';
import { CT, REL } from './namespaces';
import {
  normalizePartName,
  OpcPackage,
  relativeTarget,
  relsPartName,
  resolveRelationshipTarget,
} from './opc';
import { contentTypes, R_TYPE, rels, XML_DECL } from './test-fixtures';
import { getAttribute, parseXml } from './xml';
import { inflateEntry, readZip } from './zip';

const enc = new TextEncoder();
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

const DOCUMENT = `${XML_DECL}<w:document xmlns:w="${W}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14"><w:body><w:p><w:r><w:t>Hi</w:t></w:r></w:p></w:body></w:document>`;

/** A docx-shaped package full of parts this library does not understand, built with fflate. */
function fixture(): Uint8Array {
  const png = new Uint8Array(512).map((_, i) => (i * 31 + 7) % 256);
  return zipSync(
    {
      '[Content_Types].xml': enc.encode(
        contentTypes(
          {
            '/word/document.xml': CT.docxMain,
            '/customXml/itemProps1.xml':
              'application/vnd.openxmlformats-officedocument.customXmlProperties+xml',
            '/docProps/core.xml': CT.coreProperties,
          },
          { png: 'image/png', bin: 'application/vnd.ms-office.vbaProject' },
        ),
      ),
      '_rels/': new Uint8Array(),
      '_rels/.rels': enc.encode(
        rels([
          ['rId1', R_TYPE + 'officeDocument', 'word/document.xml'],
          [
            'rId2',
            'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
            '/docProps/core.xml',
          ],
        ]),
      ),
      'word/document.xml': [enc.encode(DOCUMENT), { level: 0 }],
      'word/_rels/document.xml.rels': enc.encode(
        rels([
          ['rId1', R_TYPE + 'image', 'media/image1.png'],
          ['rId2', R_TYPE + 'hyperlink', 'https://example.com/a?b=1#frag', true],
          ['rId3', R_TYPE + 'customXml', '../customXml/item1.xml'],
          [
            'rId4',
            'http://schemas.microsoft.com/office/2006/relationships/vbaProject',
            'vbaProject.bin',
          ],
        ]),
      ),
      'word/media/image1.png': [png, { level: 0 }],
      'word/vbaProject.bin': new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 1, 2, 3]),
      'customXml/item1.xml': enc.encode('<b:Sources xmlns:b="urn:bib"/>'),
      'customXml/_rels/item1.xml.rels': enc.encode(
        rels([['rId1', R_TYPE + 'customXmlProps', 'itemProps1.xml']]),
      ),
      'customXml/itemProps1.xml': enc.encode(
        '<ds:datastoreItem xmlns:ds="urn:ds" ds:itemID="{X}"/>',
      ),
      'docProps/core.xml': enc.encode(
        `${XML_DECL}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>T</dc:title></cp:coreProperties>`,
      ),
      'unknown/Thing.weird': enc.encode('opaque bytes that nobody declared'),
    },
    { mtime: new Date(2020, 0, 2, 3, 4, 6) },
  );
}

describe('part names and targets', () => {
  it('normalizes part names', () => {
    expect(normalizePartName('word\\document.xml')).toBe('/word/document.xml');
    expect(normalizePartName('/a/./b/../c.xml')).toBe('/a/c.xml');
    expect(normalizePartName('//a//b.xml')).toBe('/a/b.xml');
    expect(normalizePartName('/../../x.xml')).toBe('/x.xml');
  });

  it('locates .rels parts', () => {
    expect(relsPartName('/')).toBe('/_rels/.rels');
    expect(relsPartName('/word/document.xml')).toBe('/word/_rels/document.xml.rels');
    expect(relsPartName('/root.xml')).toBe('/_rels/root.xml.rels');
  });

  it('resolves relative, parent, absolute and odd targets', () => {
    expect(resolveRelationshipTarget('/', 'word/document.xml')).toBe('/word/document.xml');
    expect(resolveRelationshipTarget('/', '/word/document.xml')).toBe('/word/document.xml');
    expect(resolveRelationshipTarget('/word/document.xml', 'media/a.png')).toBe(
      '/word/media/a.png',
    );
    expect(resolveRelationshipTarget('/word/document.xml', '../customXml/item1.xml')).toBe(
      '/customXml/item1.xml',
    );
    expect(resolveRelationshipTarget('/xl/worksheets/sheet1.xml', '../../a.xml')).toBe('/a.xml');
    expect(resolveRelationshipTarget('/xl/workbook.xml', '../../../../a.xml')).toBe('/a.xml');
    expect(resolveRelationshipTarget('/xl/workbook.xml', './worksheets/./s.xml')).toBe(
      '/xl/worksheets/s.xml',
    );
    expect(resolveRelationshipTarget('/xl/workbook.xml', '/xl/worksheets/s.xml')).toBe(
      '/xl/worksheets/s.xml',
    );
    expect(resolveRelationshipTarget('/word/document.xml', 'media\\b.png')).toBe(
      '/word/media/b.png',
    );
    expect(resolveRelationshipTarget('/word/document.xml', 'x.xml#bookmark')).toBe('/word/x.xml');
  });

  it('computes relative targets for new relationships', () => {
    expect(relativeTarget('/', '/word/document.xml')).toBe('word/document.xml');
    expect(relativeTarget('/word/document.xml', '/word/styles.xml')).toBe('styles.xml');
    expect(relativeTarget('/word/document.xml', '/word/media/a.png')).toBe('media/a.png');
    expect(relativeTarget('/xl/worksheets/sheet1.xml', '/xl/drawings/d1.xml')).toBe(
      '../drawings/d1.xml',
    );
    expect(relativeTarget('/a/b/c.xml', '/x.xml')).toBe('../../x.xml');
  });
});

describe('OpcPackage', () => {
  it('lists parts with content types in ZIP order', () => {
    const pkg = OpcPackage.open(fixture());
    expect(pkg.partNames).toEqual([
      '/_rels/.rels',
      '/word/document.xml',
      '/word/_rels/document.xml.rels',
      '/word/media/image1.png',
      '/word/vbaProject.bin',
      '/customXml/item1.xml',
      '/customXml/_rels/item1.xml.rels',
      '/customXml/itemProps1.xml',
      '/docProps/core.xml',
      '/unknown/Thing.weird',
    ]);
    const types = Object.fromEntries(pkg.listParts().map((p) => [p.name, p.contentType]));
    expect(types['/word/document.xml']).toBe(CT.docxMain);
    expect(types['/word/media/image1.png']).toBe('image/png');
    expect(types['/_rels/.rels']).toBe(CT.relationships);
    expect(types['/customXml/item1.xml']).toBe('application/xml');
    expect(types['/unknown/Thing.weird']).toBeUndefined();
  });

  it('open → save without edits keeps every entry, in order, byte-identical', () => {
    const original = fixture();
    const saved = OpcPackage.open(original).save();
    const a = readZip(original);
    const b = readZip(saved);
    expect(b.map((e) => e.name)).toEqual(a.map((e) => e.name));
    for (let i = 0; i < a.length; i++) {
      expect(b[i]!.compressed, a[i]!.name).toEqual(a[i]!.compressed);
      expect(b[i]!.crc32).toBe(a[i]!.crc32);
      expect(b[i]!.method).toBe(a[i]!.method);
      expect(b[i]!.dosTime).toBe(a[i]!.dosTime);
      expect(b[i]!.dosDate).toBe(a[i]!.dosDate);
    }
    const reopened = OpcPackage.open(saved);
    const first = OpcPackage.open(original);
    for (const name of first.partNames)
      expect(reopened.readPart(name)).toEqual(first.readPart(name));
  });

  it('reading parts does not mark them modified or change the output', () => {
    const original = fixture();
    const pkg = OpcPackage.open(original);
    for (const name of pkg.partNames) pkg.readPart(name);
    pkg.getRelationships('/word/document.xml');
    expect(pkg.partNames.some((n) => pkg.isModified(n))).toBe(false);
    expect(readZip(pkg.save()).map((e) => e.compressed)).toEqual(
      readZip(original).map((e) => e.compressed),
    );
  });

  it('only rewrites the parts that were edited', () => {
    const original = fixture();
    const pkg = OpcPackage.open(original);
    pkg.writePart('/word/document.xml', DOCUMENT.replace('Hi', 'Hello'));
    const before = readZip(original);
    const after = readZip(pkg.save());
    expect(after.map((e) => e.name)).toEqual(before.map((e) => e.name));
    for (let i = 0; i < before.length; i++) {
      if (before[i]!.name === 'word/document.xml') continue;
      expect(after[i]!.compressed, before[i]!.name).toEqual(before[i]!.compressed);
    }
    const reopened = OpcPackage.open(pkg.save());
    expect(new TextDecoder().decode(reopened.readPart('/word/document.xml'))).toContain('Hello');
  });

  it('reads relationships with resolved targets and external modes', () => {
    const pkg = OpcPackage.open(fixture());
    const relsOfDoc = pkg.getRelationships('/word/document.xml');
    expect(relsOfDoc.map((r) => [r.id, r.targetMode, r.targetPart])).toEqual([
      ['rId1', 'Internal', '/word/media/image1.png'],
      ['rId2', 'External', undefined],
      ['rId3', 'Internal', '/customXml/item1.xml'],
      ['rId4', 'Internal', '/word/vbaProject.bin'],
    ]);
    expect(relsOfDoc[1]!.target).toBe('https://example.com/a?b=1#frag');
    expect(pkg.findRelatedPart('/', REL.officeDocument)).toBe('/word/document.xml');
    expect(pkg.getRelationships('/word/media/image1.png')).toEqual([]);
    expect(pkg.getRelationships('/customXml/item1.xml')[0]!.targetPart).toBe(
      '/customXml/itemProps1.xml',
    );
  });

  it('matches part names case-insensitively and percent-encoded targets', () => {
    const pkg = OpcPackage.create();
    pkg.writePart('/Word/Media/My Image.png', new Uint8Array([1]), 'image/png');
    expect(pkg.hasPart('/word/media/my image.png')).toBe(true);
    expect(pkg.resolveTarget('/word/document.xml', 'media/My%20Image.png')).toBe(
      '/Word/Media/My Image.png',
    );
  });

  it('adds and removes parts, relationships and content types', () => {
    const pkg = OpcPackage.open(fixture());
    pkg.writePart('/word/comments.xml', '<w:comments xmlns:w="x"/>', 'application/test+xml');
    const rel = pkg.addRelationship(
      '/word/document.xml',
      R_TYPE + 'comments',
      '/word/comments.xml',
    );
    expect(rel).toMatchObject({
      id: 'rId5',
      target: 'comments.xml',
      targetPart: '/word/comments.xml',
    });
    const ext = pkg.addRelationship('/word/document.xml', R_TYPE + 'hyperlink', 'mailto:a@b.c', {
      external: true,
    });
    expect(ext.targetMode).toBe('External');
    expect(() =>
      pkg.addRelationship('/word/document.xml', R_TYPE + 'x', 'x.xml', { id: 'rId1' }),
    ).toThrow(OoxmlError);

    const saved = OpcPackage.open(pkg.save());
    expect(saved.getContentType('/word/comments.xml')).toBe('application/test+xml');
    expect(saved.getRelationship('/word/document.xml', 'rId5')?.targetPart).toBe(
      '/word/comments.xml',
    );
    expect(saved.partNames.at(-1)).toBe('/word/comments.xml');

    expect(saved.removeRelationship('/word/document.xml', 'rId5')).toBe(true);
    expect(saved.removeRelationship('/word/document.xml', 'nope')).toBe(false);
    expect(saved.removePart('/customXml/item1.xml')).toBe(true);
    expect(saved.hasPart('/customXml/_rels/item1.xml.rels')).toBe(false);
    saved.removePart('/word/comments.xml');
    const final = OpcPackage.open(saved.save());
    expect(final.hasPart('/word/comments.xml')).toBe(false);
    // The override is gone; only the .xml Default applies now.
    expect(final.getContentType('/word/comments.xml')).toBe('application/xml');
    expect(final.getRelationships('/word/document.xml').map((r) => r.id)).toEqual([
      'rId1',
      'rId2',
      'rId3',
      'rId4',
      'rId6',
    ]);
    // Existing content type entries survive edits.
    const types = parseXml(contentTypesXml(final));
    const extensions = types.root.children.map((n) =>
      n.type === 'element' ? getAttribute(n, 'Extension') : undefined,
    );
    expect(extensions).toContain('bin');
  });

  it('changes the content type of an existing part through an override', () => {
    const pkg = OpcPackage.open(fixture());
    pkg.writePart('/word/media/image1.png', new Uint8Array([9]), 'image/x-test');
    expect(pkg.getContentType('/word/media/image1.png')).toBe('image/x-test');
    expect(pkg.getContentType('/word/media/other.png')).toBe('image/png');
  });

  it('requires a content type for new parts without a matching default', () => {
    const pkg = OpcPackage.create();
    expect(() => pkg.writePart('/a.bin', new Uint8Array())).toThrow(OoxmlError);
    pkg.writePart('/a.xml', '<a/>');
    expect(pkg.getContentType('/a.xml')).toBe('application/xml');
  });

  it('rejects a ZIP that is not an OPC package', () => {
    const zip = zipSync({ 'hello.txt': enc.encode('hi') });
    expect(() => OpcPackage.open(zip)).toThrow(/Content_Types/);
  });
});

function contentTypesXml(pkg: OpcPackage): string {
  const entry = readZip(pkg.save()).find((e) => e.name === '[Content_Types].xml')!;
  return new TextDecoder().decode(inflateEntry(entry));
}
