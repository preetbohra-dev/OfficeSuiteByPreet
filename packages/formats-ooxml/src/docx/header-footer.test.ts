import { describe, expect, it } from 'vitest';
import { OpcPackage } from '../opc';
import { parseXml } from '../xml';
import { readHeaderFooter } from './header-footer';
import { paragraph } from './model';
import { readDocx } from './reader';
import { patchDocx, writeDocx } from './writer';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const hdr = (body: string) => parseXml(`<w:hdr xmlns:w="${W}">${body}</w:hdr>`).root;

describe('readHeaderFooter', () => {
  it('turns simple and complex page fields into tokens and keeps alignment', () => {
    const value = readHeaderFooter(
      hdr(
        '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t xml:space="preserve">Page </w:t></w:r>' +
          '<w:fldSimple w:instr=" PAGE "><w:r><w:t>3</w:t></w:r></w:fldSimple>' +
          '<w:r><w:t xml:space="preserve"> of </w:t></w:r>' +
          '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> NUMPAGES \\* MERGEFORMAT </w:instrText></w:r>' +
          '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>9</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>' +
          '<w:p><w:r><w:t>Second line</w:t></w:r></w:p>',
      ),
    );
    expect(value).toEqual({ text: 'Page {PAGE} of {NUMPAGES}\nSecond line', align: 'center' });
  });

  it('marks pictures, tables and other fields as complex but keeps their text', () => {
    expect(readHeaderFooter(hdr('<w:p><w:r><w:drawing/><w:t>Logo</w:t></w:r></w:p>'))).toEqual({
      text: 'Logo',
      complex: true,
    });
    expect(readHeaderFooter(hdr('<w:tbl/><w:p/>')).complex).toBe(true);
    expect(
      readHeaderFooter(
        hdr(
          '<w:p><w:fldSimple w:instr=" DATE "><w:r><w:t>1/1/2026</w:t></w:r></w:fldSimple></w:p>',
        ),
      ),
    ).toEqual({ text: '1/1/2026', complex: true });
  });
});

describe('header and footer files', () => {
  const header = { text: 'Quarterly report', align: 'right' as const };
  const footer = { text: 'Page {PAGE} of {NUMPAGES}', align: 'center' as const };

  it('round-trips through a new file', () => {
    const doc = readDocx(writeDocx({ blocks: [paragraph('Body')], header, footer }));
    expect(doc.header).toEqual(header);
    expect(doc.footer).toEqual(footer);
  });

  it('keeps, replaces or removes them when patching', () => {
    const original = writeDocx({ blocks: [paragraph('Body')], header, footer });
    const kept = readDocx(patchDocx(original, { blocks: [{ type: 'raw', source: 0 }] }));
    expect(kept.header).toEqual(header);

    const changed = readDocx(
      patchDocx(original, {
        blocks: [{ type: 'raw', source: 0 }],
        header: { text: 'New title' },
        footer: null,
      }),
    );
    expect(changed.header).toEqual({ text: 'New title' });
    expect(changed.footer).toBeUndefined();
    expect(changed.blocks).toHaveLength(1);
  });

  it('ignores a header reference whose part is missing', () => {
    const pkg = OpcPackage.open(writeDocx({ blocks: [paragraph('Body')], header }));
    pkg.removePart('/word/header1.xml');
    expect(() => readDocx(pkg.save())).not.toThrow();
    expect(readDocx(pkg.save()).header).toBeUndefined();
  });
});
