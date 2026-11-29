import {
  paragraph,
  readDocx,
  textRun,
  writeDocx,
  type DocxParagraph,
} from '@workdeck/formats-ooxml';
import { describe, expect, it } from 'vitest';
import {
  br,
  doc,
  docWith,
  img,
  li,
  m,
  ol,
  p,
  pa,
  pageBreak,
  table,
  td,
  th,
  tr,
  ul,
} from '../test-utils';
import { bytesToDataUrl, dataUrlToBytes } from './dataurl';
import { convertBlocks, docToDocx, docxToDoc } from './docx';
import { loadDocument, saveFormatFor, serializeDocument } from './index';
import { docToMarkdown, markdownToDoc } from './markdown';
import { docToText, textToDoc } from './text';

const PNG = bytesToDataUrl(
  new Uint8Array([0x89, 0x50, 0x4e, 0x47, 13, 10, 26, 10, 0, 1, 2]),
  'image/png',
);

/** JSON without where nodes came from in a docx (src/numId/source), for comparing content. */
const plain = (json: unknown): unknown =>
  JSON.parse(
    JSON.stringify(json, (key, value: unknown) =>
      key === 'src' || key === 'numId' || key === 'source' ? undefined : value,
    ),
  );

const roundTrip = (node: ReturnType<typeof doc>) => plain(docxToDoc(docToDocx(node)).doc.toJSON());

describe('docx round trip', () => {
  it('keeps paragraph styles, alignment, indents and spacing', () => {
    const d = doc(
      pa({ style: 'Title' }, 'Title'),
      pa({ style: 'Heading1' }, 'One'),
      pa({ style: 'Heading2' }, 'Two'),
      pa({ style: 'Heading3' }, 'Three'),
      pa({ style: 'NoSpacing' }, 'Tight'),
      pa({ style: 'Quote' }, 'Quoted'),
      pa(
        {
          align: 'justify',
          indentLeft: 36,
          indentRight: 18,
          firstLine: 18,
          spaceBefore: 6,
          spaceAfter: 12,
          lineSpacing: 1.5,
        },
        'Formatted',
      ),
      pa({ align: 'center', firstLine: -18 }, 'Hanging'),
      pa({ align: 'right' }, 'Right'),
      p(),
    );
    expect(roundTrip(d)).toEqual(plain(d.toJSON()));
  });

  it('keeps every character format', () => {
    const d = doc(
      p(
        m('bold', 'b'),
        m('italic', 'i'),
        m('underline', 'u'),
        m(['underline', { style: 'double' }], 'uu'),
        m('strike', 's'),
        m('subscript', 'sub'),
        m('superscript', 'sup'),
        m(['font_family', { family: 'Georgia' }], 'serif'),
        m(['font_size', { size: 14.5 }], 'big'),
        m(['text_color', { color: '#C00000' }], 'red'),
        m(['highlight', { color: '#FFFF00' }], 'yellow'),
        m(['highlight', { color: '#ABCDEF' }], 'custom'),
        m('bold', 'italic', ['link', { href: 'https://workdeck.app/' }], 'link'),
        'tab\there',
        br(),
        'after break',
      ),
    );
    expect(roundTrip(d)).toEqual(plain(d.toJSON()));
  });

  it('keeps nested bullet and numbered lists', () => {
    const d = doc(
      ul(li(p('a')), li(p('b'), ol(1, li(p('b1')), li(p('b2'))))),
      p('between'),
      ol(3, li(p('three')), li(p('four'))),
      ol(1, li(p('new list'))),
    );
    expect(roundTrip(d)).toEqual(plain(d.toJSON()));
  });

  it('keeps tables with spans, merges, header rows and column widths', () => {
    const d = doc(
      table(
        tr(th(null, p('H1')), th(null, p('H2')), th(null, p('H3'))),
        tr(td({ colspan: 2 }, p('wide')), td({ rowspan: 2 }, p('tall'))),
        tr(td(null, p('x')), td(null, p('y'), p('second'))),
      ),
      table(
        tr(td({ colwidth: [100] }, p('a')), td({ colwidth: [200] }, p('b'))),
        tr(td({ colwidth: [100] }, ul(li(p('in cell')))), td({ colwidth: [200] }, p('c'))),
      ),
      p(),
    );
    expect(roundTrip(d)).toEqual(plain(d.toJSON()));
  });

  it('keeps pictures, page breaks and page setup', () => {
    const d = docWith(
      {
        pageWidth: 841.9,
        pageHeight: 595.3,
        marginTop: 36,
        marginRight: 54,
        marginBottom: 36,
        marginLeft: 54,
      },
      p('before', img({ src: PNG, width: 120, height: 60, alt: 'Logo' }), 'after'),
      pageBreak(),
      p('next page'),
    );
    expect(roundTrip(d)).toEqual(plain(d.toJSON()));
  });

  it('writes core properties and Word-compatible structures', () => {
    const bytes = docToDocx(doc(pa({ style: 'Heading1' }, 'H'), pageBreak()), {
      title: 'My report',
    });
    const read = readDocx(bytes);
    expect(read.coreProperties.title).toBe('My report');
    expect((read.blocks[0] as DocxParagraph).headingLevel).toBe(1);
    expect(plain(read.blocks[1])).toEqual({
      type: 'paragraph',
      runs: [{ properties: {}, content: [{ type: 'break', kind: 'page' }] }],
    });
  });

  it('splits paragraphs at page breaks inside runs and maps foreign heading styles', () => {
    const bytes = writeDocx({
      blocks: [paragraph([textRun('a\fb')], { headingLevel: 2 }), paragraph([textRun('\f')])],
    });
    // A localized heading style (Word's German "Überschrift 2") maps to Heading 2.
    expect(
      convertBlocks([{ type: 'paragraph', styleId: 'berschrift2', headingLevel: 2, runs: [] }]),
    ).toEqual([{ type: 'paragraph', attrs: { style: 'Heading2' } }]);
    expect(plain(docxToDoc(bytes).doc.toJSON())).toEqual(
      plain(
        doc(
          pa({ style: 'Heading2' }, 'a'),
          pageBreak(),
          pa({ style: 'Heading2' }, 'b'),
          pageBreak(),
        ).toJSON(),
      ),
    );
  });
});

describe('markdown', () => {
  it('round-trips everything Markdown can express', () => {
    const d = doc(
      pa({ style: 'Heading1' }, 'Heading'),
      p('Plain ', m('bold', 'bold'), ' and ', m('italic', 'italic'), ' and ', m('strike', 'gone')),
      p(m('bold', 'italic', 'both'), ' ', m(['link', { href: 'https://example.com/x' }], 'a link')),
      p('Special *chars* _here_ [x] 1. and # hash', br(), 'second line'),
      p(m(['font_family', { family: 'Consolas' }], 'code()')),
      pa({ style: 'Heading2' }, 'Lists'),
      ul(li(p('one')), li(p('two'), ul(li(p('nested'))))),
      ol(4, li(p('four')), li(p('five'))),
      pa({ style: 'Quote' }, 'A quote'),
      table(tr(td(null, p('A')), td(null, p('B'))), tr(td(null, p('1')), td(null, p('2 | 3')))),
      pageBreak(),
      pa({ style: 'Heading3' }, 'End'),
      p(img({ src: PNG, width: 40, height: 20, alt: 'pic' })),
    );
    const md = docToMarkdown(d);
    expect(markdownToDoc(md).toJSON()).toEqual(d.toJSON());
  });

  it('writes readable Markdown', () => {
    const md = docToMarkdown(
      doc(pa({ style: 'Heading2' }, 'Title'), p(m('bold', 'Hi '), 'there'), ul(li(p('x')))),
    );
    expect(md).toBe('## Title\n\n**Hi** there\n\n- x\n');
  });

  it('parses common Markdown from other tools', () => {
    const d = markdownToDoc(
      '# A\n\nline one\nline two  \nbroken\n\n* star\n* list\n\n1) paren\n\n```\ncode\n```\n\n__strong__ snake_case_word\n',
    );
    expect(d.toJSON()).toEqual(
      doc(
        pa({ style: 'Heading1' }, 'A'),
        p('line one line two', br(), 'broken'),
        ul(li(p('star')), li(p('list'))),
        ol(1, li(p('paren'))),
        pa({ style: 'NoSpacing' }, m(['font_family', { family: 'Consolas' }], 'code')),
        p(m('bold', 'strong'), ' snake_case_word'),
      ).toJSON(),
    );
  });
});

describe('plain text', () => {
  it('round-trips paragraphs, tabs and page breaks', () => {
    const d = doc(p('first\tline'), p(), p('third'), pageBreak(), p('next'));
    expect(docToText(d)).toBe('first\tline\n\nthird\fnext');
    expect(textToDoc(docToText(d)).toJSON()).toEqual(d.toJSON());
  });

  it('flattens lists and tables', () => {
    const text = docToText(
      doc(ul(li(p('a'))), ol(2, li(p('b'))), table(tr(td(null, p('x')), td(null, p('y'))))),
    );
    expect(text).toBe('• a\n2. b\nx\ty');
  });

  it('reads CRLF text with a BOM', () => {
    expect(textToDoc('﻿a\r\nb').toJSON()).toEqual(doc(p('a'), p('b')).toJSON());
  });
});

describe('format dispatch', () => {
  it('picks the save format from the file name', () => {
    expect(saveFormatFor('a.TXT')).toBe('txt');
    expect(saveFormatFor('notes.md')).toBe('md');
    expect(saveFormatFor('report.docx')).toBe('docx');
    expect(saveFormatFor('Brief.ODT')).toBe('odt');
    expect(saveFormatFor('old.doc')).toBe('docx');
    expect(saveFormatFor(undefined)).toBe('docx');
  });

  it('loads and serialises by extension', () => {
    const d = doc(p('hello'));
    for (const [name, format] of [
      ['a.docx', 'docx'],
      ['a.txt', 'txt'],
      ['a.md', 'md'],
      ['a.odt', 'odt'],
    ] as const) {
      const bytes = serializeDocument(d, format, {});
      expect(plain(loadDocument(name, bytes).doc.toJSON())).toEqual(plain(d.toJSON()));
    }
    expect(plain(loadDocument('new.docx', new Uint8Array()).doc.toJSON())).toEqual(
      plain(doc(p()).toJSON()),
    );
  });

  it('keeps headings, formatting, lists and tables through .odt', () => {
    const d = doc(
      pa({ style: 'Heading1' }, 'Title'),
      p(m('bold', 'strong'), ' and ', m('italic', 'slanted')),
      ul(li(p('first')), li(p('second'))),
      table(tr(td(null, p('a')), td(null, p('b')))),
    );
    const back = loadDocument('x.odt', serializeDocument(d, 'odt', { title: 'T' }));
    expect(back.coreProperties.title).toBe('T');
    expect(back.original).toBeUndefined();
    expect(plain(back.doc.toJSON())).toEqual(plain(d.toJSON()));
  });

  it('converts data URLs', () => {
    const { data, contentType } = dataUrlToBytes(PNG);
    expect(contentType).toBe('image/png');
    expect(bytesToDataUrl(data, contentType)).toBe(PNG);
  });
});
