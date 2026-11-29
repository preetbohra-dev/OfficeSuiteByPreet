import type { DocxParagraph, DocxTable } from '@workdeck/formats-ooxml';
import { describe, expect, it } from 'vitest';
import { loadDocument } from './index';
import { readRtf } from './rtf';

const text = (p: DocxParagraph) =>
  p.runs
    .map((r) => r.content.map((c) => (c.type === 'text' ? c.text : `[${c.type}]`)).join(''))
    .join('');

/** What WordPad writes, give or take. */
const WORDPAD =
  String.raw`{\rtf1\ansi\ansicpg1252\deff0{\fonttbl{\f0\fnil\fcharset0 Calibri;}{\f1\froman Times New Roman;}}` +
  String.raw`{\colortbl ;\red255\green0\blue0;\red0\green0\blue255;}` +
  String.raw`{\info{\title Quarterly Note}{\author Ada}}` +
  String.raw`{\*\generator Riched20 10.0.19041}\viewkind4\uc1` +
  '\r\n' +
  String.raw`\pard\sa200\sl276\slmult1\qc\b\f0\fs32 Heading\b0\par` +
  '\r\n' +
  String.raw`\pard\li720\fi-360\sa120 Plain \i italic\i0  \ul under\ulnone  \cf1 red\cf0  \f1\fs20 Times\f0\fs22  caf\'e9 ${'\\'}u8364?\tab end\line next\par` +
  '\r\n' +
  String.raw`\pard{\pntext\f0 \'b7\tab}{\*\pn\pnlvlblt\pnf0\pnindent0{\pntxtb\'b7}}\ls1 bullet one\par` +
  '\r\n' +
  String.raw`{\field{\*\fldinst{HYPERLINK "https://example.com"}}{\fldrslt{link text}}}\par` +
  '\r\n' +
  String.raw`\trowd\cellx2000\cellx4000\pard\intbl A1\cell B1\cell\row` +
  String.raw`\trowd\cellx2000\cellx4000\pard\intbl A2\cell B2\cell\row` +
  String.raw`\pard after \{braces\} \\ back\par}`;

describe('readRtf', () => {
  it('reads paragraphs, character formatting, fonts, colours, lists, fields and tables', () => {
    const doc = readRtf(WORDPAD);
    expect(doc.coreProperties).toEqual({ title: 'Quarterly Note', creator: 'Ada' });
    const [heading, body, bullet, field, table, after] = doc.blocks as [
      DocxParagraph,
      DocxParagraph,
      DocxParagraph,
      DocxParagraph,
      DocxTable,
      DocxParagraph,
    ];
    expect(text(heading)).toBe('Heading');
    expect(heading.properties).toMatchObject({ align: 'center', spaceAfter: 10 });
    expect(heading.runs[0]!.properties).toEqual({ bold: true, font: 'Calibri', fontSize: 16 });

    expect(text(body)).toBe('Plain italic under red Times café €[tab]end[break]next');
    expect(body.properties).toMatchObject({ indentLeft: 36, hanging: 18, spaceAfter: 6 });
    const run = (t: string) =>
      body.runs.find((r) => r.content.some((c) => c.type === 'text' && c.text.includes(t)))!;
    expect(run('italic').properties.italic).toBe(true);
    expect(run('under').properties.underline).toBe('single');
    expect(run('red').properties.color).toBe('FF0000');
    expect(run('Times').properties).toMatchObject({ font: 'Times New Roman', fontSize: 10 });

    expect(text(bullet)).toBe('bullet one');
    expect(bullet.numbering).toEqual({ numId: 1, level: 0, format: 'bullet' });
    expect(text(field)).toBe('link text');
    expect(table.rows.map((r) => r.cells.map((c) => text(c.blocks[0] as DocxParagraph)))).toEqual([
      ['A1', 'B1'],
      ['A2', 'B2'],
    ]);
    expect(text(after)).toBe('after {braces} \\ back');
  });

  it('decodes other code pages and skips unicode fallbacks', () => {
    const doc = readRtf(
      String.raw`{\rtf1\ansi\ansicpg1251 \'cf\'f0\'e8\uc2${'\\'}u1074 ??${'\\'}u1077?\par}`,
    );
    expect(text(doc.blocks[0] as DocxParagraph)).toBe('Приве');
  });

  it('rejects text that is not RTF and opens through the Writer loader', () => {
    expect(() => readRtf('hello')).toThrow(/not an RTF/);
    const loaded = loadDocument(
      'a.rtf',
      new TextEncoder().encode(String.raw`{\rtf1 Hi \b there\b0\par}`),
    );
    expect(loaded.doc.textContent).toBe('Hi there');
    expect(readRtf(String.raw`{\rtf1}`).blocks).toEqual([{ type: 'paragraph', runs: [] }]);
  });
});
