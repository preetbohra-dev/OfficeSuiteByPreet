import { writeOdp, writeOds, writeOdt } from '@workdeck/formats-odf';
import {
  paragraph,
  standardPptxLayouts,
  writeDocx,
  writePptxDeck,
  writeXlsx,
  type PptxDeck,
} from '@workdeck/formats-ooxml';
import { describe, expect, it } from 'vitest';
import { documentText } from './text';

const deck = (text: string): PptxDeck => ({
  slideSize: { cx: 12192000, cy: 6858000 },
  theme: {
    name: 'T',
    colors: {
      dk1: '000000',
      lt1: 'FFFFFF',
      dk2: '000000',
      lt2: 'FFFFFF',
      accent1: '000000',
      accent2: '000000',
      accent3: '000000',
      accent4: '000000',
      accent5: '000000',
      accent6: '000000',
      hlink: '000000',
      folHlink: '000000',
    },
    majorFont: 'Calibri',
    minorFont: 'Calibri',
  },
  layouts: standardPptxLayouts({ cx: 12192000, cy: 6858000 }),
  slides: [
    {
      drawings: [
        {
          kind: 'sp',
          id: 2,
          name: 'T',
          textBox: true,
          xfrm: { x: 0, y: 0, cx: 100, cy: 100 },
          text: { paragraphs: [{ runs: [{ text }] }] },
        },
      ],
    },
  ],
});

describe('documentText', () => {
  it('reads the words of every searchable format', () => {
    const blocks = [
      paragraph('alpha beta'),
      { type: 'table' as const, rows: [{ cells: [{ blocks: [paragraph('in cell')] }] }] },
    ];
    expect(documentText('a.docx', writeDocx({ blocks }))).toContain('alpha beta');
    expect(documentText('a.docx', writeDocx({ blocks }))).toContain('in cell');
    expect(documentText('a.odt', writeOdt({ blocks }))).toContain('alpha beta');
    const sheet = { sheets: [{ name: 'Budget', rows: [['gamma', 42]] }] };
    expect(documentText('a.xlsx', writeXlsx(sheet))).toMatch(/Budget[\s\S]*gamma[\s\S]*42/);
    expect(documentText('a.ods', writeOds(sheet))).toContain('gamma');
    expect(documentText('a.pptx', writePptxDeck(deck('delta slide')))).toContain('delta slide');
    expect(documentText('a.odp', writeOdp(deck('epsilon slide')))).toContain('epsilon slide');
    expect(documentText('a.md', new TextEncoder().encode('# zeta'))).toBe('# zeta');
  });

  it('skips formats it does not search, and throws on damaged files for the caller to catch', () => {
    expect(documentText('a.pdf', new Uint8Array([1]))).toBeUndefined();
    expect(() => documentText('a.docx', new Uint8Array([1, 2, 3]))).toThrow();
  });
});
