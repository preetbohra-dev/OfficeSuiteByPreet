import { describe, expect, it } from 'vitest';
import { field, image, paragraph, text } from './builders';
import { greedyLineBreaker, layoutParagraph } from './lines';
import type { LineLayout, ParagraphEnv } from './lines';
import type { Paragraph, ParagraphStyle } from './model';
import { DOUBLE, ONE_AND_HALF } from './model';
import { measurer } from './test-utils';

const env: ParagraphEnv = {
  measurer,
  breaker: greedyLineBreaker,
  baseFont: { family: 'Mono', size: 10 },
  defaultTabStop: 36,
};

/** 10pt mono: 6pt per character. 60pt wide = 10 characters. */
const lay = (p: Paragraph, width = 60) => layoutParagraph(p, width, env);
const texts = (lines: LineLayout[]) => lines.map((l) => l.runs.map((r) => r.text).join(''));
const para = (s: string, style?: Partial<ParagraphStyle>) => paragraph(s, style);

describe('line breaking', () => {
  it('wraps greedily at spaces, letting trailing spaces hang', () => {
    const { lines } = lay(para('aaaa bbbb cccc dd'));
    expect(texts(lines)).toEqual(['aaaa bbbb ', 'cccc dd']);
    expect(lines[0]!.contentWidth).toBe(54);
    expect(lines.map((l) => [l.start, l.end])).toEqual([
      [0, 10],
      [10, 17],
    ]);
    expect(lines.at(-1)!.last).toBe(true);
  });

  it('fits a word that ends exactly at the right edge', () => {
    expect(texts(lay(para('aaaaaaaaaa b')).lines)).toEqual(['aaaaaaaaaa ', 'b']);
  });

  it('breaks words longer than the line by character', () => {
    const { lines } = lay(para('abcdefghijklmnopqrstuvwxyz end'));
    expect(texts(lines)).toEqual(['abcdefghij', 'klmnopqrst', 'uvwxyz end']);
    expect(lines[1]!.start).toBe(10);
  });

  it('breaks after hyphens and between CJK characters', () => {
    expect(texts(lay(para('aaaa-bbbbbbb')).lines)).toEqual(['aaaa-', 'bbbbbbb']);
    const cjk = '\u65e5'.repeat(14);
    expect(texts(lay(para(cjk)).lines)).toEqual(['\u65e5'.repeat(10), '\u65e5'.repeat(4)]);
  });

  it('places mixed-style runs on one line with per-run fonts and metrics', () => {
    const p = paragraph([
      text('ab '),
      text('CD', { bold: true, size: 20 }),
      text(' ef', { italic: true }),
    ]);
    const { lines } = lay(p, 200);
    expect(lines).toHaveLength(1);
    const runs = lines[0]!.runs;
    expect(runs.map((r) => r.text)).toEqual(['ab ', 'CD', ' ef']);
    expect(runs.map((r) => r.x)).toEqual([0, 18, 42]);
    expect(runs[1]!.font).toMatchObject({ bold: true, size: 20 });
    // Tallest run sets the line: ascent 16 + descent 4.
    expect(lines[0]!.height).toBe(20);
    expect(lines[0]!.baseline).toBe(16);
  });

  it('breaks inside a word that spans style runs only at real opportunities', () => {
    const p = paragraph([text('aaaaaaa'), text('bbbbb', { bold: true }), text(' c')]);
    // "aaaaaaabbbbb" is one word of 12 chars: broken by character at 10.
    expect(texts(lay(p).lines)).toEqual(['aaaaaaabbb', 'bb c']);
  });

  it('honours manual line breaks', () => {
    const { lines } = lay(para('ab\ncd\n'));
    expect(lines.map((l) => [l.start, l.end])).toEqual([
      [0, 3],
      [3, 6],
      [6, 6],
    ]);
    expect(texts(lines)).toEqual(['ab', 'cd', '']);
  });

  it('gives empty paragraphs one line with the paragraph font', () => {
    const { lines } = layoutParagraph(paragraph('', undefined, { size: 20 }), 60, env);
    expect(lines).toHaveLength(1);
    expect(lines[0]!.height).toBe(20);
    expect(lines[0]!.runs).toEqual([]);
  });

  it('advances tabs to default 0.5 inch stops and custom stops', () => {
    const { lines } = lay(para('a\tb\tc'), 300);
    const runs = lines[0]!.runs;
    expect(runs.map((r) => [r.kind, r.x, r.width])).toEqual([
      ['text', 0, 6],
      ['tab', 6, 30],
      ['text', 36, 6],
      ['tab', 42, 30],
      ['text', 72, 6],
    ]);
    const custom = lay(para('a\tb', { tabStops: [100] }), 300).lines[0]!.runs;
    expect(custom[2]!.x).toBe(100);
  });

  it('uses the hanging indent as an implicit tab stop on the first line', () => {
    const { lines } = lay(para('1.\titem text here', { indentLeft: 36, hanging: 36 }), 300);
    expect(lines[0]!.runs[0]!.x).toBe(0);
    expect(lines[0]!.runs[2]!.x).toBe(36);
  });

  it('lays out inline images as boxes on the baseline', () => {
    const { lines } = lay(paragraph([text('ab'), image(30, 40, 'img'), text('c')]), 200);
    const line = lines[0]!;
    expect(line.ascent).toBe(40);
    expect(line.height).toBe(42);
    const img = line.runs.find((r) => r.kind === 'image')!;
    expect(img).toMatchObject({ x: 12, width: 30, height: 40, imageId: 'img', start: 2, end: 3 });
  });

  it('measures fields with a placeholder unless values are supplied', () => {
    const p = paragraph([text('Page '), field('page')]);
    expect(lay(p, 200).lines[0]!.runs[1]).toMatchObject({ kind: 'field', text: '00', width: 12 });
    const resolved = layoutParagraph(p, 200, { ...env, fieldValue: () => '123' });
    expect(resolved.lines[0]!.runs[1]).toMatchObject({ text: '123', width: 18 });
  });
});

describe('alignment and indents', () => {
  it('centers and right-aligns using content width (trailing spaces excluded)', () => {
    const c = lay(para('abcd ', { align: 'center' })).lines[0]!;
    expect(c.textX).toBe(18);
    const r = lay(para('abcd', { align: 'right' })).lines[0]!;
    expect(r.runs[0]!.x).toBe(36);
  });

  it('justifies every line but the last by stretching interior spaces', () => {
    const { lines } = lay(para('aa bb cc dd ee', { align: 'justify' }));
    expect(texts(lines)).toEqual(['aa bb cc ', 'dd ee']);
    const first = lines[0]!;
    // Content "aa bb cc" is 48pt, 12pt of slack over two spaces.
    const runs = first.runs;
    expect(runs).toHaveLength(2);
    expect(runs[0]!.wordSpacing).toBe(6);
    expect(runs[0]!.width).toBe(60);
    expect(runs[1]!.wordSpacing).toBe(0);
    expect(lines[1]!.runs[0]!.wordSpacing).toBe(0);
  });

  it('applies left, right, first-line and hanging indents', () => {
    const style = { indentLeft: 12, indentRight: 6, firstLine: 6 };
    const { lines } = layoutParagraph(para('aaa bbb ccc ddd', style), 72, env);
    // First line: starts at 18, right edge 66 -> 8 chars; others start at 12 -> 9 chars.
    expect(texts(lines)).toEqual(['aaa bbb ', 'ccc ddd']);
    expect(lines[0]!.x).toBe(18);
    expect(lines[0]!.width).toBe(48);
    expect(lines[1]!.x).toBe(12);
    const hanging = layoutParagraph(
      para('aaa bbb ccc ddd', { indentLeft: 24, hanging: 24 }),
      72,
      env,
    );
    expect(hanging.lines[0]!.x).toBe(0);
    expect(hanging.lines[1]!.x).toBe(24);
  });
});

describe('line spacing', () => {
  const height = (style: Partial<ParagraphStyle>) => lay(para('ab', style)).lines[0]!;

  it('scales single, 1.5, double and multiple spacing with the extra above the text', () => {
    expect(height({}).height).toBe(10);
    expect(height({ lineSpacing: ONE_AND_HALF }).height).toBe(15);
    const double = height({ lineSpacing: DOUBLE });
    expect(double.height).toBe(20);
    expect(double.baseline).toBe(18);
    expect(height({ lineSpacing: { rule: 'multiple', value: 3 } }).height).toBe(30);
  });

  it('supports exact and at-least spacing', () => {
    expect(height({ lineSpacing: { rule: 'exact', value: 7 } }).height).toBe(7);
    expect(height({ lineSpacing: { rule: 'atLeast', value: 7 } }).height).toBe(10);
    expect(height({ lineSpacing: { rule: 'atLeast', value: 14 } }).height).toBe(14);
  });
});
