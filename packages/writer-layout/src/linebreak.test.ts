import { describe, expect, it } from 'vitest';
import { BREAK_ALLOWED, BREAK_MANDATORY, findBreakOpportunities } from './linebreak';

/** Splits text at allowed/mandatory breaks for readable assertions. */
function segments(text: string): string[] {
  const opps = findBreakOpportunities(text);
  const out: string[] = [];
  let last = 0;
  for (let i = 1; i < text.length; i++) {
    if (opps[i] === BREAK_ALLOWED || opps[i] === BREAK_MANDATORY) {
      out.push(text.slice(last, i));
      last = i;
    }
  }
  out.push(text.slice(last));
  return out;
}

describe('findBreakOpportunities', () => {
  it('breaks after spaces, keeping runs of spaces with the preceding word', () => {
    expect(segments('hello world')).toEqual(['hello ', 'world']);
    expect(segments('a   b')).toEqual(['a   ', 'b']);
    expect(segments('  lead')).toEqual(['  ', 'lead']);
  });

  it('marks mandatory breaks after newlines and keeps CR LF together', () => {
    const opps = findBreakOpportunities('ab\ncd');
    expect(opps[3]).toBe(BREAK_MANDATORY);
    expect(segments('a\r\nb')).toEqual(['a\r\n', 'b']);
  });

  it('breaks after hyphens but not before numbers or after a leading hyphen', () => {
    expect(segments('well-known')).toEqual(['well-', 'known']);
    expect(segments('10-20')).toEqual(['10-20']);
    expect(segments('a -b')).toEqual(['a ', '-b']);
    expect(segments('pre\u2013post')).toEqual(['pre\u2013', 'post']);
  });

  it('keeps punctuation attached', () => {
    expect(segments('(hello) world.')).toEqual(['(hello) ', 'world.']);
    expect(segments('( a')).toEqual(['( a']);
    expect(segments('wait!? ok')).toEqual(['wait!? ', 'ok']);
    expect(segments('say "hi" now')).toEqual(['say ', '"hi" ', 'now']);
  });

  it('honours no-break glue and zero width space', () => {
    expect(segments('10\u00a0kg')).toEqual(['10\u00a0kg']);
    expect(segments('a\u200bb')).toEqual(['a\u200b', 'b']);
    expect(segments('x\u2060 y')).toEqual(['x\u2060 ', 'y']);
  });

  it('breaks between CJK ideographs but not before closing punctuation or small kana', () => {
    expect(segments('\u65e5\u672c\u8a9e')).toEqual(['\u65e5', '\u672c', '\u8a9e']);
    expect(segments('\u65e5\u672c\u3002\u6b21')).toEqual(['\u65e5', '\u672c\u3002', '\u6b21']);
    expect(segments('\u300c\u65e5\u672c\u300d')).toEqual(['\u300c\u65e5', '\u672c\u300d']);
    expect(segments('\u30ad\u30e3\u30c3\u30c8')).toEqual(['\u30ad\u30e3\u30c3', '\u30c8']);
    expect(segments('abc\u65e5\u672c')).toEqual(['abc', '\u65e5', '\u672c']);
  });

  it('does not split surrogate pairs or detach combining marks', () => {
    const text = '\u{20000}\u{20001}';
    const opps = findBreakOpportunities(text);
    expect(opps[1]).toBe(0);
    expect(opps[2]).toBe(BREAK_ALLOWED);
    expect(segments('e\u0301 x')).toEqual(['e\u0301 ', 'x']);
  });

  it('allows breaks around em dashes and object replacement characters', () => {
    expect(segments('yes\u2014no')).toEqual(['yes', '\u2014', 'no']);
    expect(segments('a\ufffcb')).toEqual(['a', '\ufffc', 'b']);
  });
});
