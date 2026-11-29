import { describe, expect, it } from 'vitest';
import { snippet } from './search';

describe('snippet', () => {
  it('shows the match with words around it, cut at spaces', () => {
    const text = 'The quarterly revenue grew strongly across every region we serve this year.';
    expect(snippet(text, 'REVENUE', 12)).toEqual({
      before: '…quarterly ',
      match: 'revenue',
      after: ' grew…',
    });
    expect(snippet('a\n\nb  c', 'b c')).toEqual({ before: 'a ', match: 'b c', after: '' });
  });

  it('finds nothing for missing or empty text', () => {
    expect(snippet('hello', 'bye')).toBeUndefined();
    expect(snippet('hello', '  ')).toBeUndefined();
  });
});
