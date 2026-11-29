import { describe, expect, it } from 'vitest';
import { findMatches, fitWidthZoom } from './search';

describe('findMatches', () => {
  it('finds every occurrence across pages, ignoring case and broken white space', () => {
    const pages = ['Total revenue\nfor the year', 'no hits', 'Revenue grew. REVENUE fell.'];
    expect(findMatches(pages, 'revenue')).toEqual([
      { page: 0, index: 0 },
      { page: 2, index: 0 },
      { page: 2, index: 1 },
    ]);
    expect(findMatches(pages, 'revenue  for')).toEqual([{ page: 0, index: 0 }]);
  });

  it('finds nothing for empty or missing text', () => {
    expect(findMatches(['abc'], '   ')).toEqual([]);
    expect(findMatches([], 'x')).toEqual([]);
    expect(findMatches(['aaaa'], 'aa')).toHaveLength(2);
  });
});

describe('fitWidthZoom', () => {
  it('fits a page to the available width within the zoom limits', () => {
    expect(fitWidthZoom(612, 816)).toBe(100);
    expect(fitWidthZoom(612, 408)).toBe(50);
    expect(fitWidthZoom(612, 100_000)).toBe(500);
    expect(fitWidthZoom(0, 800)).toBe(100);
  });
});
