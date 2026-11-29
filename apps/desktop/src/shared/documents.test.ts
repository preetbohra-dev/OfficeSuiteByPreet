import { describe, expect, it } from 'vitest';
import {
  addRecent,
  baseName,
  kindFromPath,
  RECENT_LIMIT,
  sortRecent,
  targetFromSearch,
  targetToQuery,
} from './documents';

describe('kindFromPath', () => {
  it('maps extensions to apps, ignoring case', () => {
    expect(kindFromPath('C:\\Docs\\Report.DOCX')).toBe('writer');
    expect(kindFromPath('/Users/a/budget.xlsx')).toBe('sheets');
    expect(kindFromPath('/Users/a/deck.pptx')).toBe('slides');
    expect(kindFromPath('/Users/a/photo.png')).toBeUndefined();
    expect(kindFromPath('/Users/a/.docx')).toBeUndefined();
  });

  it('takes the name from either separator', () => {
    expect(baseName('C:\\a\\b.docx')).toBe('b.docx');
    expect(baseName('/a/b.docx')).toBe('b.docx');
  });
});

describe('recent files', () => {
  it('moves a reopened file to the top without duplicating it, case-insensitively', () => {
    let list = addRecent([], 'C:\\a.docx', 1);
    list = addRecent(list, 'C:\\b.xlsx', 2);
    list = addRecent(list, 'c:\\A.docx', 3);
    expect(list.map((f) => f.path)).toEqual(['c:\\A.docx', 'C:\\b.xlsx']);
  });

  it('keeps pins and sorts them first', () => {
    const list = addRecent(
      [{ path: '/a.docx', name: 'a.docx', kind: 'writer', openedAt: 1, pinned: true }],
      '/b.docx',
      2,
    );
    expect(sortRecent(list).map((f) => f.name)).toEqual(['a.docx', 'b.docx']);
    expect(addRecent(list, '/a.docx', 3)[0]?.pinned).toBe(true);
  });

  it('ignores unsupported files and caps the list', () => {
    expect(addRecent([], '/x.png', 1)).toEqual([]);
    let list: ReturnType<typeof addRecent> = [];
    for (let i = 0; i < RECENT_LIMIT + 5; i++) list = addRecent(list, `/f${i}.docx`, i);
    expect(list).toHaveLength(RECENT_LIMIT);
  });
});

describe('window targets', () => {
  it('round-trips through the query string', () => {
    const query = new URLSearchParams(targetToQuery({ view: 'sheets', path: 'C:\\a b.xlsx' }));
    expect(targetFromSearch(`?${query}`)).toEqual({ view: 'sheets', path: 'C:\\a b.xlsx' });
    expect(targetFromSearch('?view=evil')).toEqual({ view: 'home' });
    const recovered = new URLSearchParams(
      targetToQuery({ view: 'slides', recovered: '0f3c0d0e-1111-4222-8333-944455556666' }),
    );
    expect(targetFromSearch(`?${recovered}`)).toEqual({
      view: 'slides',
      recovered: '0f3c0d0e-1111-4222-8333-944455556666',
    });
  });
});
