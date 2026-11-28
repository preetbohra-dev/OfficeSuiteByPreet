import { EditorState, TextSelection } from 'prosemirror-state';
import { describe, expect, it } from 'vitest';
import { createEditorState } from './editor';
import { findMatches, findNext, findState, replaceAll, replaceNext, setFindQuery } from './find';
import { br, doc, img, m, p } from './test-utils';
import { countText, countWords } from './wordcount';

function search(state: EditorState, query: string, options = {}) {
  return state.apply(setFindQuery(state.tr, query, options));
}

describe('find and replace', () => {
  const d = doc(p('Cat cat ', m('bold', 'CAT'), ' concat'), p('the cat'));

  it('finds case-insensitive matches across marks, per paragraph', () => {
    expect(findMatches(d, 'cat').map((x) => d.textBetween(x.from, x.to))).toEqual([
      'Cat',
      'cat',
      'CAT',
      'cat',
      'cat',
    ]);
    expect(findMatches(d, 'cat', { caseSensitive: true })).toHaveLength(3);
    expect(findMatches(d, 'cat', { wholeWord: true })).toHaveLength(4);
    expect(findMatches(d, '')).toEqual([]);
  });

  it('maps positions past inline atoms', () => {
    const withImage = doc(p('a', img({ src: 'x' }), 'b', br(), 'ab'));
    const matches = findMatches(withImage, 'ab');
    expect(matches).toHaveLength(1);
    expect(withImage.textBetween(matches[0]!.from, matches[0]!.to)).toBe('ab');
  });

  it('steps through matches and wraps', () => {
    let s = search(createEditorState(d), 'cat', { wholeWord: true });
    const seen: number[] = [];
    for (let i = 0; i < 5; i++) {
      findNext(1)(s, (tr) => (s = s.apply(tr)));
      seen.push(s.selection.from);
    }
    expect(seen[4]).toBe(seen[0]);
    expect(findState(s)!.current).toBe(0);
    findNext(-1)(s, (tr) => (s = s.apply(tr)));
    expect(findState(s)!.current).toBe(3);
  });

  it('replaces one match at a time, then all', () => {
    let s = search(createEditorState(doc(p('a b a b'))), 'a');
    replaceNext('X')(s, (tr) => (s = s.apply(tr))); // selects the first match
    replaceNext('X')(s, (tr) => (s = s.apply(tr)));
    expect(s.doc.textContent).toBe('X b a b');
    let count = 0;
    replaceAll('', (n) => (count = n))(s, (tr) => (s = s.apply(tr)));
    expect(count).toBe(1);
    expect(s.doc.textContent).toBe('X b  b');
  });

  it('keeps formatting of replaced text', () => {
    let s = search(createEditorState(doc(p(m('bold', 'old')))), 'old');
    s = s.apply(s.tr.setSelection(TextSelection.create(s.doc, 1, 4)));
    replaceNext('new')(s, (tr) => (s = s.apply(tr)));
    expect(s.doc.toJSON()).toEqual(doc(p(m('bold', 'new'))).toJSON());
  });
});

describe('word count', () => {
  it('counts words, characters and paragraphs', () => {
    const counts = countWords(doc(p('Hello,  world!'), p(), p('one-two', br(), 'three')));
    expect(counts).toEqual({ words: 4, characters: 26, charactersNoSpaces: 24, paragraphs: 2 });
  });

  it('counts a range, CJK characters and ignores pictures', () => {
    const d = doc(p('alpha beta gamma'));
    expect(countWords(d, 1, 11).words).toBe(2);
    expect(countText('日本語 text').words).toBe(4);
    expect(countWords(doc(p(img({ src: 'x' }), ' word'))).words).toBe(1);
  });
});
