import type { Node } from 'prosemirror-model';

export interface WordCount {
  words: number;
  /** Characters excluding spaces and line breaks. */
  charactersNoSpaces: number;
  /** Characters including spaces, excluding paragraph and line breaks. */
  characters: number;
  /** Non-empty paragraphs. */
  paragraphs: number;
}

// CJK ideographs, kana and hangul count one word per character, as in Word.
const CJK = '\\u3040-\\u30ff\\u3400-\\u4dbf\\u4e00-\\u9fff\\uf900-\\ufaff\\uac00-\\ud7af';
const WORD_RE = new RegExp(`[${CJK}]|[^\\s${CJK}]+`, 'g');

export function countText(text: string): Omit<WordCount, 'paragraphs'> {
  const chars = [...text.replace(/[\n\r￼]/g, '')];
  return {
    words: text.match(WORD_RE)?.filter((w) => w !== '￼').length ?? 0,
    characters: chars.length,
    charactersNoSpaces: chars.filter((c) => !/\s/.test(c)).length,
  };
}

/** Word, character and paragraph counts for the document, or for the range `from..to`. */
export function countWords(doc: Node, from = 0, to = doc.content.size): WordCount {
  const total: WordCount = { words: 0, characters: 0, charactersNoSpaces: 0, paragraphs: 0 };
  doc.nodesBetween(from, to, (node, pos) => {
    if (!node.isTextblock) return true;
    const start = Math.max(from, pos + 1);
    const end = Math.min(to, pos + 1 + node.content.size);
    const text = doc.textBetween(start, Math.max(start, end), '\n', (leaf) =>
      leaf.type.name === 'hard_break' ? '\n' : '￼',
    );
    const counts = countText(text);
    total.words += counts.words;
    total.characters += counts.characters;
    total.charactersNoSpaces += counts.charactersNoSpaces;
    if (/\S/.test(text)) total.paragraphs++;
    return false;
  });
  return total;
}
