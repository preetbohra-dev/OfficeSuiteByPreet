import { ANY_NS, NS } from '../namespaces';
import { el, getAttributeNS, isElement } from '../xml';
import type { XmlElement } from '../xml';
import { xmlParagraphText } from './comments';

const W = ANY_NS.w;

/** A footnote from `word/footnotes.xml`. Its text is plain, one line per paragraph. */
export interface DocxFootnote {
  id: number;
  text: string;
}

/** Reads the ordinary footnotes in a `w:footnotes` root; separators and notices are skipped. */
export function readFootnotes(root: XmlElement): DocxFootnote[] {
  const out: DocxFootnote[] = [];
  for (const f of root.children) {
    if (!isElement(f, W, 'footnote')) continue;
    const type = getAttributeNS(f, W, 'type');
    const id = Number(getAttributeNS(f, W, 'id'));
    if ((type !== undefined && type !== 'normal') || !Number.isInteger(id)) continue;
    const text = f.children
      .filter((p): p is XmlElement => isElement(p, W, 'p'))
      .map(xmlParagraphText)
      .join('\n');
    // Word puts a space between the note's number and its text.
    out.push({ id, text: text.replace(/^ /, '') });
  }
  return out;
}

const preserve = (text: string) => (/^\s|\s$|\s\s/.test(text) ? { 'xml:space': 'preserve' } : {});

/** A `w:footnote` element: the note's number, a space, then its text one paragraph per line. */
export function footnoteXml(f: DocxFootnote): XmlElement {
  return el(
    'w:footnote',
    { 'w:id': f.id },
    f.text
      .split('\n')
      .map((line, i) =>
        el(
          'w:p',
          {},
          el('w:pPr', {}, el('w:pStyle', { 'w:val': 'FootnoteText' })),
          i === 0 &&
            el(
              'w:r',
              {},
              el('w:rPr', {}, el('w:vertAlign', { 'w:val': 'superscript' })),
              el('w:footnoteRef'),
            ),
          el(
            'w:r',
            {},
            el('w:t', preserve(i === 0 ? ` ${line}` : line), i === 0 ? ` ${line}` : line),
          ),
        ),
      ),
  );
}

/** The footnotes part, with the separators Word expects before the notes. */
export function footnotesRoot(notes: XmlElement[]): XmlElement {
  const separator = (id: number, type: string, mark: string) =>
    el('w:footnote', { 'w:type': type, 'w:id': id }, el('w:p', {}, el('w:r', {}, el(mark))));
  return el(
    'w:footnotes',
    { 'xmlns:w': NS.w },
    separator(-1, 'separator', 'w:separator'),
    separator(0, 'continuationSeparator', 'w:continuationSeparator'),
    notes,
  );
}
