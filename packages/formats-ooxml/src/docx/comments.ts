import { ANY_NS, NS } from '../namespaces';
import { el, getAttributeNS, inNamespace, isElement, localName, textContent } from '../xml';
import type { XmlElement } from '../xml';

const W = ANY_NS.w;

/** A comment from `word/comments.xml`. Its text is plain, one line per paragraph. */
export interface DocxComment {
  id: number;
  author: string;
  initials?: string;
  /** ISO 8601 date-time, as Word writes it. */
  date?: string;
  text: string;
}

/** Plain text of a `w:p`: text, tabs and breaks. */
export function xmlParagraphText(p: XmlElement): string {
  let out = '';
  const walk = (node: XmlElement) => {
    for (const c of node.children) {
      if (c.type !== 'element' || !inNamespace(c, W)) continue;
      const local = localName(c.name);
      if (local === 't') out += textContent(c);
      else if (local === 'tab') out += '\t';
      else if (local === 'br' || local === 'cr') out += '\n';
      else if (local !== 'rPr' && local !== 'pPr') walk(c);
    }
  };
  walk(p);
  return out;
}

/** Reads the comments in a `w:comments` root, skipping any without a numeric id. */
export function readComments(root: XmlElement): DocxComment[] {
  const out: DocxComment[] = [];
  for (const c of root.children) {
    if (!isElement(c, W, 'comment')) continue;
    const id = Number(getAttributeNS(c, W, 'id'));
    if (!Number.isInteger(id)) continue;
    const comment: DocxComment = {
      id,
      author: getAttributeNS(c, W, 'author') ?? '',
      text: c.children
        .filter((p): p is XmlElement => isElement(p, W, 'p'))
        .map(xmlParagraphText)
        .join('\n'),
    };
    const initials = getAttributeNS(c, W, 'initials');
    const date = getAttributeNS(c, W, 'date');
    if (initials) comment.initials = initials;
    if (date) comment.date = date;
    out.push(comment);
  }
  return out;
}

/** A `w:comment` element holding the comment's text, one paragraph per line. */
export function commentXml(c: DocxComment): XmlElement {
  return el(
    'w:comment',
    { 'w:id': c.id, 'w:author': c.author, 'w:date': c.date, 'w:initials': c.initials },
    c.text
      .split('\n')
      .map((line) =>
        el(
          'w:p',
          {},
          el(
            'w:r',
            {},
            el('w:t', /^\s|\s$|\s\s/.test(line) ? { 'xml:space': 'preserve' } : {}, line),
          ),
        ),
      ),
  );
}

export function commentsRoot(comments: XmlElement[]): XmlElement {
  return el('w:comments', { 'xmlns:w': NS.w }, comments);
}
