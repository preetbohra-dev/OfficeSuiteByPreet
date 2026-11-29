import { NS } from '../namespaces';
import { el, findChild, getAttributeNS, localName, type XmlElement } from '../xml';

/**
 * A page header or footer as plain text: one line per paragraph, with `{PAGE}` and `{NUMPAGES}`
 * standing for page-number fields. `complex` marks content this model can't hold (pictures,
 * tables, other fields); such a header is shown as text and kept as-is unless edited.
 */
export interface DocxHeaderFooter {
  text: string;
  align?: 'left' | 'center' | 'right';
  complex?: boolean;
}

const W = NS.w;
const FIELD_TOKENS: Record<string, string> = { PAGE: '{PAGE}', NUMPAGES: '{NUMPAGES}' };
const ALIGN: Record<string, DocxHeaderFooter['align']> = {
  left: 'left',
  start: 'left',
  center: 'center',
  right: 'right',
  end: 'right',
};

const fieldName = (instr: string) => instr.trim().split(/\s+/)[0]?.toUpperCase() ?? '';

/** Reads a `w:hdr` or `w:ftr` root. */
export function readHeaderFooter(root: XmlElement): DocxHeaderFooter {
  const lines: string[] = [];
  let complex = false;
  let align: DocxHeaderFooter['align'];

  const walk = (node: XmlElement, line: string[], field: { instr: string; showing: boolean }) => {
    for (const c of node.children) {
      if (c.type !== 'element' || c.namespace !== W) {
        if (c.type === 'element' && localName(c.name) !== 'AlternateContent') complex = true;
        continue;
      }
      const local = localName(c.name);
      if (local === 't' && field.showing)
        line.push(c.children.map((t) => (t.type === 'text' ? t.value : '')).join(''));
      else if (local === 'tab') line.push('\t');
      else if (local === 'drawing' || local === 'pict' || local === 'object') complex = true;
      else if (local === 'fldSimple') {
        const token = FIELD_TOKENS[fieldName(getAttributeNS(c, W, 'instr') ?? '')];
        if (token) line.push(token);
        else {
          complex = true;
          walk(c, line, field);
        }
      } else if (local === 'fldChar') {
        const type = getAttributeNS(c, W, 'fldCharType');
        if (type === 'begin') field.instr = '';
        else if (type === 'separate') {
          const token = FIELD_TOKENS[fieldName(field.instr)];
          if (token) line.push(token);
          else complex = true;
          // A page field's cached result ("1") is replaced by the token.
          field.showing = !token;
        } else if (type === 'end') field.showing = true;
      } else if (local === 'instrText') {
        field.instr += c.children.map((t) => (t.type === 'text' ? t.value : '')).join('');
      } else if (local === 'pPr' || local === 'rPr') continue;
      else walk(c, line, field);
    }
  };

  for (const block of root.children) {
    if (block.type !== 'element') continue;
    const local = localName(block.name);
    if (local === 'p') {
      const jc = findChild(findChild(block, W, 'pPr') ?? block, W, 'jc');
      align ??= jc ? ALIGN[getAttributeNS(jc, W, 'val') ?? ''] : undefined;
      const line: string[] = [];
      walk(block, line, { instr: '', showing: true });
      lines.push(line.join(''));
    } else if (local === 'sectPr') continue;
    else complex = true;
  }
  while (lines.length > 1 && lines.at(-1) === '') lines.pop();
  const result: DocxHeaderFooter = { text: lines.join('\n') };
  if (align && align !== 'left') result.align = align;
  if (complex) result.complex = true;
  return result;
}

/** Builds a `w:hdr` (or `w:ftr`) root from text; tokens become real page fields. */
export function headerFooterXml(kind: 'hdr' | 'ftr', value: DocxHeaderFooter): XmlElement {
  const paragraphs = value.text.split('\n').map((line) => {
    const parts = line.split(/(\{PAGE\}|\{NUMPAGES\})/).filter(Boolean);
    return el(
      'w:p',
      {},
      el(
        'w:pPr',
        {},
        el('w:pStyle', { 'w:val': kind === 'hdr' ? 'Header' : 'Footer' }),
        value.align && value.align !== 'left' && el('w:jc', { 'w:val': value.align }),
      ),
      parts.map((part) =>
        part === '{PAGE}' || part === '{NUMPAGES}'
          ? el(
              'w:fldSimple',
              { 'w:instr': part === '{PAGE}' ? ' PAGE ' : ' NUMPAGES ' },
              el('w:r', {}, el('w:t', {}, '1')),
            )
          : el('w:r', {}, el('w:t', /^\s|\s$/.test(part) ? { 'xml:space': 'preserve' } : {}, part)),
      ),
    );
  });
  return el(`w:${kind}`, { 'xmlns:w': W }, paragraphs);
}
