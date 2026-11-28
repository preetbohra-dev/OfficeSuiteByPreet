import type { Node } from 'prosemirror-model';
import { schema } from '../schema';

/** Plain text of a paragraph: line breaks become newlines, pictures are dropped. */
export function paragraphText(node: Node): string {
  let out = '';
  node.forEach((child) => {
    if (child.isText) out += child.text;
    else if (child.type.name === 'hard_break') out += '\n';
  });
  return out;
}

function blockLines(node: Node, out: string[], prefix: string): void {
  switch (node.type.name) {
    case 'paragraph':
      out.push(prefix + paragraphText(node).replace(/\n/g, '\n' + ' '.repeat(prefix.length)));
      break;
    case 'page_break':
      out.push('\f');
      break;
    case 'bullet_list':
    case 'ordered_list': {
      const ordered = node.type.name === 'ordered_list';
      const indent = ' '.repeat(prefix.length);
      node.forEach((item, _offset, index) => {
        const marker = ordered ? `${(node.attrs.order as number) + index}. ` : '• ';
        item.forEach((child, _o, i) =>
          blockLines(child, out, i === 0 ? indent + marker : indent + ' '.repeat(marker.length)),
        );
      });
      break;
    }
    case 'table':
      node.forEach((row) => {
        const cells: string[] = [];
        row.forEach((cell) => {
          const parts: string[] = [];
          cell.forEach((child) => blockLines(child, parts, ''));
          cells.push(parts.join(' ').replace(/[\t\n]/g, ' '));
        });
        out.push(prefix + cells.join('\t'));
      });
      break;
  }
}

/** Plain text export: one line per paragraph, tab-separated table cells, `\f` page breaks. */
export function docToText(doc: Node): string {
  const lines: string[] = [];
  doc.forEach((block) => blockLines(block, lines, ''));
  return lines.join('\n').replace(/\n?\f\n?/g, '\f');
}

/** Plain text import: each line is a paragraph; form feeds are page breaks. */
export function textToDoc(text: string): Node {
  const normalized = text.replace(/^\uFEFF/, '').replace(/\r\n?/g, '\n');
  const blocks: Node[] = [];
  normalized.split('\f').forEach((page, i) => {
    if (i > 0) blocks.push(schema.nodes.page_break!.create());
    if (page === '' && i > 0) return;
    for (const line of page.split('\n')) {
      blocks.push(schema.nodes.paragraph!.create(null, line ? schema.text(line) : null));
    }
  });
  if (!blocks.length || blocks.at(-1)!.type.name === 'page_break') {
    blocks.push(schema.nodes.paragraph!.create());
  }
  return schema.topNodeType.create(null, blocks);
}
