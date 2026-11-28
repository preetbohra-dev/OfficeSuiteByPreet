import type { Mark, Node } from 'prosemirror-model';
import { schema } from '../schema';

/**
 * A small CommonMark/GFM subset converter, enough for what Writer can express: headings,
 * quotes, paragraphs with bold/italic/strike/code/links/images/hard breaks, nested bullet and
 * numbered lists, pipe tables and page breaks (written as thematic breaks).
 */

const HEADING_PREFIX: Record<string, string> = {
  Title: '# ',
  Heading1: '# ',
  Heading2: '## ',
  Heading3: '### ',
};

const CODE_FONT = 'Consolas';

// ---------------------------------------------------------------------------------------------
// Serialiser
// ---------------------------------------------------------------------------------------------

function escapeText(text: string, inTable: boolean): string {
  const escaped = text.replace(/[\\`*_[\]~<]/g, '\\$&');
  return inTable ? escaped.replace(/\|/g, '\\|') : escaped;
}

interface MdMark {
  key: string;
  open: string;
  close: string;
}

function mdMarks(marks: readonly Mark[]): MdMark[] {
  const out: MdMark[] = [];
  const link = marks.find((m) => m.type.name === 'link');
  if (link) {
    const href = String(link.attrs.href).replace(/[()\s]/g, encodeURIComponent);
    out.push({ key: `link:${href}`, open: '[', close: `](${href})` });
  }
  if (marks.some((m) => m.type.name === 'bold')) out.push({ key: 'bold', open: '**', close: '**' });
  if (marks.some((m) => m.type.name === 'italic')) out.push({ key: 'em', open: '*', close: '*' });
  if (marks.some((m) => m.type.name === 'strike')) out.push({ key: 's', open: '~~', close: '~~' });
  return out;
}

function isCode(marks: readonly Mark[]): boolean {
  return marks.some((m) => m.type.name === 'font_family' && m.attrs.family === CODE_FONT);
}

/** Inline content as Markdown. Spaces at mark edges move outside the delimiters. */
function inlineMarkdown(node: Node, indent: string, inTable = false): string {
  let out = '';
  let open: MdMark[] = [];
  let pendingSpace = '';
  const closeFrom = (index: number) => {
    for (let i = open.length - 1; i >= index; i--) out += open[i]!.close;
    open = open.slice(0, index);
  };
  node.forEach((child) => {
    const wanted = child.isText || child.type.name === 'image' ? mdMarks(child.marks) : open;
    let keep = 0;
    while (keep < open.length && keep < wanted.length && open[keep]!.key === wanted[keep]!.key) {
      keep++;
    }
    if (keep < open.length) closeFrom(keep);
    out += pendingSpace;
    pendingSpace = '';
    let text: string;
    if (child.isText) {
      text = isCode(child.marks)
        ? '`' + child.text!.replace(/`/g, '') + '`'
        : escapeText(child.text!, inTable);
    } else if (child.type.name === 'hard_break') {
      text = inTable ? ' ' : '\\\n' + indent;
    } else if (child.type.name === 'image') {
      const size = `${round(child.attrs.width as number)}x${round(child.attrs.height as number)}`;
      text = `![${escapeText(String(child.attrs.alt), inTable)}](${child.attrs.src} "${size}")`;
    } else text = '';
    if (wanted.length > keep) {
      const lead = /^\s*/.exec(text)![0];
      out += lead;
      text = text.slice(lead.length);
      for (const m of wanted.slice(keep)) out += m.open;
      open = wanted;
    }
    const trail = open.length ? /\s*$/.exec(text)![0] : '';
    out += text.slice(0, text.length - trail.length);
    pendingSpace = trail;
  });
  closeFrom(0);
  return out + pendingSpace;
}

const round = (n: number) => Math.round(n * 100) / 100;

/** Escapes text that would otherwise start a block construct. */
function escapeLineStart(text: string): string {
  if (/^\d+[.)]/.test(text)) return text.replace(/^(\d+)([.)])/, '$1\\$2');
  if (/^([#>+-]|={3,})/.test(text)) return '\\' + text;
  return text;
}

function paragraphMarkdown(node: Node, indent: string): string {
  const style = node.attrs.style as string;
  const body = escapeLineStart(inlineMarkdown(node, indent));
  if (HEADING_PREFIX[style]) return HEADING_PREFIX[style] + body.replace(/\\\n\s*/g, ' ');
  if (style === 'Quote') return '> ' + body.replace(/\n/g, '\n> ');
  return body;
}

function tableMarkdown(node: Node): string[] {
  const rows: string[][] = [];
  node.forEach((row) => {
    const cells: string[] = [];
    row.forEach((cell) => {
      const parts: string[] = [];
      cell.forEach((child) => {
        if (child.type.name === 'paragraph') parts.push(inlineMarkdown(child, '', true));
      });
      cells.push(parts.join(' ') || ' ');
    });
    rows.push(cells);
  });
  const width = Math.max(1, ...rows.map((r) => r.length));
  const line = (cells: string[]) =>
    '| ' + Array.from({ length: width }, (_, i) => cells[i] ?? ' ').join(' | ') + ' |';
  const [head = [], ...body] = rows;
  return [line(head), line(Array.from({ length: width }, () => '---')), ...body.map(line)];
}

function blockMarkdown(node: Node, indent: string): string[] {
  switch (node.type.name) {
    case 'paragraph':
      return [paragraphMarkdown(node, indent)];
    case 'page_break':
      return ['---'];
    case 'table':
      return tableMarkdown(node);
    case 'bullet_list':
    case 'ordered_list': {
      const ordered = node.type.name === 'ordered_list';
      const lines: string[] = [];
      node.forEach((item, _offset, index) => {
        const marker = ordered ? `${(node.attrs.order as number) + index}. ` : '- ';
        const inner = indent + ' '.repeat(marker.length);
        item.forEach((child, _o, i) => {
          const childLines = blockMarkdown(child, inner);
          if (i === 0) {
            lines.push(indent + marker + childLines[0]);
            lines.push(...childLines.slice(1).map((l) => inner + l));
          } else {
            const nested = child.type.name === 'bullet_list' || child.type.name === 'ordered_list';
            if (!nested) lines.push('');
            // Nested lists already carry their indent.
            lines.push(...childLines.map((l) => (nested ? l : inner + l)));
          }
        });
      });
      return lines;
    }
    default:
      return [];
  }
}

/** Serialises a document as Markdown. */
export function docToMarkdown(doc: Node): string {
  const blocks: string[] = [];
  doc.forEach((block) => {
    const lines = blockMarkdown(block, '');
    if (block.type.name === 'paragraph' && lines[0] === '') return;
    blocks.push(lines.join('\n'));
  });
  return blocks.join('\n\n') + '\n';
}

// ---------------------------------------------------------------------------------------------
// Parser
// ---------------------------------------------------------------------------------------------

const LIST_RE = /^( *)([-*+]|\d{1,9}[.)])( +|$)(.*)$/;
const HEADING_RE = /^ {0,3}(#{1,6})(?:\s+(.*?))?(?:\s+#+)?\s*$/;
const HR_RE = /^ {0,3}([-*_])(?: *\1){2,} *$/;
const FENCE_RE = /^ {0,3}(```|~~~)/;
const TABLE_DIVIDER_RE = /^\s*\|?\s*:?-+:?\s*(\|\s*:?-+:?\s*)*\|?\s*$/;

const isBlank = (line: string) => /^\s*$/.test(line);
const indentOf = (line: string) => /^ */.exec(line)![0].length;

function startsBlock(line: string, next: string | undefined): boolean {
  return (
    HEADING_RE.test(line) ||
    HR_RE.test(line) ||
    FENCE_RE.test(line) ||
    /^ {0,3}>/.test(line) ||
    LIST_RE.test(line) ||
    (line.includes('|') && next !== undefined && TABLE_DIVIDER_RE.test(next))
  );
}

function withMarks(marks: readonly Mark[], extra: Mark): readonly Mark[] {
  return extra.addToSet(marks);
}

/** Index of the closing delimiter, skipping escapes, code spans and (for `*`) `**` pairs. */
function findClose(text: string, from: number, delim: string): number {
  for (let i = from; i < text.length; i++) {
    const ch = text[i]!;
    if (ch === '\\') {
      i++;
      continue;
    }
    if (ch === '`') {
      const end = text.indexOf('`', i + 1);
      if (end > 0) i = end;
      continue;
    }
    if (text.startsWith(delim, i)) {
      if (delim.length === 1 && text[i + 1] === delim) {
        // A doubled delimiter inside single emphasis: skip the whole strong span.
        const end = findClose(text, i + 2, delim + delim);
        if (end > 0) {
          i = end + 1;
          continue;
        }
      }
      if (i > from && !/\s/.test(text[i - 1]!)) {
        if (delim[0] === '_' && /\w/.test(text[i + delim.length] ?? '')) continue;
        // In a run like `***`, the outer (doubled) delimiter closes last.
        let end = i;
        while (delim.length === 2 && text[end + delim.length] === delim[0]) end++;
        return end;
      }
    }
  }
  return -1;
}

/** `[...]` with nesting; returns the index of the closing bracket. */
function findBracket(text: string, from: number): number {
  let depth = 0;
  for (let i = from; i < text.length; i++) {
    const ch = text[i]!;
    if (ch === '\\') i++;
    else if (ch === '[') depth++;
    else if (ch === ']' && depth-- === 0) return i;
  }
  return -1;
}

function parseInline(text: string, marks: readonly Mark[] = []): Node[] {
  const out: Node[] = [];
  let buffer = '';
  const flush = () => {
    if (buffer) out.push(schema.text(buffer, marks));
    buffer = '';
  };
  for (let i = 0; i < text.length;) {
    const ch = text[i]!;
    const rest = text.slice(i);
    if (ch === '\\' && i + 1 < text.length && /[!-/:-@[-`{-~]/.test(text[i + 1]!)) {
      buffer += text[i + 1];
      i += 2;
      continue;
    }
    if (ch === '\n') {
      flush();
      out.push(schema.nodes.hard_break!.create());
      i++;
      continue;
    }
    if (ch === '`') {
      const end = text.indexOf('`', i + 1);
      if (end > i + 1) {
        flush();
        const code = schema.marks.font_family!.create({ family: CODE_FONT });
        out.push(schema.text(text.slice(i + 1, end), withMarks(marks, code)));
        i = end + 1;
        continue;
      }
    }
    if (rest.startsWith('![') || ch === '[') {
      const image = ch === '!';
      const close = findBracket(text, i + (image ? 2 : 1));
      const target =
        close > 0 ? /^\(\s*(\S*?)\s*(?:"([^"]*)")?\s*\)/.exec(text.slice(close + 1)) : null;
      if (target) {
        flush();
        const label = text.slice(i + (image ? 2 : 1), close);
        const href = target[1]!;
        if (image) {
          const size = /^([\d.]+)x([\d.]+)$/.exec(target[2] ?? '');
          out.push(
            schema.nodes.image!.create({
              src: href,
              alt: label.replace(/\\(.)/g, '$1'),
              width: size ? Number(size[1]) : 144,
              height: size ? Number(size[2]) : 108,
            }),
          );
        } else {
          const link = schema.marks.link!.create({ href: decodeURI(href) });
          out.push(...parseInline(label, withMarks(marks, link)));
        }
        i = close + 1 + target[0].length;
        continue;
      }
    }
    const delim = rest.startsWith('**')
      ? '**'
      : rest.startsWith('__')
        ? '__'
        : rest.startsWith('~~')
          ? '~~'
          : ch === '*' || ch === '_'
            ? ch
            : '';
    const canOpen =
      delim &&
      !/\s/.test(text[i + delim.length] ?? ' ') &&
      !(delim[0] === '_' && /\w/.test(text[i - 1] ?? ''));
    if (canOpen) {
      const end = findClose(text, i + delim.length, delim);
      if (end > 0) {
        flush();
        const type = delim === '~~' ? 'strike' : delim.length === 2 ? 'bold' : ('italic' as const);
        const mark = schema.marks[type]!.create();
        out.push(...parseInline(text.slice(i + delim.length, end), withMarks(marks, mark)));
        i = end + delim.length;
        continue;
      }
    }
    buffer += ch;
    i++;
  }
  flush();
  return out;
}

function paragraph(text: string, style = 'Normal'): Node {
  const content = parseInline(text);
  return schema.nodes.paragraph!.create(style === 'Normal' ? null : { style }, content);
}

function splitRow(line: string): string[] {
  let body = line.trim();
  if (body.startsWith('|')) body = body.slice(1);
  if (body.endsWith('|') && !body.endsWith('\\|')) body = body.slice(0, -1);
  const cells: string[] = [];
  let current = '';
  for (let i = 0; i < body.length; i++) {
    if (body[i] === '\\' && body[i + 1] === '|') {
      current += '\\|';
      i++;
    } else if (body[i] === '|') {
      cells.push(current.trim());
      current = '';
    } else current += body[i];
  }
  cells.push(current.trim());
  return cells;
}

function tableNode(rows: string[][]): Node {
  const width = Math.max(...rows.map((r) => r.length));
  const cell = schema.nodes.table_cell!;
  return schema.nodes.table!.create(
    null,
    rows.map((cells) =>
      schema.nodes.table_row!.create(
        null,
        Array.from({ length: width }, (_, i) => cell.create(null, paragraph(cells[i] ?? ''))),
      ),
    ),
  );
}

/** Joins paragraph lines: a trailing backslash or two spaces is a hard break. */
function joinLines(lines: string[]): string {
  let out = '';
  lines.forEach((raw, i) => {
    const line = i === 0 ? raw.replace(/^ {0,3}/, '') : raw.trim();
    if (i === lines.length - 1) out += line.trimEnd();
    else if (/\\$/.test(line)) out += line.slice(0, -1) + '\n';
    else if (/ {2,}$/.test(raw)) out += line.trimEnd() + '\n';
    else out += line.trimEnd() + ' ';
  });
  return out;
}

function parseList(lines: string[], start: number, out: Node[]): number {
  const first = LIST_RE.exec(lines[start]!)!;
  const base = first[1]!.length;
  const ordered = /\d/.test(first[2]!);
  const items: Node[] = [];
  let i = start;
  while (i < lines.length) {
    const m = LIST_RE.exec(lines[i]!);
    if (!m || m[1]!.length !== base || /\d/.test(m[2]!) !== ordered) break;
    const contentIndent = base + m[2]!.length + Math.min(Math.max(m[3]!.length, 1), 4);
    const itemLines = [m[4]!];
    i++;
    while (i < lines.length) {
      const line = lines[i]!;
      if (isBlank(line)) {
        let j = i + 1;
        while (j < lines.length && isBlank(lines[j]!)) j++;
        if (j < lines.length && indentOf(lines[j]!) >= contentIndent) {
          itemLines.push(...lines.slice(i, j).map(() => ''));
          i = j;
          continue;
        }
        break;
      }
      const indent = indentOf(line);
      if (indent > base) itemLines.push(line.slice(Math.min(indent, contentIndent)));
      else if (!startsBlock(line, lines[i + 1])) itemLines.push(line.trim());
      else break;
      i++;
    }
    const content = parseBlocks(itemLines);
    if (content[0]?.type.name !== 'paragraph') content.unshift(schema.nodes.paragraph!.create());
    items.push(schema.nodes.list_item!.create(null, content));
  }
  out.push(
    ordered
      ? schema.nodes.ordered_list!.create({ order: Number.parseInt(first[2]!, 10) || 1 }, items)
      : schema.nodes.bullet_list!.create(null, items),
  );
  return i;
}

function parseBlocks(lines: string[]): Node[] {
  const out: Node[] = [];
  let i = 0;
  while (i < lines.length) {
    const line = lines[i]!;
    if (isBlank(line)) {
      i++;
      continue;
    }
    const heading = HEADING_RE.exec(line);
    if (heading) {
      const level = Math.min(heading[1]!.length, 3);
      out.push(paragraph(heading[2] ?? '', `Heading${level}`));
      i++;
      continue;
    }
    if (HR_RE.test(line)) {
      out.push(schema.nodes.page_break!.create());
      i++;
      continue;
    }
    const fence = FENCE_RE.exec(line);
    if (fence) {
      i++;
      const code = schema.marks.font_family!.create({ family: CODE_FONT });
      while (i < lines.length && !lines[i]!.trimStart().startsWith(fence[1]!)) {
        const text = lines[i]!;
        out.push(
          schema.nodes.paragraph!.create(
            { style: 'NoSpacing' },
            text ? schema.text(text, [code]) : null,
          ),
        );
        i++;
      }
      i++;
      continue;
    }
    if (/^ {0,3}>/.test(line)) {
      const quoted: string[] = [];
      while (i < lines.length && /^ {0,3}>/.test(lines[i]!)) {
        quoted.push(lines[i]!.replace(/^ {0,3}> ?/, ''));
        i++;
      }
      for (const node of parseBlocks(quoted)) {
        out.push(
          node.type.name === 'paragraph'
            ? schema.nodes.paragraph!.create({ ...node.attrs, style: 'Quote' }, node.content)
            : node,
        );
      }
      continue;
    }
    if (line.includes('|') && i + 1 < lines.length && TABLE_DIVIDER_RE.test(lines[i + 1]!)) {
      const rows = [splitRow(line)];
      i += 2;
      while (i < lines.length && lines[i]!.includes('|') && !isBlank(lines[i]!)) {
        rows.push(splitRow(lines[i]!));
        i++;
      }
      out.push(tableNode(rows));
      continue;
    }
    if (LIST_RE.test(line) && LIST_RE.exec(line)![4] !== undefined) {
      i = parseList(lines, i, out);
      continue;
    }
    const para = [line];
    i++;
    while (i < lines.length && !isBlank(lines[i]!) && !startsBlock(lines[i]!, lines[i + 1])) {
      para.push(lines[i]!);
      i++;
    }
    out.push(paragraph(joinLines(para)));
  }
  return out;
}

/** Parses Markdown into a document. */
export function markdownToDoc(markdown: string): Node {
  const lines = markdown
    .replace(/^\uFEFF/, '')
    .replace(/\r\n?/g, '\n')
    .replace(/^\t+/gm, (tabs) => '    '.repeat(tabs.length));
  const blocks = parseBlocks(lines.split('\n'));
  if (!blocks.length) blocks.push(schema.nodes.paragraph!.create());
  return schema.topNodeType.create(null, blocks);
}
