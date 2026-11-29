import { readXlsx } from '@workdeck/formats-ooxml';
import { Fragment, type Node } from 'prosemirror-model';
import { Plugin, PluginKey, type Command, type EditorState } from 'prosemirror-state';
import { Decoration, DecorationSet } from 'prosemirror-view';
import { schema } from './schema';

/** Recipients for a mail merge: column names and one record per row. */
export interface MergeData {
  fields: string[];
  records: Record<string, string>[];
}

/** Rows of delimited text (RFC 4180 quoting), with the delimiter guessed from the first line. */
function parseDelimited(text: string): string[][] {
  const first = text.split(/\r?\n/, 1)[0] ?? '';
  const delimiter = [',', '\t', ';'].sort(
    (a, b) => first.split(b).length - first.split(a).length,
  )[0]!;
  const rows: string[][] = [];
  let row: string[] = [];
  let cell = '';
  let quoted = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i]!;
    if (quoted) {
      if (ch === '"' && text[i + 1] === '"') {
        cell += '"';
        i++;
      } else if (ch === '"') quoted = false;
      else cell += ch;
    } else if (ch === '"' && cell === '') quoted = true;
    else if (ch === delimiter) {
      row.push(cell);
      cell = '';
    } else if (ch === '\n' || ch === '\r') {
      if (ch === '\r' && text[i + 1] === '\n') i++;
      row.push(cell);
      rows.push(row);
      row = [];
      cell = '';
    } else cell += ch;
  }
  if (cell !== '' || row.length) {
    row.push(cell);
    rows.push(row);
  }
  return rows.filter((r) => r.some((c) => c.trim() !== ''));
}

/** Rows of the first sheet of an .xlsx, as text. */
function xlsxRows(data: Uint8Array): string[][] {
  const sheet = readXlsx(data).sheets[0];
  const rows: string[][] = [];
  for (const cell of sheet?.cells ?? []) {
    const v = cell.value;
    const text = v === null ? '' : typeof v === 'object' ? v.error : String(v);
    (rows[cell.row] ??= [])[cell.col] = text;
  }
  return rows.filter(Boolean).map((r) => Array.from(r, (c) => c ?? ''));
}

/**
 * Recipients from a .csv/.tsv/.txt or .xlsx file: the first row names the fields. Throws when
 * there is no header row.
 */
export function parseMergeData(name: string, data: Uint8Array): MergeData {
  const rows = /\.xlsx$/i.test(name)
    ? xlsxRows(data)
    : parseDelimited(new TextDecoder().decode(data));
  const header = rows[0]?.map((h) => h.trim());
  if (!header?.some(Boolean))
    throw new Error('The recipient list needs a header row naming its columns.');
  const fields = header.map((h, i) => h || `Column${i + 1}`);
  const records = rows
    .slice(1)
    .map((r) => Object.fromEntries(fields.map((f, i) => [f, r[i] ?? ''])));
  return { fields, records };
}

/** Inserts a merge field at the selection. */
export function insertMergeField(name: string): Command {
  return (state, dispatch) => {
    const type = schema.nodes.merge_field!;
    if (!state.selection.$from.parent.inlineContent) return false;
    dispatch?.(state.tr.replaceSelectionWith(type.create({ name })).scrollIntoView());
    return true;
  };
}

/** Field names used in a document, in order of first use. */
export function mergeFieldNames(doc: Node): string[] {
  const out: string[] = [];
  doc.descendants((n) => {
    if (n.type === schema.nodes.merge_field && !out.includes(n.attrs.name as string))
      out.push(n.attrs.name as string);
  });
  return out;
}

/** The document filled in for one record: fields become their values (empty ones vanish). */
function fill(node: Node, record: Record<string, string>): Node | null {
  if (node.type === schema.nodes.merge_field) {
    const value = record[node.attrs.name as string] ?? '';
    return value ? schema.text(value, node.marks) : null;
  }
  if (node.isLeaf) return node;
  const children: Node[] = [];
  node.forEach((child) => {
    const filled = fill(child, record);
    if (filled) children.push(filled);
  });
  return node.copy(Fragment.fromArray(children));
}

/** One document holding a filled-in copy per record, each starting on a new page. */
export function mergeDocument(doc: Node, data: MergeData): Node {
  const blocks: Node[] = [];
  data.records.forEach((record, i) => {
    if (i > 0) blocks.push(schema.nodes.page_break!.create());
    fill(doc, record)!.forEach((block) => blocks.push(block));
  });
  if (!blocks.length) blocks.push(schema.nodes.paragraph!.create());
  return doc.type.create(doc.attrs, blocks);
}

export const mergePreviewKey = new PluginKey<Record<string, string> | null>('mergePreview');

/** Shows a record's values in place of the «field» chips while previewing. */
export function mergePreviewPlugin(): Plugin {
  return new Plugin<Record<string, string> | null>({
    key: mergePreviewKey,
    state: {
      init: () => null,
      apply: (tr, value) => {
        const meta = tr.getMeta(mergePreviewKey) as Record<string, string> | null | undefined;
        return meta === undefined ? value : meta;
      },
    },
    props: {
      decorations(state: EditorState) {
        const record = mergePreviewKey.getState(state);
        if (!record) return null;
        const decorations: Decoration[] = [];
        state.doc.descendants((n, pos) => {
          if (n.type !== schema.nodes.merge_field) return;
          decorations.push(
            Decoration.node(pos, pos + n.nodeSize, {
              class: 'wd-merge-field is-preview',
              'data-value': record[n.attrs.name as string] ?? '',
            }),
          );
        });
        return DecorationSet.create(state.doc, decorations);
      },
    },
  });
}
