import type { Mark, Node } from 'prosemirror-model';
import { schema } from './schema';

/** Tiny document builders for tests. */

type Child = Node | string;

const toNodes = (children: Child[], marks?: readonly Mark[]) =>
  children.filter((c) => c !== '').map((c) => (typeof c === 'string' ? schema.text(c, marks) : c));

export const doc = (...children: Node[]) => schema.topNodeType.create(null, children);
export const docWith = (attrs: Record<string, unknown>, ...children: Node[]) =>
  schema.topNodeType.create(attrs, children);
export const p = (...children: Child[]) => schema.nodes.paragraph!.create(null, toNodes(children));
export const pa = (attrs: Record<string, unknown>, ...children: Child[]) =>
  schema.nodes.paragraph!.create(attrs, toNodes(children));
export const ul = (...items: Node[]) => schema.nodes.bullet_list!.create(null, items);
export const ol = (order: number, ...items: Node[]) =>
  schema.nodes.ordered_list!.create({ order }, items);
export const li = (...children: Node[]) => schema.nodes.list_item!.create(null, children);
export const br = () => schema.nodes.hard_break!.create();
export const pageBreak = () => schema.nodes.page_break!.create();
export const img = (attrs: Record<string, unknown>) => schema.nodes.image!.create(attrs);
export const table = (...rows: Node[]) => schema.nodes.table!.create(null, rows);
export const tr = (...cells: Node[]) => schema.nodes.table_row!.create(null, cells);
export const td = (attrs: Record<string, unknown> | null, ...content: Node[]) =>
  schema.nodes.table_cell!.create(attrs, content);
export const th = (attrs: Record<string, unknown> | null, ...content: Node[]) =>
  schema.nodes.table_header!.create(attrs, content);

/** Text with marks: `m('bold', 'x')` or `m(['font_size', { size: 14 }], 'x')`. */
export function m(...args: [...(string | [string, Record<string, unknown>])[], string]): Node {
  const text = args.at(-1) as string;
  const marks = (args.slice(0, -1) as (string | [string, Record<string, unknown>])[]).map((spec) =>
    typeof spec === 'string' ? schema.mark(spec) : schema.mark(spec[0], spec[1]),
  );
  return schema.text(text, sortMarks(marks));
}

function sortMarks(marks: Mark[]): Mark[] {
  let set: readonly Mark[] = [];
  for (const mark of marks) set = mark.addToSet(set);
  return [...set];
}
