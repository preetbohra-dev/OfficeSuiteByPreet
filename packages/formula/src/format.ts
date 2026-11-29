import { columnToLetters, quoteSheetName } from './address';
import type { Node, RefPart } from './ast';

const BINARY_PRECEDENCE: Record<string, number> = {
  '=': 1,
  '<>': 1,
  '<': 1,
  '>': 1,
  '<=': 1,
  '>=': 1,
  '&': 2,
  '+': 3,
  '-': 3,
  '*': 4,
  '/': 4,
  '^': 5,
  ':': 8,
};

function precedence(node: Node): number {
  switch (node.type) {
    case 'binary':
      return BINARY_PRECEDENCE[node.op] ?? 0;
    case 'percent':
      return 6;
    case 'unary':
      return 7;
    default:
      return 9;
  }
}

function wrap(node: Node, min: number): string {
  const s = formatFormula(node);
  return precedence(node) < min ? `(${s})` : s;
}

function sheetPrefix(sheet: string | undefined): string {
  return sheet === undefined ? '' : `${quoteSheetName(sheet)}!`;
}

function colText(p: RefPart): string {
  return (p.abs ? '$' : '') + columnToLetters(p.index);
}

function rowText(p: RefPart): string {
  return (p.abs ? '$' : '') + (p.index + 1);
}

function literal(node: Node): string {
  switch (node.type) {
    case 'number':
      return String(node.value).replace('e', 'E');
    case 'string':
      return `"${node.value.replace(/"/g, '""')}"`;
    case 'boolean':
      return node.value ? 'TRUE' : 'FALSE';
    case 'error':
      return node.code;
    default:
      return formatFormula(node);
  }
}

/** Turns an AST back into formula text (without the leading `=`). */
export function formatFormula(node: Node): string {
  switch (node.type) {
    case 'number':
    case 'string':
    case 'boolean':
    case 'error':
      return literal(node);
    case 'ref':
      return sheetPrefix(node.sheet) + colText(node.col) + rowText(node.row);
    case 'range': {
      const { rows, cols } = node;
      let body: string;
      if (rows && cols) {
        body = `${colText(cols[0])}${rowText(rows[0])}:${colText(cols[1])}${rowText(rows[1])}`;
      } else if (cols) {
        body = `${colText(cols[0])}:${colText(cols[1])}`;
      } else if (rows) {
        body = `${rowText(rows[0])}:${rowText(rows[1])}`;
      } else {
        return '#REF!';
      }
      return sheetPrefix(node.sheet) + body;
    }
    case 'name':
      return node.name;
    case 'call':
      if (node.name === 'ANCHORARRAY' && node.args[0]?.type === 'ref') {
        return formatFormula(node.args[0]) + '#';
      }
      return `${node.name}(${node.args.map(formatFormula).join(',')})`;
    case 'unary':
      return node.op + wrap(node.operand, 7);
    case 'percent':
      return wrap(node.operand, 6) + '%';
    case 'binary': {
      const p = BINARY_PRECEDENCE[node.op] ?? 0;
      return wrap(node.left, p) + node.op + wrap(node.right, p + 1);
    }
    case 'array':
      return `{${node.rows.map((r) => r.map(literal).join(',')).join(';')}}`;
    case 'paren':
      return `(${formatFormula(node.expr)})`;
    case 'missing':
      return '';
  }
}
