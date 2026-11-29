import type { BinaryOp, Node } from './ast';
import { FormulaParseError, tokenize, type Token } from './lexer';

export { FormulaParseError } from './lexer';

const COMPARISON = new Set(['=', '<>', '<', '>', '<=', '>=']);

/**
 * Parses an Excel formula into an AST. A leading `=` is optional.
 *
 * Precedence, loosest first: comparison, `&`, `+ -`, `* /`, `^`, `%`, unary `+ -`, `:`.
 * Unary minus binds tighter than `^`, as in Excel (`-2^2` is 4).
 */
export function parse(formula: string): Node {
  const src = formula.startsWith('=') ? formula.slice(1) : formula;
  const p = new Parser(tokenize(src));
  const node = p.expression();
  p.expectEnd();
  return node;
}

class Parser {
  private i = 0;

  constructor(private readonly tokens: Token[]) {}

  private peek(): Token {
    return this.tokens[this.i]!;
  }

  private next(): Token {
    return this.tokens[this.i++]!;
  }

  private isOp(...ops: string[]): string | undefined {
    const t = this.peek();
    return t.type === 'op' && ops.includes(t.op) ? t.op : undefined;
  }

  private expect(type: Token['type']): Token {
    const t = this.next();
    if (t.type !== type) throw new FormulaParseError(`Expected '${type}'`, t.pos);
    return t;
  }

  expectEnd(): void {
    const t = this.peek();
    if (t.type !== 'eof') throw new FormulaParseError('Unexpected token', t.pos);
  }

  expression(): Node {
    return this.comparison();
  }

  private binaryLevel(ops: string[], operand: () => Node): Node {
    let left = operand();
    for (let op = this.isOp(...ops); op; op = this.isOp(...ops)) {
      this.next();
      left = { type: 'binary', op: op as BinaryOp, left, right: operand() };
    }
    return left;
  }

  private comparison(): Node {
    return this.binaryLevel([...COMPARISON], () => this.concat());
  }

  private concat(): Node {
    return this.binaryLevel(['&'], () => this.additive());
  }

  private additive(): Node {
    return this.binaryLevel(['+', '-'], () => this.multiplicative());
  }

  private multiplicative(): Node {
    return this.binaryLevel(['*', '/'], () => this.power());
  }

  private power(): Node {
    return this.binaryLevel(['^'], () => this.percent());
  }

  private percent(): Node {
    let node = this.unary();
    while (this.isOp('%')) {
      this.next();
      node = { type: 'percent', operand: node };
    }
    return node;
  }

  private unary(): Node {
    const op = this.isOp('+', '-');
    if (op) {
      this.next();
      return { type: 'unary', op: op as '+' | '-', operand: this.unary() };
    }
    return this.range();
  }

  private range(): Node {
    return this.binaryLevel([':'], () => this.primary());
  }

  private primary(): Node {
    const t = this.next();
    switch (t.type) {
      case 'number':
        return { type: 'number', value: t.value };
      case 'string':
        return { type: 'string', value: t.value };
      case 'error':
        return { type: 'error', code: t.code };
      case 'ref':
        if (this.isOp('#')) {
          this.next();
          return { type: 'call', name: 'ANCHORARRAY', args: [t.node] };
        }
        return t.node;
      case 'ident': {
        const upper = t.name.toUpperCase();
        if (upper === 'TRUE' || upper === 'FALSE')
          return { type: 'boolean', value: upper === 'TRUE' };
        return { type: 'name', name: t.name };
      }
      case 'func':
        return this.call(t.name);
      case '(': {
        const expr = this.expression();
        this.expect(')');
        return { type: 'paren', expr };
      }
      case '{':
        return this.array();
      default:
        throw new FormulaParseError(
          t.type === 'eof' ? 'Unexpected end of formula' : 'Unexpected token',
          t.pos,
        );
    }
  }

  private call(name: string): Node {
    this.expect('(');
    const args: Node[] = [];
    if (this.peek().type === ')') {
      this.next();
      return { type: 'call', name, args };
    }
    for (;;) {
      const t = this.peek().type;
      args.push(t === ',' || t === ')' ? { type: 'missing' } : this.expression());
      const sep = this.next();
      if (sep.type === ')') break;
      if (sep.type !== ',') throw new FormulaParseError("Expected ',' or ')'", sep.pos);
    }
    return { type: 'call', name, args };
  }

  private array(): Node {
    const rows: Node[][] = [[]];
    for (;;) {
      rows.at(-1)!.push(this.arrayItem());
      const sep = this.next();
      if (sep.type === '}') break;
      if (sep.type === ';') rows.push([]);
      else if (sep.type !== ',') throw new FormulaParseError("Expected ',', ';' or '}'", sep.pos);
    }
    const width = rows[0]!.length;
    if (rows.some((r) => r.length !== width)) {
      throw new FormulaParseError('Array rows must have the same length', this.peek().pos);
    }
    return { type: 'array', rows };
  }

  private arrayItem(): Node {
    const t = this.next();
    if (t.type === 'op' && (t.op === '-' || t.op === '+')) {
      const n = this.next();
      if (n.type !== 'number') throw new FormulaParseError('Expected a number', n.pos);
      return { type: 'number', value: t.op === '-' ? -n.value : n.value };
    }
    if (t.type === 'number') return { type: 'number', value: t.value };
    if (t.type === 'string') return { type: 'string', value: t.value };
    if (t.type === 'error') return { type: 'error', code: t.code };
    if (t.type === 'ident' && /^(TRUE|FALSE)$/i.test(t.name)) {
      return { type: 'boolean', value: t.name.toUpperCase() === 'TRUE' };
    }
    throw new FormulaParseError('Array constants may only contain constants', t.pos);
  }
}
