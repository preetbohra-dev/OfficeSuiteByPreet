import type { Node } from '../ast';
import type { Value } from '../types';
import type { FnContext } from '../values';

export type FunctionCategory =
  'math' | 'statistical' | 'logical' | 'text' | 'lookup' | 'information' | 'date';

/** Argument metadata, used for arity checks and autocomplete hints. */
export interface ArgInfo {
  name: string;
  optional?: boolean;
  /** The argument (and those after it) may repeat. */
  repeating?: boolean;
}

/** Extra hooks available to functions that evaluate their own arguments (IF, LET...). */
export interface LazyContext extends FnContext {
  evaluate(node: Node): Value;
  /** Evaluates `node` with extra LET-style names in scope. */
  evaluateWith(node: Node, locals: Map<string, Value>): Value;
}

export interface FunctionDef {
  name: string;
  category: FunctionCategory;
  description: string;
  args: ArgInfo[];
  minArgs: number;
  maxArgs: number;
  /** Re-evaluated on every recalculation (RAND, NOW...). */
  volatile?: boolean;
  call?(args: Value[], ctx: FnContext): Value;
  /** Receives unevaluated arguments; used for short-circuiting functions. */
  lazy?(args: Node[], ctx: LazyContext): Value;
}

export interface FunctionSpec {
  category: FunctionCategory;
  description: string;
  /** Signature such as `"number1, [number2], ..."` or `"text, [num_chars]"`. */
  signature: string;
  volatile?: boolean;
  call?(args: Value[], ctx: FnContext): Value;
  lazy?(args: Node[], ctx: LazyContext): Value;
}

/** Parses a signature string into argument metadata and arity. */
export function parseSignature(
  signature: string,
): Pick<FunctionDef, 'args' | 'minArgs' | 'maxArgs'> {
  const parts = signature
    .split(',')
    .map((s) => s.trim())
    .filter(Boolean);
  const args: ArgInfo[] = [];
  let repeating = false;
  let depth = 0;
  for (const p of parts) {
    if (p === '...') {
      repeating = true;
      const last = args.at(-1);
      if (last) last.repeating = true;
      continue;
    }
    const opens = p.startsWith('[');
    if (opens) depth++;
    const name = p.replace(/^\[/, '').replace(/\]$/, '');
    args.push(depth > 0 ? { name, optional: true } : { name });
    if (p.endsWith(']')) depth--;
  }
  return {
    args,
    minArgs: args.filter((a) => !a.optional).length,
    maxArgs: repeating ? 255 : args.length,
  };
}

/** Case-insensitive table of spreadsheet functions. */
export class FunctionRegistry {
  private readonly defs = new Map<string, FunctionDef>();

  register(name: string, spec: FunctionSpec): void {
    const { signature, ...rest } = spec;
    const upper = name.toUpperCase();
    this.defs.set(upper, { name: upper, ...rest, ...parseSignature(signature) });
  }

  /** Registers another name for an existing function. */
  alias(name: string, target: string): void {
    const def = this.get(target);
    if (!def) throw new Error(`Unknown function ${target}`);
    this.defs.set(name.toUpperCase(), { ...def, name: name.toUpperCase() });
  }

  /** Looks up a function, ignoring case and OOXML prefixes such as `_xlfn.`. */
  get(name: string): FunctionDef | undefined {
    return this.defs.get(
      name
        .toUpperCase()
        .replace(/^_XL(FN|WS)\./, '')
        .replace(/^_XLFN\./, ''),
    );
  }

  has(name: string): boolean {
    return this.get(name) !== undefined;
  }

  list(): FunctionDef[] {
    return [...this.defs.values()].sort((a, b) => a.name.localeCompare(b.name));
  }

  /** Functions whose name starts with `prefix`, for autocomplete. */
  complete(prefix: string): FunctionDef[] {
    const p = prefix.toUpperCase();
    return this.list().filter((d) => d.name.startsWith(p));
  }
}
