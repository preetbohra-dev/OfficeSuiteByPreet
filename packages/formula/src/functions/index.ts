import { registerArray } from './array';
import { registerDate } from './date';
import { registerInfo } from './info';
import { registerLogical } from './logical';
import { registerLookup } from './lookup';
import { registerMath } from './math';
import { FunctionRegistry } from './registry';
import { registerStats } from './stats';
import { registerText } from './text';

export * from './registry';
export { collectNumbers, scalarFn } from './helpers';

/** A registry pre-filled with every built-in function. */
export function createDefaultRegistry(): FunctionRegistry {
  const reg = new FunctionRegistry();
  registerMath(reg);
  registerStats(reg);
  registerLogical(reg);
  registerText(reg);
  registerLookup(reg);
  registerInfo(reg);
  registerDate(reg);
  registerArray(reg);
  return reg;
}

/** Shared registry used when none is supplied. */
export const defaultRegistry = createDefaultRegistry();
