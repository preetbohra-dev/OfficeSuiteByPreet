import { readFileSync, readdirSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';
import { FunctionRegistry, defaultRegistry, parseSignature } from '.';

describe('parseSignature', () => {
  it('reads required, optional and repeating arguments', () => {
    expect(parseSignature('text, [num_chars]')).toEqual({
      args: [{ name: 'text' }, { name: 'num_chars', optional: true }],
      minArgs: 1,
      maxArgs: 2,
    });
    const sumifs = parseSignature(
      'sum_range, criteria_range1, criteria1, [criteria_range2, criteria2], ...',
    );
    expect(sumifs.minArgs).toBe(3);
    expect(sumifs.maxArgs).toBe(255);
    expect(sumifs.args.map((a) => a.name)).toEqual([
      'sum_range',
      'criteria_range1',
      'criteria1',
      'criteria_range2',
      'criteria2',
    ]);
    expect(sumifs.args[4]).toEqual({ name: 'criteria2', optional: true, repeating: true });
    expect(parseSignature('')).toEqual({ args: [], minArgs: 0, maxArgs: 0 });
  });
});

describe('FunctionRegistry', () => {
  it('looks up case-insensitively and completes prefixes', () => {
    expect(defaultRegistry.get('sum')?.name).toBe('SUM');
    expect(defaultRegistry.get('_xlfn.XLOOKUP')?.name).toBe('XLOOKUP');
    expect(defaultRegistry.complete('COUNTI').map((d) => d.name)).toEqual(['COUNTIF', 'COUNTIFS']);
    expect(defaultRegistry.get('VLOOKUP')?.args.map((a) => a.name)).toEqual([
      'lookup_value',
      'table_array',
      'col_index_num',
      'range_lookup',
    ]);
  });

  it('marks volatile functions', () => {
    const volatile = defaultRegistry
      .list()
      .filter((d) => d.volatile)
      .map((d) => d.name);
    expect(volatile.sort()).toEqual(['INDIRECT', 'NOW', 'OFFSET', 'RAND', 'RANDBETWEEN', 'TODAY']);
  });

  it('supports aliases and rejects unknown targets', () => {
    const reg = new FunctionRegistry();
    reg.register('ONE', { category: 'math', description: '1', signature: '', call: () => 1 });
    reg.alias('UNO', 'ONE');
    expect(reg.has('uno')).toBe(true);
    expect(() => reg.alias('X', 'MISSING')).toThrow();
  });

  it('has metadata for every function', () => {
    const all = defaultRegistry.list();
    expect(all.length).toBeGreaterThanOrEqual(100);
    for (const d of all) {
      expect(d.description, d.name).not.toBe('');
      expect(d.call ?? d.lazy, d.name).toBeDefined();
    }
  });

  it('has a test exercising every function', () => {
    const dir = dirname(fileURLToPath(import.meta.url));
    const sources = [dir, join(dir, '..')]
      .flatMap((d) =>
        readdirSync(d)
          .filter((f) => f.endsWith('.test.ts'))
          .map((f) => join(d, f)),
      )
      .map((f) => readFileSync(f, 'utf8'))
      .join('\n');
    const untested = defaultRegistry
      .list()
      .map((d) => d.name)
      .filter((name) => !new RegExp(`[^A-Z.]${name.replace('.', '\\.')}\\(`).test(sources));
    expect(untested).toEqual([]);
  });
});
