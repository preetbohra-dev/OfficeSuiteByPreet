import type { Command, CommandRegistry } from '@workdeck/core';

/**
 * Subsequence score: every query character must appear in order. Consecutive runs and
 * word starts score higher. Returns 0 when it does not match.
 */
export function fuzzyScore(query: string, text: string): number {
  const q = query.toLowerCase().replace(/\s+/g, '');
  const t = text.toLowerCase();
  if (!q) return 1;
  let score = 0;
  let ti = 0;
  let run = 0;
  for (const ch of q) {
    const found = t.indexOf(ch, ti);
    if (found < 0) return 0;
    const wordStart = found === 0 || /[\s\-_./]/.test(t[found - 1] ?? '');
    run = found === ti ? run + 1 : 1;
    score += 1 + run + (wordStart ? 3 : 0);
    ti = found + 1;
  }
  return score;
}

/**
 * Palette results: the registry's own ranked search first, then fuzzy (subsequence)
 * matches it missed; within that, recently run commands move to the top.
 */
export function paletteResults<Ctx>(
  registry: CommandRegistry<Ctx>,
  query: string,
  recent: string[],
  limit = 50,
): Command<Ctx>[] {
  const q = query.trim();
  let results: Command<Ctx>[];
  if (!q) {
    results = [...registry.list()].sort((a, b) => a.label.localeCompare(b.label));
  } else {
    results = registry.search(q, limit);
    const seen = new Set(results.map((c) => c.id));
    const extra = registry
      .list()
      .filter((c) => !seen.has(c.id))
      .map((command) => ({
        command,
        score: Math.max(
          fuzzyScore(q, command.label),
          ...(command.keywords ?? []).map((k) => fuzzyScore(q, k) - 1),
        ),
      }))
      .filter((s) => s.score > 0)
      .sort((a, b) => b.score - a.score || a.command.label.localeCompare(b.command.label))
      .map((s) => s.command);
    results = [...results, ...extra];
  }
  const rank = new Map(recent.map((id, i) => [id, i]));
  const recentFirst = results
    .filter((c) => rank.has(c.id))
    .sort((a, b) => (rank.get(a.id) ?? 0) - (rank.get(b.id) ?? 0));
  const rest = results.filter((c) => !rank.has(c.id));
  return [...recentFirst, ...rest].slice(0, limit);
}
