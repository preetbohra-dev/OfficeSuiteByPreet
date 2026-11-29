import { existsSync, readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { expect, test } from 'vitest';
import { checkFile, type Outcome } from './checks';

// Runs every corpus file through the apps' own open/save code and compares with the committed
// baseline. A file that used to pass must keep passing; `npm run corpus:update` records gains.

const root = join(import.meta.dirname, '..', '..', '..', 'fidelity-corpus');
const cache = join(root, '.cache');
const baselineFile = join(root, 'baseline.json');
const updating = import.meta.env.MODE === 'update';

test('every corpus file opens and survives a save at least as well as before', () => {
  expect(existsSync(cache), 'run `node scripts/fetch-corpus.mjs` first').toBe(true);
  const results: Record<string, { outcome: Outcome; detail?: string }> = {};
  for (const folder of readdirSync(cache).sort()) {
    for (const name of readdirSync(join(cache, folder)).sort()) {
      results[`${folder}/${name}`] = checkFile(
        name,
        new Uint8Array(readFileSync(join(cache, folder, name))),
      );
    }
  }

  const counts: Record<Outcome, number> = { ok: 0, rejected: 0, changed: 0, crash: 0 };
  for (const [file, r] of Object.entries(results)) {
    counts[r.outcome]++;
    if (r.outcome === 'crash' || r.outcome === 'changed')
      console.log(`  ${r.outcome}: ${file} ${r.detail ?? ''}`);
  }
  const total = Object.keys(results).length;
  console.log(
    `fidelity: ${counts.ok}/${total} ok, ${counts.rejected} rejected, ${counts.changed} changed, ${counts.crash} crashed`,
  );

  if (updating) {
    const baseline = Object.fromEntries(Object.entries(results).map(([f, r]) => [f, r.outcome]));
    writeFileSync(baselineFile, `${JSON.stringify(baseline, null, 2)}\n`);
    return;
  }
  const baseline = JSON.parse(readFileSync(baselineFile, 'utf8')) as Record<string, Outcome>;
  const rank: Record<Outcome, number> = { ok: 3, rejected: 2, changed: 1, crash: 0 };
  const regressions = Object.entries(results)
    .filter(([file, r]) => baseline[file] !== undefined && rank[r.outcome] < rank[baseline[file]!])
    .map(([file, r]) => `${file}: was ${baseline[file]}, now ${r.outcome} (${r.detail ?? ''})`);
  expect(regressions).toEqual([]);
}, 600_000);
