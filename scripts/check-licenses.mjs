#!/usr/bin/env node
// Dependency licence check.
//
// Reads every installed package from package-lock.json (`packages` entries carry a `license`
// field) and fails if any third-party package uses a licence outside the allowlist below.
// Falls back to the package's own package.json in node_modules when the lockfile entry has no
// licence. No dependencies: plain Node only.
//
// Usage: node scripts/check-licenses.mjs [--verbose]

import { existsSync, readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const verbose = process.argv.includes('--verbose');

// Licences allowed for every dependency (production and dev).
const ALLOWED = new Set([
  'MIT',
  'ISC',
  'BSD-2-Clause',
  'BSD-3-Clause',
  'Apache-2.0',
  '0BSD',
  'BlueOak-1.0.0',
  'CC0-1.0',
  'Unlicense',
  'Python-2.0',
  'CC-BY-4.0',
  // Fonts (Carlito, Arimo, Tinos, Cousine): OFL allows bundling with any software.
  'OFL-1.1',
]);

// Extra licences allowed only for dev dependencies (build and test tooling that never ships
// inside the app). MPL-2.0 is file-level copyleft; fine for tools such as lightningcss.
// MIT-0 is MIT without the attribution clause (jsdom's CSS parser helpers, test-only).
const ALLOWED_DEV_ONLY = new Set(['MPL-2.0', 'MIT-0']);

// Known-good packages whose licence field is missing or not on the allowlist, keyed by package
// name. Each entry needs a reason. Keep this list short and reviewed.
const EXCEPTIONS = {
  // electron-builder -> sanitize-filename -> truncate-utf8-bytes. WTFPL is a permissive
  // public-domain-style licence; dev-only build tooling, not shipped in the app.
  'truncate-utf8-bytes': 'WTFPL (permissive), electron-builder build tooling',
  // SPDX exception list data (CC-BY-3.0), pulled in by spdx-expression-parse. Data only, used by
  // tooling, not shipped.
  'spdx-exceptions': 'CC-BY-3.0 data file, tooling only',
};

/** Normalise the many shapes of the `license` / `licenses` fields into one string or null. */
function licenseOf(meta) {
  if (!meta) return null;
  const { license, licenses } = meta;
  if (typeof license === 'string' && license.trim()) return license.trim();
  if (license && typeof license === 'object' && typeof license.type === 'string') {
    return license.type;
  }
  if (Array.isArray(licenses) && licenses.length > 0) {
    const types = licenses.map((l) => (typeof l === 'string' ? l : l?.type)).filter(Boolean);
    if (types.length > 0) return types.length === 1 ? types[0] : `(${types.join(' OR ')})`;
  }
  return null;
}

/**
 * Evaluate an SPDX expression. OR: any option allowed. AND: every part allowed.
 * `X WITH exception` is judged on X (exceptions only add permissions).
 */
function isAllowed(expr, allowed) {
  const tokens = expr
    .replace(/[()]/g, (m) => ` ${m} `)
    .split(/\s+/)
    .filter(Boolean);
  let pos = 0;
  const parseOr = () => {
    let ok = parseAnd();
    while (tokens[pos]?.toUpperCase() === 'OR') {
      pos++;
      ok = parseAnd() || ok;
    }
    return ok;
  };
  const parseAnd = () => {
    let ok = parseAtom();
    while (tokens[pos]?.toUpperCase() === 'AND') {
      pos++;
      ok = parseAtom() && ok;
    }
    return ok;
  };
  const parseAtom = () => {
    const tok = tokens[pos++];
    if (tok === undefined) return false;
    if (tok === '(') {
      const ok = parseOr();
      if (tokens[pos] === ')') pos++;
      return ok;
    }
    if (tokens[pos]?.toUpperCase() === 'WITH') pos += 2;
    return allowed.has(tok.replace(/\+$/, ''));
  };
  const ok = parseOr();
  return ok && pos === tokens.length;
}

const lockPath = join(root, 'package-lock.json');
if (!existsSync(lockPath)) {
  console.error('check-licenses: package-lock.json not found. Run `npm install` first.');
  process.exit(1);
}
const lock = JSON.parse(readFileSync(lockPath, 'utf8'));
const packages = lock.packages ?? {};

const failures = [];
const usedExceptions = new Set();
let checked = 0;

for (const [path, meta] of Object.entries(packages)) {
  // Skip the root project and our own workspaces (links and their source folders).
  if (path === '' || meta.link || !path.includes('node_modules/')) continue;

  const name = meta.name ?? path.slice(path.lastIndexOf('node_modules/') + 'node_modules/'.length);
  let license = licenseOf(meta);
  if (!license) {
    const pkgJson = join(root, path, 'package.json');
    if (existsSync(pkgJson)) {
      try {
        license = licenseOf(JSON.parse(readFileSync(pkgJson, 'utf8')));
      } catch {
        // Unreadable package.json: treated as missing licence below.
      }
    }
  }

  checked++;
  if (Object.hasOwn(EXCEPTIONS, name)) {
    usedExceptions.add(name);
    continue;
  }

  const dev = meta.dev === true;
  const allowed = dev ? new Set([...ALLOWED, ...ALLOWED_DEV_ONLY]) : ALLOWED;
  if (!license) {
    failures.push(`${name} (${path}): no licence field${dev ? '' : ' [production]'}`);
  } else if (!isAllowed(license, allowed)) {
    failures.push(`${name}@${meta.version ?? '?'}: ${license}${dev ? ' [dev]' : ' [production]'}`);
  } else if (verbose) {
    console.log(`ok  ${name}@${meta.version ?? '?'}: ${license}${dev ? ' [dev]' : ''}`);
  }
}

if (verbose) {
  for (const name of Object.keys(EXCEPTIONS)) {
    if (!usedExceptions.has(name)) console.log(`note: exception "${name}" is not in the tree`);
  }
}

if (failures.length > 0) {
  console.error(`check-licenses: ${failures.length} package(s) with disallowed licences:`);
  for (const f of failures) console.error(`  - ${f}`);
  console.error(
    '\nAllowed: see ALLOWED / ALLOWED_DEV_ONLY in scripts/check-licenses.mjs. If a package is' +
      ' known-good, add it to EXCEPTIONS with a reason (reviewed in the PR).',
  );
  process.exit(1);
}

console.log(`check-licenses: ${checked} packages OK.`);
