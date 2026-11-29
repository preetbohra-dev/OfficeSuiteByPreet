// Downloads the fidelity corpus: real .docx/.xlsx/.pptx files from Apache POI's test data
// (Apache-2.0), pinned to one commit so results are reproducible. Files are cached in
// fidelity-corpus/.cache and only missing ones are fetched.
// Usage: node scripts/fetch-corpus.mjs
import { existsSync, mkdirSync, writeFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const POI_COMMIT = '52401ba0d834014c098a60873f24022ee401df3f';
const FOLDERS = ['document', 'spreadsheet', 'slideshow'];
const EXTENSIONS = /\.(docx|xlsx|pptx)$/;
const cache = join(dirname(fileURLToPath(import.meta.url)), '..', 'fidelity-corpus', '.cache');

const headers = { 'User-Agent': 'workdeck-corpus' };

/** fetch with three attempts: connections to GitHub occasionally reset. */
async function get(url, init) {
  for (let attempt = 1; ; attempt++) {
    try {
      return await fetch(url, init);
    } catch (e) {
      if (attempt === 3) throw e;
      await new Promise((r) => setTimeout(r, 1000 * attempt));
    }
  }
}
if (process.env.GITHUB_TOKEN) headers.Authorization = `Bearer ${process.env.GITHUB_TOKEN}`;

async function list(folder) {
  const url = `https://api.github.com/repos/apache/poi/contents/test-data/${folder}?ref=${POI_COMMIT}`;
  const res = await get(url, { headers });
  if (!res.ok) throw new Error(`${url}: ${res.status} ${await res.text()}`);
  return (await res.json()).filter((f) => f.type === 'file' && EXTENSIONS.test(f.name));
}

let fetched = 0;
let total = 0;
for (const folder of FOLDERS) {
  const files = await list(folder);
  mkdirSync(join(cache, folder), { recursive: true });
  total += files.length;
  // A few at a time: polite to the server, still quick.
  for (let i = 0; i < files.length; i += 8) {
    await Promise.all(
      files.slice(i, i + 8).map(async (file) => {
        const target = join(cache, folder, file.name);
        if (existsSync(target)) return;
        const url = `https://raw.githubusercontent.com/apache/poi/${POI_COMMIT}/test-data/${folder}/${encodeURIComponent(file.name)}`;
        const res = await get(url, { headers: { 'User-Agent': headers['User-Agent'] } });
        if (!res.ok) throw new Error(`${url}: ${res.status}`);
        writeFileSync(target, new Uint8Array(await res.arrayBuffer()));
        fetched++;
      }),
    );
  }
}
console.log(`fetch-corpus: ${total} files (${fetched} downloaded, ${total - fetched} cached).`);
