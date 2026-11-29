import { stat, readFile } from 'node:fs/promises';
import { snippet, type ContentMatch } from '../shared/search';
import { listRecent } from './files';
import { documentText } from './text';

/** Text of each recent file, kept while the file is unchanged. */
const cache = new Map<string, { mtime: number; text: string | undefined }>();

async function textOf(path: string): Promise<string | undefined> {
  try {
    const { mtimeMs, size } = await stat(path);
    // Very large files are left out so a search stays quick.
    if (size > 50 * 1024 * 1024) return undefined;
    const hit = cache.get(path);
    if (hit?.mtime === mtimeMs) return hit.text;
    let text: string | undefined;
    try {
      text = documentText(path, new Uint8Array(await readFile(path)));
    } catch {
      text = undefined; // unreadable or damaged: nothing to find in it
    }
    cache.set(path, { mtime: mtimeMs, text });
    return text;
  } catch {
    return undefined;
  }
}

/** Recent files whose contents contain `query`, most recent first. */
export async function searchRecent(query: string, limit = 20): Promise<ContentMatch[]> {
  if (!query.trim()) return [];
  const out: ContentMatch[] = [];
  for (const file of await listRecent()) {
    const text = await textOf(file.path);
    const found = text === undefined ? undefined : snippet(text, query);
    if (found) out.push({ path: file.path, ...found });
    if (out.length >= limit) break;
    // Let other work run between files.
    await new Promise((done) => setImmediate(done));
  }
  return out;
}
