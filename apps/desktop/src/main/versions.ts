import { app } from 'electron';
import { createHash } from 'node:crypto';
import { copyFile, mkdir, readdir, readFile, rm, stat, writeFile } from 'node:fs/promises';
import { join, resolve } from 'node:path';
import {
  baseName,
  extensionOf,
  kindFromPath,
  type FileVersion,
  type OpenedFile,
} from '../shared/documents';

/*
 * Version history: before a save overwrites a file, its previous contents are copied to
 * userData/versions/<file hash>/<time>.<ext>. The newest copies of each file are kept.
 */

const KEEP = 20;
const ID = /^([0-9a-f]{16})\/(\d+)\.([a-z0-9]+)$/;

const root = () => join(app.getPath('userData'), 'versions');
const folderKey = (path: string) =>
  createHash('sha256')
    .update(resolve(path).replace(/\\/g, '/').toLowerCase())
    .digest('hex')
    .slice(0, 16);

async function entries(folder: string): Promise<string[]> {
  try {
    return (await readdir(folder))
      .filter((f) => /^\d+\.[a-z0-9]+$/.test(f))
      .sort()
      .reverse();
  } catch {
    return [];
  }
}

/** Copies the file as it is now into its history, unless it matches the newest copy. */
export async function keepVersion(path: string): Promise<void> {
  let current: Buffer;
  try {
    current = await readFile(path);
  } catch {
    return; // a new file has no earlier version
  }
  if (!current.length) return;
  const key = folderKey(path);
  const folder = join(root(), key);
  await mkdir(folder, { recursive: true });
  const existing = await entries(folder);
  const newest = existing[0];
  if (newest && (await readFile(join(folder, newest))).equals(current)) return;
  await copyFile(path, join(folder, `${Date.now()}.${extensionOf(path) || 'bin'}`));
  await writeFile(join(folder, 'source.json'), JSON.stringify({ path: resolve(path) }));
  for (const old of existing.slice(KEEP - 1)) {
    await rm(join(folder, old), { force: true });
  }
}

/** Earlier versions of a file, newest first. */
export async function listVersions(path: string): Promise<FileVersion[]> {
  const key = folderKey(path);
  const out: FileVersion[] = [];
  for (const name of await entries(join(root(), key))) {
    const { size } = await stat(join(root(), key, name));
    out.push({ id: `${key}/${name}`, savedAt: Number(name.split('.')[0]), size });
  }
  return out;
}

const stamp = (time: number) => {
  const d = new Date(time);
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}.${pad(d.getMinutes())}`;
};

/** An earlier version as an unsaved copy, named after the file and the time it was replaced. */
export async function readVersion(id: string): Promise<OpenedFile> {
  const m = ID.exec(id);
  if (!m) throw new Error('Unknown version.');
  const [, key, time, ext] = m as unknown as [string, string, string, string];
  const source = JSON.parse(await readFile(join(root(), key, 'source.json'), 'utf8')) as {
    path: string;
  };
  const kind = kindFromPath(source.path);
  if (!kind) throw new Error('Unknown version.');
  const data = new Uint8Array(await readFile(join(root(), key, `${time}.${ext}`)));
  const stem = baseName(source.path).replace(/\.[^.]+$/, '');
  return { path: '', name: `${stem} (version ${stamp(Number(time))}).${ext}`, kind, data };
}

export async function isVersion(id: string): Promise<boolean> {
  const m = ID.exec(id);
  if (!m) return false;
  try {
    await stat(join(root(), m[1]!, `${m[2]}.${m[3]}`));
    return true;
  } catch {
    return false;
  }
}
