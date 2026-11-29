import { app } from 'electron';
import { existsSync } from 'node:fs';
import { mkdir, readFile, rename, writeFile } from 'node:fs/promises';
import { join, resolve } from 'node:path';
import {
  addRecent,
  baseName,
  kindFromPath,
  samePath,
  sortRecent,
  type OpenedFile,
  type RecentFile,
} from '../shared/documents';
import { keepVersion } from './versions';

/**
 * Paths the renderer may read or write: only files the user picked in a dialog,
 * opened from the OS, or opened before (the recent list). The renderer never
 * names arbitrary paths on its own.
 */
const approved = new Set<string>();

function key(path: string): string {
  return resolve(path).replace(/\\/g, '/').toLowerCase();
}

export function approve(path: string): void {
  approved.add(key(path));
}

export function isApproved(path: string): boolean {
  return approved.has(key(path));
}

function recentPath(): string {
  return join(app.getPath('userData'), 'recent.json');
}

let recent: RecentFile[] | undefined;

async function loadRecent(): Promise<RecentFile[]> {
  if (recent) return recent;
  try {
    const parsed: unknown = JSON.parse(await readFile(recentPath(), 'utf8'));
    recent = Array.isArray(parsed)
      ? parsed.filter(
          (f): f is RecentFile =>
            typeof f?.path === 'string' &&
            typeof f?.openedAt === 'number' &&
            !!kindFromPath(f.path),
        )
      : [];
  } catch {
    recent = [];
  }
  for (const file of recent) approve(file.path);
  return recent;
}

async function saveRecent(list: RecentFile[]): Promise<void> {
  recent = list;
  const file = recentPath();
  await mkdir(app.getPath('userData'), { recursive: true });
  // Write then rename, so a crash never leaves a half-written list.
  await writeFile(`${file}.tmp`, JSON.stringify(list, null, 2));
  await rename(`${file}.tmp`, file);
}

export async function listRecent(): Promise<RecentFile[]> {
  const list = await loadRecent();
  return sortRecent(list.filter((f) => existsSync(f.path)));
}

export async function noteOpened(path: string): Promise<void> {
  approve(path);
  await saveRecent(addRecent(await loadRecent(), path, Date.now()));
  app.addRecentDocument(path);
}

export async function setPinned(path: string, pinned: boolean): Promise<RecentFile[]> {
  const list = (await loadRecent()).map((f) => (samePath(f.path, path) ? { ...f, pinned } : f));
  await saveRecent(list);
  return listRecent();
}

export async function removeRecent(path: string): Promise<RecentFile[]> {
  await saveRecent((await loadRecent()).filter((f) => !samePath(f.path, path)));
  return listRecent();
}

export async function readApproved(path: string): Promise<OpenedFile> {
  await loadRecent();
  const kind = kindFromPath(path);
  if (!isApproved(path) || !kind) throw new Error('Workdeck can only open files you chose.');
  const data = await readFile(path);
  await noteOpened(path);
  return { path, name: baseName(path), kind, data: new Uint8Array(data) };
}

export async function writeApproved(path: string, data: Uint8Array): Promise<void> {
  await loadRecent();
  if (!isApproved(path) || !kindFromPath(path)) {
    throw new Error('Workdeck can only save to files you chose.');
  }
  // The contents being replaced go into the file's version history first.
  await keepVersion(path).catch(() => {});
  // Same write-then-rename, so a failed save never truncates the user's file.
  const temp = `${path}.workdeck-saving`;
  await writeFile(temp, data);
  await rename(temp, path);
  await noteOpened(path);
}
