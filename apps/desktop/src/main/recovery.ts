import { app } from 'electron';
import { randomUUID } from 'node:crypto';
import { mkdir, readdir, readFile, rename, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import {
  APPS,
  baseName,
  DOCUMENT_KINDS,
  type DocumentKind,
  type OpenedFile,
  type RecoveredFile,
  type WindowTarget,
} from '../shared/documents';

/*
 * Autosave for crash recovery: windows with unsaved changes send a snapshot every so often,
 * kept in userData/recovery until the window saves or closes. Whatever is still there at
 * the next start was left by a crash, and Home offers it back.
 */

interface Owner {
  id: string;
  kind: DocumentKind;
  name: string;
}

/** Recovery entry per open document window. */
const owners = new Map<number, Owner>();

const ID = /^[0-9a-f-]{36}$/;
const folder = () => join(app.getPath('userData'), 'recovery');
const files = (id: string) => ({
  data: join(folder(), `${id}.bin`),
  meta: join(folder(), `${id}.json`),
});

/** Gives a document window its recovery entry (a recovered window keeps the one it came from). */
export async function track(windowId: number, target: WindowTarget): Promise<void> {
  if (target.view === 'home' || target.view === 'notes') return;
  let name = target.path ? baseName(target.path) : `${APPS[target.view].label}1`;
  if (target.recovered) name = (await meta(target.recovered))?.name ?? name;
  owners.set(windowId, { id: target.recovered ?? randomUUID(), kind: target.view, name });
}

/** Stores a window's latest unsaved state. */
export async function snapshot(windowId: number, data: Uint8Array): Promise<void> {
  const owner = owners.get(windowId);
  if (!owner || !(data instanceof Uint8Array)) return;
  const { id, kind, name } = owner;
  const f = files(id);
  await mkdir(folder(), { recursive: true });
  // Write then rename, so a crash mid-write keeps the previous snapshot.
  await writeFile(`${f.data}.tmp`, data);
  await rename(`${f.data}.tmp`, f.data);
  const record: RecoveredFile = { id, kind, name, savedAt: Date.now() };
  await writeFile(f.meta, JSON.stringify(record));
}

/** Forgets a window's snapshot: it saved, or closed on purpose. */
export async function forget(windowId: number, untrack = false): Promise<void> {
  const owner = owners.get(windowId);
  if (untrack) owners.delete(windowId);
  if (owner) await discardRecovered(owner.id);
}

async function meta(id: string): Promise<RecoveredFile | undefined> {
  if (!ID.test(id)) return undefined;
  try {
    const m: unknown = JSON.parse(await readFile(files(id).meta, 'utf8'));
    const r = m as RecoveredFile;
    return r?.id === id && DOCUMENT_KINDS.includes(r.kind) && typeof r.name === 'string'
      ? r
      : undefined;
  } catch {
    return undefined;
  }
}

/** Snapshots no open window owns: left behind when Workdeck stopped unexpectedly. */
export async function listRecovered(): Promise<RecoveredFile[]> {
  let names: string[];
  try {
    names = await readdir(folder());
  } catch {
    return [];
  }
  const live = new Set([...owners.values()].map((o) => o.id));
  const out: RecoveredFile[] = [];
  for (const n of names) {
    const id = n.endsWith('.json') ? n.slice(0, -5) : '';
    if (live.has(id)) continue;
    const m = await meta(id);
    if (m) out.push(m);
  }
  return out.sort((a, b) => b.savedAt - a.savedAt);
}

/** A recovered document, named so saving it does not overwrite the original by accident. */
export async function readRecovered(id: string): Promise<OpenedFile> {
  const m = await meta(id);
  if (!m) throw new Error('That recovered file is no longer available.');
  const data = new Uint8Array(await readFile(files(id).data));
  const stem = m.name.replace(/\.[^.]+$/, '');
  return {
    path: '',
    name: `${stem} (Recovered).${APPS[m.kind].extensions[0]}`,
    kind: m.kind,
    data,
  };
}

export async function discardRecovered(id: string): Promise<void> {
  if (!ID.test(id)) return;
  const f = files(id);
  await Promise.all([rm(f.data, { force: true }), rm(f.meta, { force: true })]);
}

export async function isRecoverable(id: string): Promise<boolean> {
  return !!(await meta(id));
}
