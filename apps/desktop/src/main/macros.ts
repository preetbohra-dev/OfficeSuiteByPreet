import { app } from 'electron';
import { readFile, rename, writeFile, mkdir } from 'node:fs/promises';
import { join } from 'node:path';
import type { SavedMacro } from '../shared/macros';

/*
 * The macro library: the user's own macros in userData/macros.json. Macros never travel
 * inside documents, so opening a file can't bring code with it.
 */

const file = () => join(app.getPath('userData'), 'macros.json');

function valid(m: unknown): m is SavedMacro {
  const x = m as SavedMacro;
  return (
    typeof x?.id === 'string' &&
    /^[\w-]{1,64}$/.test(x.id) &&
    typeof x.name === 'string' &&
    typeof x.code === 'string' &&
    x.code.length <= 500_000
  );
}

export async function listMacros(): Promise<SavedMacro[]> {
  try {
    const parsed: unknown = JSON.parse(await readFile(file(), 'utf8'));
    return Array.isArray(parsed) ? parsed.filter(valid) : [];
  } catch {
    return [];
  }
}

async function store(list: SavedMacro[]): Promise<SavedMacro[]> {
  await mkdir(app.getPath('userData'), { recursive: true });
  await writeFile(`${file()}.tmp`, JSON.stringify(list, null, 2));
  await rename(`${file()}.tmp`, file());
  return list;
}

export async function saveMacro(macro: unknown): Promise<SavedMacro[]> {
  if (!valid(macro)) throw new Error('That macro could not be saved.');
  const { id, name, code } = macro;
  const list = (await listMacros()).filter((m) => m.id !== id);
  return store([...list, { id, name: name.slice(0, 120), code }]);
}

export async function removeMacro(id: string): Promise<SavedMacro[]> {
  return store((await listMacros()).filter((m) => m.id !== id));
}
