import { app, shell } from 'electron';
import { mkdir, readdir, readFile, rename, stat, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { noteSummary, type NoteInfo } from '../shared/notes';

/*
 * Notes are plain Markdown files in a "Workdeck Notes" folder under Documents, so they stay
 * readable and portable without Workdeck. Deleting moves a note to the system trash.
 */

/** File names Workdeck accepts as note ids: no folders, Markdown only. */
const ID = /^[\w .()-]{1,120}\.md$/;

export function notesFolder(): string {
  // Tests point this at a throwaway folder.
  return process.env.WORKDECK_NOTES_DIR ?? join(app.getPath('documents'), 'Workdeck Notes');
}

function pathOf(id: string): string {
  if (!ID.test(id) || id.startsWith('.')) throw new Error('Unknown note.');
  return join(notesFolder(), id);
}

/** Every note, most recently changed first. */
export async function listNotes(): Promise<NoteInfo[]> {
  let names: string[];
  try {
    names = (await readdir(notesFolder())).filter((n) => ID.test(n));
  } catch {
    return [];
  }
  const out: NoteInfo[] = [];
  for (const id of names) {
    try {
      const path = join(notesFolder(), id);
      const [text, info] = await Promise.all([readFile(path, 'utf8'), stat(path)]);
      out.push({ id, modified: info.mtimeMs, ...noteSummary(text) });
    } catch {
      // Removed or unreadable since the folder was listed.
    }
  }
  return out.sort((a, b) => b.modified - a.modified);
}

export async function readNote(id: string): Promise<string> {
  return readFile(pathOf(id), 'utf8');
}

/** Saves a note (a new one when `id` is undefined) and returns its id. */
export async function saveNote(id: string | undefined, text: string): Promise<string> {
  await mkdir(notesFolder(), { recursive: true });
  let name = id;
  for (let n = Date.now(); !name; n++) {
    // New notes are named by time; two in the same millisecond take the next free name.
    const candidate = `Note ${n}.md`;
    if (!(await stat(join(notesFolder(), candidate)).catch(() => undefined))) name = candidate;
  }
  const path = pathOf(name);
  // Write then rename, so a crash never leaves half a note.
  await writeFile(`${path}.tmp`, text, 'utf8');
  await rename(`${path}.tmp`, path);
  return name;
}

export async function deleteNote(id: string): Promise<void> {
  await shell.trashItem(pathOf(id));
}
