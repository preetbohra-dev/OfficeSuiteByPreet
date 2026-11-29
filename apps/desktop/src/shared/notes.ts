/** A note in the Notes list. */
export interface NoteInfo {
  /** The file name in the notes folder. */
  id: string;
  title: string;
  preview: string;
  modified: number;
}

/** A note's title (its first line, without Markdown heading marks) and the line after it. */
export function noteSummary(text: string): { title: string; preview: string } {
  const lines = text
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);
  const title = (lines[0] ?? '').replace(/^#+\s*/, '').slice(0, 120) || 'New note';
  return { title, preview: (lines[1] ?? '').replace(/^[#>*-]+\s*/, '').slice(0, 160) };
}
