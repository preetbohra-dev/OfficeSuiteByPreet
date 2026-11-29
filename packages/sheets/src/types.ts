/** A file handed to an editor. `data` is empty or absent for a new document. */
export interface EditorFile {
  name: string;
  data: Uint8Array;
}

/** What the desktop app gives each editor (Writer, Sheets, Slides). */
export interface EditorHost {
  platform: 'mac' | 'windows';
  /**
   * Save the bytes. format is the file extension (e.g. 'xlsx', 'csv'). saveAs forces a Save As
   * dialog. Resolves to the saved file name, or undefined if cancelled.
   */
  save(data: Uint8Array, format: string, opts: { saveAs: boolean }): Promise<string | undefined>;
  setTitle(title: string): void;
  setDirty(dirty: boolean): void;
  print(): void;
  /** Gives the host the document in its native format, for autosave and crash recovery. */
  registerSnapshot?(snapshot: () => Uint8Array): void;
}
