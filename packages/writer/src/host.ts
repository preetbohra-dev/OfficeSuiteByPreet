/** A file handed to an editor. `data` is empty or absent for a new document. */
export interface EditorFile {
  name: string;
  data: Uint8Array;
}

/** What the desktop shell provides to every Workdeck app. */
export type AssistantAction = 'improve' | 'shorter' | 'fix' | 'summarize' | 'custom';

export interface EditorHost {
  platform: 'mac' | 'windows';
  /** The signed-in user's name, used as the author of new comments. */
  userName?: string;
  /**
   * Save the bytes. format is the file extension to save as (e.g. 'docx'). saveAs forces a
   * Save As dialog. Resolves to the saved file name, or undefined if cancelled.
   */
  save(data: Uint8Array, format: string, opts: { saveAs: boolean }): Promise<string | undefined>;
  setTitle(title: string): void;
  setDirty(dirty: boolean): void;
  print(): void;
  /**
   * Saves bytes as a new file chosen by the user, without making it the window's document
   * (mail merge results). Resolves to the file name, or undefined if cancelled.
   */
  exportFile?(data: Uint8Array, format: string, suggestedName: string): Promise<string | undefined>;
  /** The AI assistant, when the app offers one; rejects with a message to show the user. */
  assistant?(request: {
    action: AssistantAction;
    text: string;
    instruction?: string;
  }): Promise<string>;
  /** Gives the host the document in its native format, for autosave and crash recovery. */
  registerSnapshot?(snapshot: () => Uint8Array): void;
}
