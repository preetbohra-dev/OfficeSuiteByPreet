import type { AssistantRequest } from '@workdeck/ui';
import type { SavedMacro } from './macro/macro';

export type AssistantAction = 'explainFormula' | 'writeFormula' | 'summarize' | 'custom';

/** A file handed to an editor. `data` is empty or absent for a new document. */
export interface EditorFile {
  name: string;
  data: Uint8Array;
}

/** The user's macro library, kept by the app (never inside documents). */
export interface MacroLibrary {
  list(): Promise<SavedMacro[]>;
  /** Adds or replaces a macro; resolves to the whole library. */
  save(macro: SavedMacro): Promise<SavedMacro[]>;
  remove(id: string): Promise<SavedMacro[]>;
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
  /** Macro storage; without it the Macros commands are unavailable. */
  macros?: MacroLibrary;
  /** The AI assistant, when the app offers one; rejects with a message to show the user. */
  assistant?(request: AssistantRequest<AssistantAction>): Promise<string>;
  /** Gives the host the document in its native format, for autosave and crash recovery. */
  registerSnapshot?(snapshot: () => Uint8Array): void;
}
