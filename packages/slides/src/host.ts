import type { AssistantRequest } from '@workdeck/ui';

export type AssistantAction = 'improve' | 'shorter' | 'fix' | 'summarize' | 'custom';

/** A file handed to the editor. `data` is empty (or absent) for a new presentation. */
export interface EditorFile {
  name: string;
  data: Uint8Array;
}

/** What the desktop shell provides to an editor window. */
export interface EditorHost {
  platform: 'mac' | 'windows';
  /**
   * Save the bytes. format is the file extension (e.g. 'pptx'). saveAs forces a Save As
   * dialog. Resolves to the saved file name, or undefined if cancelled.
   */
  save(data: Uint8Array, format: string, opts: { saveAs: boolean }): Promise<string | undefined>;
  setTitle(title: string): void;
  setDirty(dirty: boolean): void;
  print(): void;
  /** A window on a second display for the slide show audience, or null when there is none. */
  openAudienceWindow?(): Window | null;
  /** Gives the host the document in its native format, for autosave and crash recovery. */
  registerSnapshot?(snapshot: () => Uint8Array): void;
  /** The AI assistant, when the app offers one; rejects with a message to show the user. */
  assistant?(request: AssistantRequest<AssistantAction>): Promise<string>;
}
