import type {
  DocumentKind,
  OpenedFile,
  RecentFile,
  FileVersion,
  RecoveredFile,
  WindowTarget,
} from './documents';
import type { AiRequest, AiSettings, AiSettingsUpdate, AiSignInService } from './ai';
import type { SavedMacro } from './macros';
import type { NoteInfo } from './notes';
import type { ContentMatch } from './search';
import type { UpdateInfo } from './updates';

/** The bridge the preload script exposes to the renderer as `window.workdeck`. */
export interface WorkdeckApi {
  platform: 'mac' | 'windows' | 'linux';
  version: string;
  /** The OS account name; the author of new comments. */
  userName: string;
  /** Opens a new window for a new or existing document. */
  openWindow(target: WindowTarget): Promise<void>;
  /** Shows the native Open dialog; opens each picked file in its own window. */
  showOpenDialog(kind?: DocumentKind): Promise<void>;
  /** Reads a file the user has picked or opened before. */
  readFile(path: string): Promise<OpenedFile>;
  /** Shows the native Save As dialog. Resolves with the chosen path, or undefined. */
  showSaveDialog(kind: DocumentKind, defaultName: string): Promise<string | undefined>;
  /** Writes a file the user picked through Save As or opened before. */
  writeFile(path: string, data: Uint8Array): Promise<void>;
  listRecent(): Promise<RecentFile[]>;
  setPinned(path: string, pinned: boolean): Promise<RecentFile[]>;
  removeRecent(path: string): Promise<RecentFile[]>;
  revealInFolder(path: string): Promise<void>;
  setTitle(title: string): void;
  /** Tells the app whether this window has unsaved changes, so closing it asks first. */
  setDirty(dirty: boolean): void;
  /** Called with a menu command id (e.g. "file.save") chosen from the native menu. */
  onMenuCommand(listener: (command: string) => void): () => void;
  /** Milliseconds between autosaves of a window with unsaved changes. */
  autosaveInterval: number;
  /** Keeps this window's unsaved document (native format) for recovery after a crash. */
  autosave(data: Uint8Array): void;
  /** Documents autosaved by windows that did not close normally. */
  listRecovered(): Promise<RecoveredFile[]>;
  readRecovered(id: string): Promise<OpenedFile>;
  discardRecovered(id: string): Promise<RecoveredFile[]>;
  /** Assistant settings (never the API key itself). */
  aiSettings(): Promise<AiSettings>;
  updateAiSettings(update: AiSettingsUpdate): Promise<AiSettings>;
  /** Runs an assistant request with the chosen provider. */
  askAssistant(request: AiRequest): Promise<string>;
  /** Opens the browser to sign in to a service; GitHub gives a code to type there. */
  startAiSignIn(service: AiSignInService): Promise<{ userCode?: string }>;
  /** Resolves when that sign-in completes, with the service selected. */
  finishAiSignIn(): Promise<AiSettings>;
  /** The macro library. */
  listMacros(): Promise<SavedMacro[]>;
  saveMacro(macro: SavedMacro): Promise<SavedMacro[]>;
  removeMacro(id: string): Promise<SavedMacro[]>;
  /** Notes in the Workdeck Notes folder, most recently changed first. */
  listNotes(): Promise<NoteInfo[]>;
  readNote(id: string): Promise<string>;
  /** Saves a note (a new one without an id) and resolves to its id. */
  saveNote(id: string | undefined, text: string): Promise<string>;
  /** Moves a note to the system trash. */
  deleteNote(id: string): Promise<void>;
  /** Earlier versions of a file Workdeck saved over, newest first. */
  listVersions(path: string): Promise<FileVersion[]>;
  readVersion(id: string): Promise<OpenedFile>;
  /** Recent files whose contents contain the text, with a snippet around the match. */
  searchContents(query: string): Promise<ContentMatch[]>;
  /** A newer release on GitHub, if there is one. */
  checkForUpdate(): Promise<UpdateInfo | undefined>;
  /** Restarts into a downloaded update (Windows). */
  installUpdate(): Promise<void>;
}

export const IPC = {
  openWindow: 'workdeck:open-window',
  showOpenDialog: 'workdeck:show-open-dialog',
  readFile: 'workdeck:read-file',
  showSaveDialog: 'workdeck:show-save-dialog',
  writeFile: 'workdeck:write-file',
  listRecent: 'workdeck:list-recent',
  setPinned: 'workdeck:set-pinned',
  removeRecent: 'workdeck:remove-recent',
  revealInFolder: 'workdeck:reveal-in-folder',
  setDirty: 'workdeck:set-dirty',
  menuCommand: 'workdeck:menu-command',
  autosave: 'workdeck:autosave',
  listRecovered: 'workdeck:list-recovered',
  readRecovered: 'workdeck:read-recovered',
  discardRecovered: 'workdeck:discard-recovered',
  checkForUpdate: 'workdeck:check-for-update',
  installUpdate: 'workdeck:install-update',
  searchContents: 'workdeck:search-contents',
  listVersions: 'workdeck:list-versions',
  listNotes: 'workdeck:list-notes',
  listMacros: 'workdeck:list-macros',
  saveMacro: 'workdeck:save-macro',
  removeMacro: 'workdeck:remove-macro',
  aiSettings: 'workdeck:ai-settings',
  updateAiSettings: 'workdeck:update-ai-settings',
  askAssistant: 'workdeck:ask-assistant',
  startAiSignIn: 'workdeck:start-ai-sign-in',
  finishAiSignIn: 'workdeck:finish-ai-sign-in',
  readNote: 'workdeck:read-note',
  saveNote: 'workdeck:save-note',
  deleteNote: 'workdeck:delete-note',
  readVersion: 'workdeck:read-version',
} as const;
