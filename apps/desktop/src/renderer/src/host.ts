import type { AiRequest } from '../../shared/ai';
import type { SavedMacro } from '../../shared/macros';
import type { WorkdeckApi } from '../../shared/api';
import { APPS, baseName, extensionOf, type DocumentKind } from '../../shared/documents';

/** What the desktop app gives each editor (Writer, Sheets, Slides). */
export interface EditorHost {
  platform: 'mac' | 'windows';
  userName?: string;
  save(data: Uint8Array, format: string, opts: { saveAs: boolean }): Promise<string | undefined>;
  setTitle(title: string): void;
  setDirty(dirty: boolean): void;
  print(): void;
  openAudienceWindow?(): Window | null;
  /** The editor's document in its native format, for autosave. */
  registerSnapshot?(snapshot: () => Uint8Array): void;
  assistant?(request: Omit<AiRequest, 'app'>): Promise<string>;
  macros?: {
    list(): Promise<SavedMacro[]>;
    save(macro: SavedMacro): Promise<SavedMacro[]>;
    remove(id: string): Promise<SavedMacro[]>;
  };
  /** Saves a new file the user chooses, leaving the window's own file as it is. */
  exportFile?(data: Uint8Array, format: string, suggestedName: string): Promise<string | undefined>;
}

type HostApi = Pick<
  WorkdeckApi,
  'platform' | 'userName' | 'showSaveDialog' | 'writeFile' | 'setTitle' | 'setDirty'
> &
  Partial<
    Pick<
      WorkdeckApi,
      'autosave' | 'autosaveInterval' | 'askAssistant' | 'listMacros' | 'saveMacro' | 'removeMacro'
    >
  >;

function untitledName(kind: DocumentKind, format: string): string {
  return `${APPS[kind].label}1.${format}`;
}

function withExtension(name: string, format: string): string {
  const ext = extensionOf(name);
  return ext ? `${name.slice(0, -ext.length)}${format}` : `${name}.${format}`;
}

/**
 * Builds the host for one window. Save writes back to the open file when it already
 * has the requested format; otherwise (new file, Save As, or a format change such as
 * .md to .docx) it asks for a path first, like Office does.
 */
export function createHost(
  api: HostApi,
  kind: DocumentKind,
  initialPath: string | undefined,
  print: () => void = () => window.print(),
  /** Name of a document recovered after a crash: unsaved until saved under a new path. */
  recoveredName?: string,
): EditorHost {
  let path = initialPath;
  let unsaved = !!recoveredName;
  let snapshot: (() => Uint8Array) | undefined;
  let timer: ReturnType<typeof setInterval> | undefined;
  const autosave = () => {
    try {
      if (snapshot) api.autosave?.(snapshot());
    } catch {
      // A failed snapshot keeps the previous one; the next tick tries again.
    }
  };
  /** Autosaves on a timer while there are unsaved changes. */
  const track = (dirty: boolean) => {
    if (dirty && !timer && api.autosave) timer = setInterval(autosave, api.autosaveInterval);
    if (!dirty && timer) {
      clearInterval(timer);
      timer = undefined;
    }
  };
  return {
    platform: api.platform === 'mac' ? 'mac' : 'windows',
    userName: api.userName,
    async save(data, format, { saveAs }) {
      let target = path && !saveAs && extensionOf(path) === format ? path : undefined;
      if (!target) {
        const suggested = path
          ? withExtension(baseName(path), format)
          : recoveredName
            ? withExtension(recoveredName, format)
            : untitledName(kind, format);
        target = await api.showSaveDialog(kind, suggested);
        if (!target) return undefined;
      }
      await api.writeFile(target, data);
      path = target;
      unsaved = false;
      api.setDirty(false);
      track(false);
      return baseName(target);
    },
    setTitle: (title) => api.setTitle(title),
    setDirty: (dirty) => {
      api.setDirty(dirty || unsaved);
      track(dirty || unsaved);
    },
    ...(api.askAssistant
      ? {
          assistant: (request: Omit<AiRequest, 'app'>) =>
            api.askAssistant!({ app: kind, ...request }),
        }
      : {}),
    ...(api.listMacros && api.saveMacro && api.removeMacro
      ? {
          macros: {
            list: () => api.listMacros!(),
            save: (macro: SavedMacro) => api.saveMacro!(macro),
            remove: (id: string) => api.removeMacro!(id),
          },
        }
      : {}),
    async exportFile(data, format, suggestedName) {
      const target = await api.showSaveDialog(kind, withExtension(suggestedName, format));
      if (!target) return undefined;
      await api.writeFile(target, data);
      return baseName(target);
    },
    registerSnapshot: (fn) => {
      snapshot = fn;
      track(unsaved);
    },
    print,
    // The main process opens it on a second display, or refuses when there is none.
    openAudienceWindow: () => window.open('about:blank', 'workdeck-audience'),
  };
}

/** The key each native menu command stands for; editors already handle these keys. */
export function keyForMenuCommand(
  command: string,
  platform: 'mac' | 'windows' | 'linux',
): KeyboardEventInit | undefined {
  const mod = platform === 'mac' ? { metaKey: true } : { ctrlKey: true };
  switch (command) {
    case 'file.save':
      return { key: 's', code: 'KeyS', ...mod };
    case 'file.saveAs':
      return platform === 'mac'
        ? { key: 's', code: 'KeyS', metaKey: true, shiftKey: true }
        : { key: 'F12', code: 'F12' };
    case 'file.print':
      return { key: 'p', code: 'KeyP', ...mod };
    case 'app.commandPalette':
      return { key: 'q', code: 'KeyQ', altKey: true };
    default:
      return undefined;
  }
}

/** Replays native menu clicks as key presses on the focused element. */
export function forwardMenuCommands(
  api: Pick<WorkdeckApi, 'platform' | 'onMenuCommand'>,
): () => void {
  return api.onMenuCommand((command) => {
    const init = keyForMenuCommand(command, api.platform);
    if (!init) return;
    const target = document.activeElement ?? document.body;
    target.dispatchEvent(
      new KeyboardEvent('keydown', { bubbles: true, cancelable: true, ...init }),
    );
  });
}
