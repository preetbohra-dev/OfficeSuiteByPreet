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
}

type HostApi = Pick<
  WorkdeckApi,
  'platform' | 'userName' | 'showSaveDialog' | 'writeFile' | 'setTitle' | 'setDirty'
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
): EditorHost {
  let path = initialPath;
  return {
    platform: api.platform === 'mac' ? 'mac' : 'windows',
    userName: api.userName,
    async save(data, format, { saveAs }) {
      let target = path && !saveAs && extensionOf(path) === format ? path : undefined;
      if (!target) {
        const suggested = path ? withExtension(baseName(path), format) : untitledName(kind, format);
        target = await api.showSaveDialog(kind, suggested);
        if (!target) return undefined;
      }
      await api.writeFile(target, data);
      path = target;
      api.setDirty(false);
      return baseName(target);
    },
    setTitle: (title) => api.setTitle(title),
    setDirty: (dirty) => api.setDirty(dirty),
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
