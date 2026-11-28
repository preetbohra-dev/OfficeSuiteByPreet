import { app, BrowserWindow, shell } from 'electron';
import { join } from 'node:path';
import { samePath, targetToQuery, type WindowTarget } from '../shared/documents';

const targets = new Map<number, WindowTarget>();

export function targetOf(window: BrowserWindow): WindowTarget | undefined {
  return targets.get(window.id);
}

/** Opens a window, or focuses the one already showing that file or the Home screen. */
export function openWindow(target: WindowTarget): BrowserWindow {
  for (const window of BrowserWindow.getAllWindows()) {
    const shown = targets.get(window.id);
    const same =
      shown &&
      ((target.view === 'home' && shown.view === 'home') ||
        (target.path && shown.path && samePath(target.path, shown.path)));
    if (same) {
      if (window.isMinimized()) window.restore();
      window.focus();
      return window;
    }
  }

  const window = new BrowserWindow({
    width: target.view === 'home' ? 1100 : 1280,
    height: target.view === 'home' ? 720 : 860,
    minWidth: 720,
    minHeight: 480,
    show: false,
    title: 'Workdeck',
    backgroundColor: '#f3f3f3',
    webPreferences: {
      preload: join(import.meta.dirname, '../preload/index.cjs'),
      contextIsolation: true,
      sandbox: true,
      nodeIntegration: false,
      spellcheck: true,
      additionalArguments: [`--workdeck-version=${app.getVersion()}`],
    },
  });
  targets.set(window.id, target);
  const id = window.id;
  window.on('closed', () => targets.delete(id));
  window.once('ready-to-show', () => window.show());

  // Links open in the user's browser; the app never navigates away from itself.
  window.webContents.setWindowOpenHandler(({ url }) => {
    if (/^https?:/.test(url)) void shell.openExternal(url);
    return { action: 'deny' };
  });
  window.webContents.on('will-navigate', (event) => event.preventDefault());

  const query = targetToQuery(target);
  const devUrl = process.env.ELECTRON_RENDERER_URL;
  if (devUrl) {
    void window.loadURL(`${devUrl}?${new URLSearchParams(query)}`);
  } else {
    void window.loadFile(join(import.meta.dirname, '../renderer/index.html'), { query });
  }
  return window;
}
