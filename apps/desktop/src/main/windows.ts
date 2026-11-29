import { app, BrowserWindow, dialog, screen, shell } from 'electron';
import { userInfo } from 'node:os';
import { join } from 'node:path';
import { samePath, targetToQuery, type WindowTarget } from '../shared/documents';
import { forget, track } from './recovery';

const targets = new Map<number, WindowTarget>();
const dirty = new Set<number>();

/** Marks a window as having unsaved changes (macOS also shows the dot in the close button). */
export function setDirty(window: BrowserWindow, isDirty: boolean): void {
  if (isDirty) dirty.add(window.id);
  else {
    dirty.delete(window.id);
    // Saved: the autosaved copy is no longer needed.
    void forget(window.id);
  }
  if (process.platform === 'darwin') window.setDocumentEdited(isDirty);
}

/** The OS account name, or empty when it cannot be read (some containers have none). */
function userName(): string {
  try {
    return userInfo().username;
  } catch {
    return '';
  }
}

/** Name the Slides editor gives `window.open` for the slide show's audience window. */
export const AUDIENCE_FRAME = 'workdeck-audience';

/**
 * A borderless full-screen window on a display other than the presenter's, for the
 * slide show audience. Denied with only one display: the show stays in its window.
 */
function audienceWindow(
  presenter: BrowserWindow,
): ReturnType<Parameters<BrowserWindow['webContents']['setWindowOpenHandler']>[0]> {
  const here = screen.getDisplayMatching(presenter.getBounds());
  const other = screen.getAllDisplays().find((d) => d.id !== here.id);
  if (!other) return { action: 'deny' };
  const { x, y, width, height } = other.bounds;
  return {
    action: 'allow',
    overrideBrowserWindowOptions: {
      x,
      y,
      width,
      height,
      frame: false,
      fullscreen: true,
      autoHideMenuBar: true,
      backgroundColor: '#000000',
      title: 'Slide Show',
    },
  };
}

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
        (target.view === 'notes' && shown.view === 'notes') ||
        (target.path && shown.path && samePath(target.path, shown.path)) ||
        (target.recovered && shown.recovered === target.recovered) ||
        (target.version && shown.version === target.version));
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
    // Packaged builds take the icon from the executable; dev runs use the source PNG.
    ...(app.isPackaged ? {} : { icon: join(import.meta.dirname, '../../build/icon.png') }),
    backgroundColor: '#f3f3f3',
    webPreferences: {
      preload: join(import.meta.dirname, '../preload/index.cjs'),
      contextIsolation: true,
      sandbox: true,
      nodeIntegration: false,
      spellcheck: true,
      additionalArguments: [
        `--workdeck-version=${app.getVersion()}`,
        `--workdeck-user=${userName()}`,
        // Tests shorten the autosave interval.
        `--workdeck-autosave=${Number(process.env.WORKDECK_AUTOSAVE_MS) || 60_000}`,
      ],
    },
  });
  targets.set(window.id, target);
  const id = window.id;
  void track(id, target);
  window.on('closed', () => {
    targets.delete(id);
    dirty.delete(id);
    // Closed on purpose (saved, or "Close Without Saving"): nothing to recover.
    void forget(id, true);
  });
  window.on('close', (event) => {
    if (!dirty.has(id)) return;
    const choice = dialog.showMessageBoxSync(window, {
      type: 'warning',
      buttons: ['Close Without Saving', 'Cancel'],
      defaultId: 1,
      cancelId: 1,
      message: `Close "${window.getTitle()}" without saving?`,
      detail: 'Your changes since the last save will be lost.',
    });
    if (choice === 1) event.preventDefault();
  });
  window.once('ready-to-show', () => window.show());

  // Links open in the user's browser; the app never navigates away from itself.
  window.webContents.setWindowOpenHandler(({ url, frameName }) => {
    if (url === 'about:blank' && frameName === AUDIENCE_FRAME) return audienceWindow(window);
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
