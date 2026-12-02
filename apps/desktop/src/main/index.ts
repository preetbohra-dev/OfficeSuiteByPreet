import { app, BrowserWindow, dialog, ipcMain, shell } from 'electron';
import type { AiRequest, AiSettingsUpdate, AiSignInService } from '../shared/ai';
import { IPC } from '../shared/api';
import {
  APPS,
  DOCUMENT_KINDS,
  extensionOf,
  kindFromPath,
  type DocumentKind,
  type WindowTarget,
} from '../shared/documents';
import {
  approve,
  isApproved,
  listRecent,
  readApproved,
  removeRecent,
  setPinned,
  writeApproved,
} from './files';
import { buildMenu } from './menu';
import {
  discardRecovered,
  isRecoverable,
  listRecovered,
  readRecovered,
  snapshot,
} from './recovery';
import { aiSettings, askAssistant, finishAiSignIn, startAiSignIn, updateAiSettings } from './ai';
import { listMacros, removeMacro, saveMacro } from './macros';
import { deleteNote, listNotes, readNote, saveNote } from './notes';
import { searchRecent } from './search';
import { isVersion, listVersions, readVersion } from './versions';
import { loadTheme, setTheme } from './theme';
import { checkForUpdate, installUpdate } from './updates';
import { openWindow, setDirty } from './windows';

// Lets tests run against an empty, throwaway profile.
if (process.env.WORKDECK_USER_DATA) app.setPath('userData', process.env.WORKDECK_USER_DATA);

/** Files the OS asked us to open before the app was ready (macOS open-file, Windows argv). */
const pending: string[] = [];

function openPath(path: string): void {
  const kind = kindFromPath(path);
  if (!kind) return;
  approve(path);
  if (app.isReady()) openWindow({ view: kind, path });
  else pending.push(path);
}

function pathsFromArgv(argv: string[]): string[] {
  return argv
    .slice(app.isPackaged ? 1 : 2)
    .filter((arg) => !arg.startsWith('-') && kindFromPath(arg));
}

function filters(kind?: DocumentKind): Electron.FileFilter[] {
  const kinds = kind ? [kind] : DOCUMENT_KINDS;
  const all = kinds.flatMap((k) => APPS[k].extensions);
  return [
    { name: kind ? `${APPS[kind].name} files` : 'All Workdeck files', extensions: all },
    ...kinds.map((k) => ({ name: `${APPS[k].label}s`, extensions: APPS[k].extensions })),
  ];
}

async function showOpenDialog(parent: BrowserWindow | null, kind?: DocumentKind): Promise<void> {
  const options: Electron.OpenDialogOptions = {
    properties: ['openFile', 'multiSelections'],
    filters: filters(kind),
  };
  const result = parent
    ? await dialog.showOpenDialog(parent, options)
    : await dialog.showOpenDialog(options);
  for (const path of result.filePaths) openPath(path);
}

function registerIpc(): void {
  ipcMain.handle(IPC.openWindow, async (_e, target: WindowTarget) => {
    if (target.path && !isApproved(target.path)) throw new Error('Unknown file.');
    if (target.recovered && !(await isRecoverable(target.recovered)))
      throw new Error('Unknown recovered file.');
    if (target.version && !(await isVersion(target.version))) throw new Error('Unknown version.');
    openWindow(target);
  });
  ipcMain.on(IPC.autosave, (e, data: Uint8Array) => {
    const window = BrowserWindow.fromWebContents(e.sender);
    if (window) void snapshot(window.id, data);
  });
  ipcMain.handle(IPC.listRecovered, () => listRecovered());
  ipcMain.handle(IPC.readRecovered, (_e, id: string) => readRecovered(id));
  ipcMain.handle(IPC.discardRecovered, async (_e, id: string) => {
    await discardRecovered(id);
    return listRecovered();
  });
  ipcMain.handle(IPC.checkForUpdate, () => checkForUpdate());
  ipcMain.handle(IPC.installUpdate, () => installUpdate());
  ipcMain.handle(IPC.listVersions, (_e, path: string) =>
    isApproved(path) ? listVersions(path) : [],
  );
  ipcMain.handle(IPC.readVersion, (_e, id: string) => readVersion(id));
  ipcMain.handle(IPC.listNotes, () => listNotes());
  ipcMain.handle(IPC.listMacros, () => listMacros());
  ipcMain.handle(IPC.saveMacro, (_e, macro: unknown) => saveMacro(macro));
  ipcMain.handle(IPC.removeMacro, (_e, id: string) => removeMacro(id));
  ipcMain.handle(IPC.aiSettings, () => aiSettings());
  ipcMain.handle(IPC.updateAiSettings, (_e, update: AiSettingsUpdate) => updateAiSettings(update));
  ipcMain.handle(IPC.askAssistant, (_e, request: AiRequest) => {
    const ok =
      typeof request?.app === 'string' &&
      typeof request.context === 'string' &&
      Array.isArray(request.messages) &&
      request.messages.length > 0 &&
      request.messages.every(
        (m) => (m?.role === 'user' || m?.role === 'assistant') && typeof m.content === 'string',
      );
    if (!ok) throw new Error('Bad assistant request.');
    return askAssistant(request);
  });
  ipcMain.handle(IPC.startAiSignIn, (_e, service: AiSignInService) => startAiSignIn(service));
  ipcMain.handle(IPC.finishAiSignIn, () => finishAiSignIn());
  ipcMain.handle(IPC.readNote, (_e, id: string) => readNote(id));
  ipcMain.handle(IPC.saveNote, (_e, id: string | undefined, text: unknown) =>
    saveNote(id, typeof text === 'string' ? text : ''),
  );
  ipcMain.handle(IPC.deleteNote, (_e, id: string) => deleteNote(id));
  ipcMain.handle(IPC.searchContents, (_e, query: unknown) =>
    typeof query === 'string' ? searchRecent(query.slice(0, 200)) : [],
  );
  ipcMain.handle(IPC.showOpenDialog, (e, kind?: DocumentKind) =>
    showOpenDialog(BrowserWindow.fromWebContents(e.sender), kind),
  );
  ipcMain.handle(IPC.readFile, (_e, path: string) => readApproved(path));
  ipcMain.handle(IPC.writeFile, (_e, path: string, data: Uint8Array) => writeApproved(path, data));
  ipcMain.handle(IPC.showSaveDialog, async (e, kind: DocumentKind, defaultName: string) => {
    const parent = BrowserWindow.fromWebContents(e.sender);
    const options: Electron.SaveDialogOptions = {
      defaultPath: defaultName,
      // The requested format first, so the dialog starts on it.
      filters: [...APPS[kind].extensions]
        .sort(
          (a, b) => Number(b === extensionOf(defaultName)) - Number(a === extensionOf(defaultName)),
        )
        .map((ext) => ({ name: ext.toUpperCase(), extensions: [ext] })),
    };
    const result = parent
      ? await dialog.showSaveDialog(parent, options)
      : await dialog.showSaveDialog(options);
    if (result.canceled || !result.filePath) return undefined;
    // The editor already serialised the requested format: a typed name with another extension
    // (Notes.odt while saving .docx) gets the right one added instead of mislabelled bytes.
    const wanted = extensionOf(defaultName);
    const path =
      wanted && extensionOf(result.filePath) !== wanted
        ? `${result.filePath}.${wanted}`
        : result.filePath;
    approve(path);
    return path;
  });
  ipcMain.handle(IPC.listRecent, () => listRecent());
  ipcMain.handle(IPC.setPinned, (_e, path: string, pinned: boolean) => setPinned(path, pinned));
  ipcMain.handle(IPC.removeRecent, (_e, path: string) => removeRecent(path));
  ipcMain.on(IPC.setDirty, (e, dirty: boolean) => {
    const window = BrowserWindow.fromWebContents(e.sender);
    if (window) setDirty(window, !!dirty);
  });
  ipcMain.handle(IPC.revealInFolder, (_e, path: string) => {
    if (isApproved(path)) shell.showItemInFolder(path);
  });
}

if (!app.requestSingleInstanceLock()) {
  app.quit();
} else {
  // A second launch (double-clicking a file) hands its arguments to this instance.
  app.on('second-instance', (_e, argv) => {
    const paths = pathsFromArgv(argv);
    if (paths.length) paths.forEach(openPath);
    else openWindow({ view: 'home' });
  });
  app.on('open-file', (event, path) => {
    event.preventDefault();
    openPath(path);
  });

  void app.whenReady().then(() => {
    registerIpc();
    buildMenu({
      theme: loadTheme(),
      setTheme: (theme) => void setTheme(theme),
      newDocument: (kind) => openWindow({ view: kind }),
      open: () => void showOpenDialog(BrowserWindow.getFocusedWindow()),
      home: () => openWindow({ view: 'home' }),
    });
    const startup = [...pending, ...pathsFromArgv(process.argv)];
    pending.length = 0;
    if (startup.length) startup.forEach(openPath);
    else openWindow({ view: 'home' });

    app.on('activate', () => {
      if (BrowserWindow.getAllWindows().length === 0) openWindow({ view: 'home' });
    });
  });

  app.on('window-all-closed', () => {
    if (process.platform !== 'darwin') app.quit();
  });
}
