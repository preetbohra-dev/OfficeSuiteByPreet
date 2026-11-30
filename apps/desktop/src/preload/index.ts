import { contextBridge, ipcRenderer } from 'electron';
import { IPC, type WorkdeckApi } from '../shared/api';

const platform =
  process.platform === 'darwin' ? 'mac' : process.platform === 'win32' ? 'windows' : 'linux';

const argument = (name: string) =>
  process.argv.find((arg) => arg.startsWith(`--${name}=`))?.slice(name.length + 3) ?? '';

const api: WorkdeckApi = {
  platform,
  version: argument('workdeck-version'),
  userName: argument('workdeck-user'),
  openWindow: (target) => ipcRenderer.invoke(IPC.openWindow, target),
  showOpenDialog: (kind) => ipcRenderer.invoke(IPC.showOpenDialog, kind),
  readFile: (path) => ipcRenderer.invoke(IPC.readFile, path),
  showSaveDialog: (kind, name) => ipcRenderer.invoke(IPC.showSaveDialog, kind, name),
  writeFile: (path, data) => ipcRenderer.invoke(IPC.writeFile, path, data),
  listRecent: () => ipcRenderer.invoke(IPC.listRecent),
  setPinned: (path, pinned) => ipcRenderer.invoke(IPC.setPinned, path, pinned),
  removeRecent: (path) => ipcRenderer.invoke(IPC.removeRecent, path),
  revealInFolder: (path) => ipcRenderer.invoke(IPC.revealInFolder, path),
  // Electron mirrors the page title onto the window title.
  setTitle: (title) => {
    document.title = title;
  },
  setDirty: (dirty) => ipcRenderer.send(IPC.setDirty, dirty),
  autosaveInterval: Number(argument('workdeck-autosave')) || 60_000,
  autosave: (data) => ipcRenderer.send(IPC.autosave, data),
  listRecovered: () => ipcRenderer.invoke(IPC.listRecovered),
  readRecovered: (id) => ipcRenderer.invoke(IPC.readRecovered, id),
  discardRecovered: (id) => ipcRenderer.invoke(IPC.discardRecovered, id),
  checkForUpdate: () => ipcRenderer.invoke(IPC.checkForUpdate),
  installUpdate: () => ipcRenderer.invoke(IPC.installUpdate),
  searchContents: (query) => ipcRenderer.invoke(IPC.searchContents, query),
  listVersions: (path) => ipcRenderer.invoke(IPC.listVersions, path),
  listNotes: () => ipcRenderer.invoke(IPC.listNotes),
  listMacros: () => ipcRenderer.invoke(IPC.listMacros),
  saveMacro: (macro) => ipcRenderer.invoke(IPC.saveMacro, macro),
  removeMacro: (id) => ipcRenderer.invoke(IPC.removeMacro, id),
  aiSettings: () => ipcRenderer.invoke(IPC.aiSettings),
  updateAiSettings: (update) => ipcRenderer.invoke(IPC.updateAiSettings, update),
  askAssistant: (request) => ipcRenderer.invoke(IPC.askAssistant, request),
  startAiSignIn: (service) => ipcRenderer.invoke(IPC.startAiSignIn, service),
  finishAiSignIn: () => ipcRenderer.invoke(IPC.finishAiSignIn),
  readNote: (id) => ipcRenderer.invoke(IPC.readNote, id),
  saveNote: (id, text) => ipcRenderer.invoke(IPC.saveNote, id, text),
  deleteNote: (id) => ipcRenderer.invoke(IPC.deleteNote, id),
  readVersion: (id) => ipcRenderer.invoke(IPC.readVersion, id),
  onMenuCommand: (listener) => {
    const handler = (_e: Electron.IpcRendererEvent, command: string) => listener(command);
    ipcRenderer.on(IPC.menuCommand, handler);
    return () => ipcRenderer.off(IPC.menuCommand, handler);
  },
};

contextBridge.exposeInMainWorld('workdeck', api);
