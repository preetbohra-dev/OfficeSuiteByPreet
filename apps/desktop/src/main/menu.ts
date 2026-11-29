import { app, BrowserWindow, Menu, type MenuItemConstructorOptions } from 'electron';
import { IPC } from '../shared/api';
import { APPS, DOCUMENT_KINDS, type DocumentKind } from '../shared/documents';
import type { ThemeChoice } from './theme';

interface MenuActions {
  newDocument(kind: DocumentKind): void;
  open(): void;
  home(): void;
  theme: ThemeChoice;
  setTheme(theme: ThemeChoice): void;
}

/** Sends a command to the focused window's renderer, which runs it through its registry. */
function send(command: string): void {
  BrowserWindow.getFocusedWindow()?.webContents.send(IPC.menuCommand, command);
}

export function buildMenu(actions: MenuActions): void {
  const isMac = process.platform === 'darwin';
  const newItems: MenuItemConstructorOptions[] = DOCUMENT_KINDS.map((kind, i) => ({
    label: `New ${APPS[kind].label}`,
    accelerator: i === 0 ? 'CmdOrCtrl+N' : undefined,
    click: () => actions.newDocument(kind),
  }));

  const template: MenuItemConstructorOptions[] = [
    ...(isMac ? [{ role: 'appMenu' as const }] : []),
    {
      label: '&File',
      submenu: [
        ...newItems,
        { type: 'separator' },
        { label: 'Open…', accelerator: 'CmdOrCtrl+O', click: () => actions.open() },
        {
          id: 'home',
          label: 'Home',
          accelerator: 'CmdOrCtrl+Shift+H',
          click: () => actions.home(),
        },
        { type: 'separator' },
        // Editors handle these keys themselves, so the menu shows them without taking them.
        {
          label: 'Save',
          accelerator: 'CmdOrCtrl+S',
          registerAccelerator: false,
          click: () => send('file.save'),
        },
        {
          label: 'Save As…',
          accelerator: isMac ? 'Cmd+Shift+S' : 'F12',
          registerAccelerator: false,
          click: () => send('file.saveAs'),
        },
        {
          label: 'Print…',
          accelerator: 'CmdOrCtrl+P',
          registerAccelerator: false,
          click: () => send('file.print'),
        },
        { type: 'separator' },
        isMac ? { role: 'close' } : { role: 'quit', label: 'Exit' },
      ],
    },
    { role: 'editMenu' },
    {
      label: '&View',
      submenu: [
        { role: 'zoomIn' },
        { role: 'zoomOut' },
        { role: 'resetZoom' },
        { type: 'separator' },
        { role: 'togglefullscreen' },
        { type: 'separator' },
        {
          label: 'Theme',
          submenu: (
            [
              ['system', 'Use System Setting'],
              ['light', 'Light'],
              ['dark', 'Dark'],
            ] as const
          ).map(([theme, label]) => ({
            id: `theme-${theme}`,
            label,
            type: 'radio' as const,
            checked: actions.theme === theme,
            click: () => actions.setTheme(theme),
          })),
        },
        ...(app.isPackaged
          ? []
          : [{ type: 'separator' as const }, { role: 'toggleDevTools' as const }]),
      ],
    },
    { role: 'windowMenu' },
    {
      role: 'help',
      submenu: [
        {
          label: 'Tell Me What You Want to Do',
          accelerator: 'Alt+Q',
          registerAccelerator: false,
          click: () => send('app.commandPalette'),
        },
      ],
    },
  ];
  Menu.setApplicationMenu(Menu.buildFromTemplate(template));
}
