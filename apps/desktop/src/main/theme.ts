import { app, nativeTheme } from 'electron';
import { readFileSync } from 'node:fs';
import { mkdir, rename, writeFile } from 'node:fs/promises';
import { join } from 'node:path';

export type ThemeChoice = 'system' | 'light' | 'dark';
const CHOICES: ThemeChoice[] = ['system', 'light', 'dark'];

const file = () => join(app.getPath('userData'), 'theme.json');

/** The saved theme (System when none or unreadable); every window follows it. */
export function loadTheme(): ThemeChoice {
  let choice: ThemeChoice = 'system';
  try {
    const saved: unknown = JSON.parse(readFileSync(file(), 'utf8'));
    if (CHOICES.includes(saved as ThemeChoice)) choice = saved as ThemeChoice;
  } catch {
    // First run or a damaged file: follow the system.
  }
  nativeTheme.themeSource = choice;
  return choice;
}

/** Switches every window's prefers-color-scheme at once and remembers the choice. */
export async function setTheme(choice: ThemeChoice): Promise<void> {
  if (!CHOICES.includes(choice)) return;
  nativeTheme.themeSource = choice;
  await mkdir(app.getPath('userData'), { recursive: true });
  await writeFile(`${file()}.tmp`, JSON.stringify(choice));
  await rename(`${file()}.tmp`, file());
}
