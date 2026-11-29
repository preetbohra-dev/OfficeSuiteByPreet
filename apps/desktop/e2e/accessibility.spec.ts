import {
  _electron as electron,
  expect,
  test,
  type ElectronApplication,
  type Page,
} from '@playwright/test';
import { existsSync, mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { createRequire } from 'node:module';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const appDir = join(import.meta.dirname, '..');
const axeSource = readFileSync(
  createRequire(import.meta.url).resolve('axe-core/axe.min.js'),
  'utf8',
);

interface Violation {
  id: string;
  impact: string | null;
  nodes: { target: string[] }[];
}

/** Serious and critical axe findings on a page (moderate ones, like a missing h1, are left out). */
async function seriousViolations(page: Page): Promise<string[]> {
  // Evaluated over the protocol, so the page's script CSP does not block it.
  await page.evaluate(axeSource);
  const violations = await page.evaluate(() =>
    (window as unknown as { axe: { run(): Promise<{ violations: Violation[] }> } }).axe.run(),
  );
  return violations.violations
    .filter((v) => v.impact === 'serious' || v.impact === 'critical')
    .map((v) => `${v.id}: ${v.nodes.map((n) => n.target.join(' ')).join(', ')}`);
}

function launch(userData: string) {
  return electron.launch({
    args: [appDir],
    cwd: appDir,
    env: { ...process.env, WORKDECK_USER_DATA: userData },
  });
}

test('Home and every editor pass axe in light and dark', async () => {
  test.setTimeout(120_000);
  const userData = mkdtempSync(join(tmpdir(), 'workdeck-a11y-'));
  const app = await launch(userData);
  try {
    const home = await app.firstWindow();
    const pages: [string, Page][] = [['Home', home]];
    for (const [label, name, ready] of [
      ['Blank document', 'Writer', '[contenteditable="true"]'],
      ['Blank workbook', 'Sheets', '.ws-grid'],
      ['Blank presentation', 'Slides', '.wd-sl-stage'],
    ] as const) {
      const [win] = await Promise.all([
        app.waitForEvent('window'),
        home.getByRole('button', { name: new RegExp(label) }).click(),
      ]);
      await win.waitForLoadState();
      await expect(win.getByRole('tab', { name: 'Home', exact: true })).toBeVisible();
      await expect(win.locator(ready).first()).toBeVisible();
      pages.push([name, win]);
    }
    for (const colorScheme of ['light', 'dark'] as const) {
      for (const [name, page] of pages) {
        await page.emulateMedia({ colorScheme });
        expect(await seriousViolations(page), `${name} (${colorScheme})`).toEqual([]);
      }
    }
  } finally {
    await app.evaluate(({ dialog }) => {
      dialog.showMessageBoxSync = (() => 0) as never;
    });
    await app.close();
    rmSync(userData, { recursive: true, force: true, maxRetries: 5, retryDelay: 200 });
  }
});

test('View > Theme switches every window and is remembered', async () => {
  const userData = mkdtempSync(join(tmpdir(), 'workdeck-theme-'));
  let app: ElectronApplication | undefined;
  try {
    app = await launch(userData);
    await app.firstWindow();
    expect(await app.evaluate(({ nativeTheme }) => nativeTheme.themeSource)).toBe('system');
    await app.evaluate(({ Menu }) =>
      Menu.getApplicationMenu()?.getMenuItemById('theme-dark')?.click(),
    );
    await expect
      .poll(() => app!.evaluate(({ nativeTheme }) => nativeTheme.themeSource))
      .toBe('dark');
    const saved = join(userData, 'theme.json');
    await expect.poll(() => (existsSync(saved) ? readFileSync(saved, 'utf8') : '')).toBe('"dark"');
    await app.close();
    app = undefined;

    app = await launch(userData);
    await app.firstWindow();
    expect(await app.evaluate(({ nativeTheme }) => nativeTheme.themeSource)).toBe('dark');
    expect(
      await app.evaluate(
        ({ Menu }) => Menu.getApplicationMenu()?.getMenuItemById('theme-dark')?.checked,
      ),
    ).toBe(true);
  } finally {
    await app?.close();
    rmSync(userData, { recursive: true, force: true, maxRetries: 5, retryDelay: 200 });
  }
});
