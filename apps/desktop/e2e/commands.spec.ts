import {
  _electron as electron,
  expect,
  test,
  type ElectronApplication,
  type Page,
} from '@playwright/test';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

// Runs every command each app offers (every ribbon button, menu item and shortcut goes
// through one) against a document with content, and fails on any crash, hang or console error.

interface Commands {
  ids(): string[];
  isEnabled(id: string): boolean;
  run(id: string): Promise<boolean>;
}

const appDir = join(import.meta.dirname, '..');
let userData: string;
let app: ElectronApplication;

test.beforeEach(() => {
  userData = mkdtempSync(join(tmpdir(), 'workdeck-sweep-'));
});

test.afterEach(async () => {
  await app?.evaluate(({ dialog }) => {
    dialog.showMessageBoxSync = (() => 0) as never;
  });
  await app?.close();
  rmSync(userData, { recursive: true, force: true });
});

async function openNew(tile: RegExp): Promise<Page> {
  app = await electron.launch({
    args: [appDir],
    cwd: appDir,
    env: { ...process.env, WORKDECK_USER_DATA: userData },
  });
  // Native dialogs would block the sweep: answer them all.
  await app.evaluate(({ dialog }, dir) => {
    dialog.showSaveDialog = (async () => ({ canceled: false, filePath: `${dir}/saved` })) as never;
    dialog.showOpenDialog = (async () => ({ canceled: true, filePaths: [] })) as never;
    dialog.showMessageBox = (async () => ({ response: 0, checkboxChecked: false })) as never;
    dialog.showMessageBoxSync = (() => 0) as never;
  }, userData);
  const home = await app.firstWindow();
  const [page] = await Promise.all([
    app.waitForEvent('window'),
    home.getByRole('button', { name: tile }).click(),
  ]);
  await page.waitForFunction(() => '__workdeckCommands' in globalThis);
  // Pictures use a file input; answer it with no file instead of opening a dialog.
  page.on('filechooser', (chooser) => void chooser.setFiles([]));
  await page.evaluate(() => {
    window.print = () => {};
  });
  return page;
}

/** Commands that end the session or leave the app; covered by their own tests. */
const SKIP = /close|exit|quit|newWindow/i;

async function sweep(page: Page): Promise<string[]> {
  const problems: string[] = [];
  page.on('pageerror', (e) => {
    const where = (e.stack ?? '').split(/\r?\n/).slice(1, 6).join(' | ');
    problems.push(`page error: ${e.message} ${where}`);
  });
  page.on('crash', () => problems.push('renderer crashed'));
  page.on('console', (m) => {
    if (m.type() === 'error') problems.push(`console error: ${m.text()}`);
  });
  const ids = await page.evaluate(() =>
    (globalThis as unknown as { __workdeckCommands: Commands }).__workdeckCommands.ids(),
  );
  expect(ids.length).toBeGreaterThan(20);
  // A command that never returns freezes the page; pausing it shows where it is stuck.
  const cdp = await page.context().newCDPSession(page);
  await cdp.send('Debugger.enable');
  const stackWhenPaused = () =>
    new Promise<string>((resolve) =>
      cdp.once('Debugger.paused', (e) =>
        resolve(
          e.callFrames
            .slice(0, 10)
            .map(
              (f) =>
                `    at ${f.functionName || '(anonymous)'} ${f.url.split('/').pop()}:${f.location.lineNumber + 1}`,
            )
            .join(String.fromCharCode(10)),
        ),
      ),
    );
  for (const id of ids) {
    if (SKIP.test(id)) continue;
    const before = problems.length;
    const run = page
      .evaluate(async (commandId) => {
        const c = (globalThis as unknown as { __workdeckCommands?: Commands }).__workdeckCommands;
        if (!c) return 'commands gone';
        if (!c.isEnabled(commandId)) return 'disabled';
        try {
          await c.run(commandId);
          return 'ok';
        } catch (e) {
          return `threw ${e instanceof Error ? e.message : String(e)}`;
        }
      }, id)
      .catch((e: Error) => `evaluate failed: ${e.message}`);
    const outcome = await Promise.race([
      run,
      new Promise<string>((r) => setTimeout(() => r('hung'), 8000)),
    ]);
    if (outcome === 'hung') {
      const stack = stackWhenPaused();
      await cdp.send('Debugger.pause');
      problems.push(`${id}: hung
${await stack}`);
      break;
    }
    // Close whatever the command opened (dialogs, menus, Backstage, slide show).
    await page.keyboard.press('Escape');
    await page.keyboard.press('Escape');
    if (outcome !== 'ok' && outcome !== 'disabled') problems.push(`${id}: ${outcome}`);
    for (const p of problems.slice(before)) if (!p.startsWith(id)) problems.push(`  (after ${id})`);
  }
  return problems;
}

test('every Writer command runs without errors', async () => {
  const page = await openNew(/Blank document/);
  const text = page.locator('[contenteditable="true"]').first();
  const box = (await text.boundingBox())!;
  await page.mouse.click(box.x + 120, box.y + 120);
  await page.keyboard.type('Workdeck sweep. Second sentence here.');
  await page.keyboard.press('Shift+Home');
  expect(await sweep(page)).toEqual([]);
  await expect(page.locator('[contenteditable="true"]').first()).toBeVisible();
});

test('every Sheets command runs without errors', async () => {
  const page = await openNew(/Blank workbook/);
  const grid = page.getByRole('application', { name: /grid/ });
  const box = (await grid.boundingBox())!;
  await page.mouse.click(box.x + 200, box.y + 80);
  for (const v of ['3', '1', '2', '=SUM(B2:B4)']) {
    await page.keyboard.type(v);
    await page.keyboard.press('Enter');
  }
  await page.mouse.move(box.x + 200, box.y + 80);
  await page.mouse.down();
  await page.mouse.move(box.x + 200, box.y + 140, { steps: 4 });
  await page.mouse.up();
  expect(await sweep(page)).toEqual([]);
  await expect(page.getByRole('application', { name: /grid/ })).toBeVisible();
});

test('every Slides command runs without errors', async () => {
  const page = await openNew(/Blank presentation/);
  await page.keyboard.press('ControlOrMeta+M');
  expect(await sweep(page)).toEqual([]);
  await expect(page.getByRole('tab', { name: 'Design', exact: true })).toBeVisible();
});
