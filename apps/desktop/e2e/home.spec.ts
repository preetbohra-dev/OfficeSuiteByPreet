import { _electron as electron, expect, test, type ElectronApplication } from '@playwright/test';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const appDir = join(import.meta.dirname, '..');
let userData: string;
let app: ElectronApplication;

test.beforeEach(async () => {
  userData = mkdtempSync(join(tmpdir(), 'workdeck-e2e-'));
});

test.afterEach(async () => {
  await app?.close();
  rmSync(userData, { recursive: true, force: true });
});

/** Runs the dev build, or the packaged app when WORKDECK_EXECUTABLE points at it. */
function launch(...files: string[]) {
  const executablePath = process.env.WORKDECK_EXECUTABLE;
  return electron.launch({
    ...(executablePath ? { executablePath, args: files } : { args: [appDir, ...files] }),
    cwd: appDir,
    env: { ...process.env, WORKDECK_USER_DATA: userData },
  });
}

test('the Home screen offers a new file in each app', async () => {
  app = await launch();
  const home = await app.firstWindow();
  await expect(home.getByRole('heading', { level: 1 })).toHaveText(
    /Good (morning|afternoon|evening)/,
  );
  for (const label of ['Blank document', 'Blank workbook', 'Blank presentation']) {
    await expect(home.getByRole('button', { name: new RegExp(label) })).toBeVisible();
  }
  await expect(home.getByText(/Files you open will show up here/)).toBeVisible();
});

test('a new document opens in its own window', async () => {
  app = await launch();
  const home = await app.firstWindow();
  const [doc] = await Promise.all([
    app.waitForEvent('window'),
    home.getByRole('button', { name: /Blank workbook/ }).click(),
  ]);
  await expect(doc.getByText('Workdeck Sheets is coming soon.')).toBeVisible();
  await expect(doc).toHaveTitle('Workbook1 - Workdeck Sheets');
  // The shared ribbon chrome from @workdeck/ui is mounted.
  for (const tab of ['Home', 'Insert', 'Layout', 'Review', 'View']) {
    await expect(doc.getByRole('tab', { name: tab, exact: true })).toBeVisible();
  }
  await doc.screenshot({ path: 'test-results/document-window.png' });
});

test('a file passed on the command line opens and joins the recent list', async () => {
  const file = join(userData, 'Quarterly Report.docx');
  writeFileSync(file, 'not really a docx');
  app = await launch(file);
  const doc = await app.firstWindow();
  await expect(doc.getByText(/Quarterly Report\.docx opened \(17 bytes\)/)).toBeVisible();

  const [home] = await Promise.all([
    app.waitForEvent('window'),
    app.evaluate(({ Menu }) => {
      Menu.getApplicationMenu()?.getMenuItemById('home')?.click();
    }),
  ]);
  await expect(home.getByRole('button', { name: 'Quarterly Report.docx' })).toBeVisible();
});
