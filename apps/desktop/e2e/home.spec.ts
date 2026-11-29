import { _electron as electron, expect, test, type ElectronApplication } from '@playwright/test';
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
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
  const file = join(userData, 'Quarterly Report.xlsx');
  writeFileSync(file, 'not really a docx');
  app = await launch(file);
  const doc = await app.firstWindow();
  await expect(doc.getByText(/Quarterly Report\.xlsx opened \(17 bytes\)/)).toBeVisible();

  const [home] = await Promise.all([
    app.waitForEvent('window'),
    app.evaluate(({ Menu }) => {
      Menu.getApplicationMenu()?.getMenuItemById('home')?.click();
    }),
  ]);
  await expect(home.getByRole('button', { name: 'Quarterly Report.xlsx' })).toBeVisible();
});

test('a new presentation saves as a .pptx with Ctrl+S', async () => {
  const target = join(userData, 'Pitch.pptx');
  app = await launch();
  await app.evaluate(({ dialog }, filePath) => {
    dialog.showSaveDialog = (async () => ({ canceled: false, filePath })) as never;
  }, target);
  const home = await app.firstWindow();
  const [deck] = await Promise.all([
    app.waitForEvent('window'),
    home.getByRole('button', { name: /Blank presentation/ }).click(),
  ]);
  await expect(deck.getByRole('tab', { name: 'Design', exact: true })).toBeVisible();
  await deck.screenshot({ path: 'test-results/slides-window.png' });

  await deck.keyboard.press('ControlOrMeta+S');
  await expect.poll(() => existsSync(target)).toBe(true);
  // A .pptx is a zip package.
  expect(readFileSync(target).subarray(0, 2).toString()).toBe('PK');
  await expect(deck).toHaveTitle(/Pitch/);
});

test('a new document takes typing and saves as a .docx', async () => {
  const target = join(userData, 'Letter.docx');
  app = await launch();
  await app.evaluate(({ dialog }, filePath) => {
    dialog.showSaveDialog = (async () => ({ canceled: false, filePath })) as never;
  }, target);
  const home = await app.firstWindow();
  const [doc] = await Promise.all([
    app.waitForEvent('window'),
    home.getByRole('button', { name: /Blank document/ }).click(),
  ]);
  const page = doc.locator('[contenteditable="true"]').first();
  await page.click();
  await doc.keyboard.type('Dear reader, Workdeck Writer works.');
  await expect(page).toContainText('Dear reader');
  await doc.screenshot({ path: 'test-results/writer-window.png' });

  await doc.keyboard.press('ControlOrMeta+S');
  await expect.poll(() => existsSync(target)).toBe(true);
  expect(readFileSync(target).subarray(0, 2).toString()).toBe('PK');
  await expect(doc).toHaveTitle(/Letter/);
});
