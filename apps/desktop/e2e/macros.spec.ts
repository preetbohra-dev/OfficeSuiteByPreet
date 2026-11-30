import { _electron as electron, expect, test, type ElectronApplication } from '@playwright/test';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const appDir = join(import.meta.dirname, '..');
let userData: string;
let app: ElectronApplication;

test.beforeEach(() => {
  userData = mkdtempSync(join(tmpdir(), 'workdeck-macros-'));
});

test.afterEach(async () => {
  await app?.evaluate(({ dialog }) => {
    dialog.showMessageBoxSync = (() => 0) as never;
  });
  await app?.close();
  rmSync(userData, { recursive: true, force: true, maxRetries: 5, retryDelay: 200 });
});

test('writes, runs, records and saves macros in Sheets', async () => {
  const executablePath = process.env.WORKDECK_EXECUTABLE;
  app = await electron.launch({
    ...(executablePath ? { executablePath, args: [] } : { args: [appDir] }),
    cwd: appDir,
    env: { ...process.env, WORKDECK_USER_DATA: userData },
  });
  const home = await app.firstWindow();
  const [page] = await Promise.all([
    app.waitForEvent('window'),
    home.getByRole('button', { name: /Blank workbook/ }).click(),
  ]);
  const errors: string[] = [];
  page.on('pageerror', (e) => errors.push(e.message));

  const nameBox = page.getByRole('combobox', { name: 'Name Box' });
  const formulaBar = page.getByLabel('Formula Bar');
  const cellEditor = page.getByLabel('Cell editor');
  // A ribbon click hands focus back to the grid a moment later; jumping before then loses it.
  const settled = () =>
    page.waitForFunction(() => !document.activeElement?.closest('.wd-rb-btn, [role="tab"]'));
  const goTo = async (ref: string) => {
    await settled();
    await nameBox.fill(ref);
    await nameBox.press('Enter');
    await expect(cellEditor).toBeFocused();
    await expect(nameBox).toHaveValue(ref);
  };
  await goTo('B2');
  await page.keyboard.type('5');
  await page.keyboard.press('Enter');

  // Write and run a macro.
  await page.getByRole('tab', { name: 'View' }).click();
  await page.getByRole('button', { name: 'View Macros' }).click();
  const dialog = page.getByRole('dialog', { name: 'Macros' });
  await dialog.getByLabel('Name').fill('Double B2');
  await dialog
    .getByLabel('Macro code')
    .fill(
      'log("B2 is", sheet.get("B2"));\nsheet.set("C2", sheet.get("B2") * 2);\nsheet.format("C2", { bold: true });',
    );
  await dialog.getByRole('button', { name: 'Run' }).click();
  await expect(dialog.getByRole('status')).toHaveText('B2 is 5\nDone: 2 changes.');
  await dialog.getByRole('button', { name: 'Save' }).click();
  await expect(dialog.getByRole('button', { name: 'Double B2' })).toBeVisible();

  // A macro error changes nothing.
  await dialog.getByLabel('Macro code').fill('sheet.set("C3", 1);\nsheet.set("oops", 1);');
  await dialog.getByRole('button', { name: 'Run' }).click();
  await expect(dialog.getByRole('status')).toHaveText('Error: Not a cell address: oops');
  await dialog.getByRole('button', { name: 'Close' }).last().click();

  await goTo('C2');
  await expect(formulaBar).toHaveText('10');
  await goTo('C3');
  await expect(formulaBar).toHaveText('');

  // Record typing, then save the recording as a macro.
  await page.getByRole('button', { name: 'Record Macro' }).click();
  await goTo('D4');
  await page.keyboard.type('hello');
  await page.keyboard.press('Enter');
  await page.getByRole('button', { name: 'Record Macro' }).click();
  await expect(dialog.getByLabel('Macro code')).toHaveValue('sheet.set("D4", "hello");\n');
  await dialog.getByRole('button', { name: 'Save' }).click();
  await expect(dialog.getByRole('button', { name: 'Recorded macro' })).toBeVisible();

  // Replaying the recording elsewhere: undo the typing, run the macro, the cell comes back.
  await dialog.getByRole('button', { name: 'Close' }).last().click();
  await expect(cellEditor).toBeFocused();
  await page.keyboard.press('ControlOrMeta+z');
  await goTo('D4');
  await expect(formulaBar).toHaveText('');
  await page.getByRole('button', { name: 'View Macros' }).click();
  await dialog.getByRole('button', { name: 'Recorded macro' }).click();
  await dialog.getByRole('button', { name: 'Run' }).click();
  await expect(dialog.getByRole('status')).toHaveText('Done: 1 change.');
  await dialog.getByRole('button', { name: 'Close' }).last().click();
  await goTo('D4');
  await expect(formulaBar).toHaveText('hello');

  // The library lives in the app's own data, not the document.
  const saved = JSON.parse(readFileSync(join(userData, 'macros.json'), 'utf8')) as {
    name: string;
  }[];
  expect(saved.map((m) => m.name)).toEqual(['Double B2', 'Recorded macro']);
  expect(errors).toEqual([]);
});
