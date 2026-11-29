import { _electron as electron, expect, test, type ElectronApplication } from '@playwright/test';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

// Negative tests: damaged, foreign and odd files must never crash a window. Each one either
// opens or shows a clear "could not open" message, and the window stays usable.

const appDir = join(import.meta.dirname, '..');
let dir: string;
let app: ElectronApplication | undefined;

test.beforeEach(() => {
  dir = mkdtempSync(join(tmpdir(), 'workdeck-bad-'));
});

test.afterEach(async () => {
  await app?.evaluate(({ dialog }) => {
    dialog.showMessageBoxSync = (() => 0) as never;
  });
  await app?.close();
  app = undefined;
  rmSync(dir, { recursive: true, force: true });
});

const GARBAGE = Buffer.from('this is not an office file at all \x00\x01\x02', 'binary');
const TRUNCATED_ZIP = Buffer.from([0x50, 0x4b, 0x03, 0x04, 0x14, 0x00, 0x00, 0x00, 0x08]);
// The OLE header used by encrypted Office files and old .doc/.xls/.ppt.
const OLE = Buffer.concat([
  Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]),
  Buffer.alloc(504),
]);

async function open(name: string, data: Buffer | string) {
  const file = join(dir, name);
  writeFileSync(file, data);
  app = await electron.launch({
    args: [appDir, file],
    cwd: appDir,
    env: { ...process.env, WORKDECK_USER_DATA: dir },
  });
  const page = await app.firstWindow();
  const errors: string[] = [];
  page.on('pageerror', (e) => errors.push(e.message));
  page.on('crash', () => errors.push('renderer crashed'));
  return { page, errors };
}

for (const ext of ['docx', 'xlsx', 'pptx']) {
  for (const [kind, data] of [
    ['garbage', GARBAGE],
    ['a truncated zip', TRUNCATED_ZIP],
    ['an encrypted or legacy Office file', OLE],
  ] as const) {
    test(`a .${ext} that is ${kind} shows an error and the window stays usable`, async () => {
      const { page, errors } = await open(`broken.${ext}`, data);
      await expect(page.getByText(/could(n't| not) open/i).first()).toBeVisible();
      // Sheets reports it in a message box: dismiss it the way a user would.
      if (await page.getByRole('dialog').count()) {
        await page.keyboard.press('Escape');
        await expect(page.getByRole('dialog')).toHaveCount(0);
      }
      // The window still works: the ribbon answers.
      await expect(page.getByRole('tab', { name: 'Home', exact: true })).toBeVisible();
      await page.getByRole('tab', { name: 'View', exact: true }).click();
      expect(errors).toEqual([]);
    });
  }

  test(`an empty .${ext} opens as a new file`, async () => {
    const { page, errors } = await open(`empty.${ext}`, '');
    await expect(page.getByRole('tab', { name: 'Home', exact: true })).toBeVisible();
    await expect(page.getByText(/could(n't| not) open/i)).toHaveCount(0);
    expect(errors).toEqual([]);
  });
}

test('a CSV with broken quoting still opens', async () => {
  const { page, errors } = await open('odd.csv', 'a,"b""c\n"unterminated,1\n,,,\n\n"x\ny",2');
  await expect(page.getByRole('application', { name: /grid/ })).toBeVisible();
  expect(errors).toEqual([]);
});

test('a 2 MB text file opens in Writer', async () => {
  const line = 'Workdeck handles long documents without freezing. '.repeat(4) + '\n';
  const { page, errors } = await open('long.txt', line.repeat(Math.ceil(2_000_000 / line.length)));
  await expect(page.locator('[contenteditable="true"]').first()).toBeVisible({ timeout: 30_000 });
  await expect(page.getByText(/Page 1 of \d+/)).toBeVisible({ timeout: 30_000 });
  expect(errors).toEqual([]);
});
