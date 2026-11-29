import { _electron as electron, expect, test, type ElectronApplication } from '@playwright/test';
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const appDir = join(import.meta.dirname, '..');
let userData: string;
let app: ElectronApplication;

test.beforeEach(() => {
  userData = mkdtempSync(join(tmpdir(), 'workdeck-pdf-'));
});

test.afterEach(async () => {
  await app?.close();
  rmSync(userData, { recursive: true, force: true, maxRetries: 5, retryDelay: 200 });
});

function launch(file: string) {
  return electron.launch({
    args: [appDir, file],
    cwd: appDir,
    env: { ...process.env, WORKDECK_USER_DATA: userData },
  });
}

/** A minimal valid PDF with one line of Helvetica text per page. */
function makePdf(pages: string[]): Buffer {
  const objects = ['<< /Type /Catalog /Pages 2 0 R >>'];
  const kids = pages.map((_, i) => `${3 + i * 2} 0 R`).join(' ');
  objects.push(`<< /Type /Pages /Kids [${kids}] /Count ${pages.length} >>`);
  const font = 3 + pages.length * 2;
  pages.forEach((text, i) => {
    const content = `BT /F1 24 Tf 72 700 Td (${text}) Tj ET`;
    objects.push(
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 ${font} 0 R >> >> /Contents ${4 + i * 2} 0 R >>`,
    );
    objects.push(`<< /Length ${content.length} >>\nstream\n${content}\nendstream`);
  });
  objects.push('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>');
  let out = '%PDF-1.4\n';
  const offsets: number[] = [];
  objects.forEach((o, i) => {
    offsets.push(out.length);
    out += `${i + 1} 0 obj\n${o}\nendobj\n`;
  });
  const xref = out.length;
  out += `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`;
  out += offsets.map((o) => `${String(o).padStart(10, '0')} 00000 n \n`).join('');
  out += `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`;
  return Buffer.from(out, 'latin1');
}

test('a PDF opens in the viewer, pages through, finds text and saves a copy', async () => {
  const file = join(userData, 'Report.pdf');
  writeFileSync(file, makePdf(['Hello PDF world', 'Second page, world again']));
  const copy = join(userData, 'Copy.pdf');
  app = await launch(file);
  await app.evaluate(({ dialog }, filePath) => {
    dialog.showSaveDialog = (async () => ({ canceled: false, filePath })) as never;
  }, copy);
  const win = await app.firstWindow();
  await expect(win).toHaveTitle(/Report\.pdf - Workdeck PDF/);
  await expect(win.getByRole('img', { name: 'Page 1' })).toBeVisible();
  await expect(win.getByRole('img', { name: 'Page 2' })).toHaveCount(1);
  await expect(win.getByLabel('Status bar').getByText('Page 1 of 2')).toBeVisible();
  // The first page really drew something.
  await expect
    .poll(() =>
      win.evaluate(() => {
        const canvas = document.querySelector<HTMLCanvasElement>('[data-page="1"] canvas')!;
        const data = canvas.getContext('2d')!.getImageData(0, 0, canvas.width, canvas.height).data;
        for (let i = 0; i < data.length; i += 4)
          if (data[i]! < 128 && data[i + 3]! > 0) return true;
        return false;
      }),
    )
    .toBe(true);

  const find = win.getByLabel('Find in document');
  await find.fill('world');
  await find.press('Enter');
  await expect(win.getByText('1 of 2', { exact: true })).toBeVisible();
  await find.press('Enter');
  await expect(win.getByText('2 of 2', { exact: true })).toBeVisible();
  await find.fill('nowhere');
  await find.press('Enter');
  await expect(win.getByText('No results')).toBeVisible();

  await win.getByRole('button', { name: 'Previous page' }).click();
  await expect(win.getByLabel('Page number')).toHaveValue('1');
  await win.getByRole('button', { name: 'Save a Copy' }).click();
  await expect.poll(() => existsSync(copy)).toBe(true);
  expect(readFileSync(copy).subarray(0, 5).toString()).toBe('%PDF-');
});

test('a damaged PDF shows an error instead of pages', async () => {
  const file = join(userData, 'Broken.pdf');
  writeFileSync(file, '%PDF-1.4\nthis is not really a pdf');
  app = await launch(file);
  const win = await app.firstWindow();
  await expect(win.getByRole('alert')).toContainText(/could not open Broken\.pdf/);
  await expect(win.getByRole('img', { name: 'Page 1' })).toHaveCount(0);
});
