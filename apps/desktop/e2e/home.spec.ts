import { _electron as electron, expect, test, type ElectronApplication } from '@playwright/test';
import {
  existsSync,
  mkdirSync,
  mkdtempSync,
  readdirSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from 'node:fs';
import { execSync } from 'node:child_process';
import { createServer } from 'node:http';
import { unzipSync } from 'fflate';
import { tmpdir, userInfo } from 'node:os';
import { join } from 'node:path';

const appDir = join(import.meta.dirname, '..');
let userData: string;
let app: ElectronApplication;

test.beforeEach(async () => {
  userData = mkdtempSync(join(tmpdir(), 'workdeck-e2e-'));
});

test.afterEach(async () => {
  // Answer "Close Without Saving" for windows with unsaved changes.
  await app?.evaluate(({ dialog }) => {
    dialog.showMessageBoxSync = (() => 0) as never;
  });
  await app?.close();
  // A later skipped test must not close this app again.
  app = undefined as unknown as ElectronApplication;
  rmSync(userData, { recursive: true, force: true });
});

/** Runs the dev build, or the packaged app when WORKDECK_EXECUTABLE points at it. */
function launch(...files: string[]) {
  return launchWith({}, ...files);
}

function launchWith(env: Record<string, string>, ...files: string[]) {
  const executablePath = process.env.WORKDECK_EXECUTABLE;
  return electron.launch({
    ...(executablePath ? { executablePath, args: files } : { args: [appDir, ...files] }),
    cwd: appDir,
    env: { ...process.env, WORKDECK_USER_DATA: userData, ...env },
  });
}

/** Opens a blank document from Home and types into it. */
async function typeNewDocument(text: string) {
  const home = await app.firstWindow();
  const [doc] = await Promise.all([
    app.waitForEvent('window'),
    home.getByRole('button', { name: /Blank document/ }).click(),
  ]);
  const page = doc.locator('[contenteditable="true"]').first();
  await expect(page).toBeVisible();
  const box = (await page.boundingBox())!;
  await doc.mouse.click(box.x + 120, box.y + 120);
  await doc.keyboard.type(text);
  await expect(page).toContainText(text);
  return doc;
}

/** Kills the app like a crash would, and waits until it is gone. */
async function crash() {
  const proc = app.process();
  const exited = new Promise((done) => proc.once('exit', done));
  // Windows: take the GPU and renderer processes too, or they keep the single-instance lock.
  if (process.platform === 'win32')
    execSync(`taskkill /pid ${proc.pid} /T /F`, { stdio: 'ignore' });
  else proc.kill('SIGKILL');
  await exited;
}

/** Opens Home from the menu and returns its window (found by its URL, not by event order). */
async function openHome() {
  await app.evaluate(({ Menu }) => {
    Menu.getApplicationMenu()?.getMenuItemById('home')?.click();
  });
  let home: Awaited<ReturnType<typeof app.firstWindow>> | undefined;
  await expect
    .poll(() => {
      home = app.windows().find((w) => w.url().includes('view=home'));
      return !!home;
    })
    .toBe(true);
  return home!;
}

const snapshots = () => {
  const folder = join(userData, 'recovery');
  return existsSync(folder) ? readdirSync(folder).filter((f) => f.endsWith('.json')) : [];
};

/** Serves one JSON body as a fake GitHub "latest release" endpoint. */
async function releaseServer(body: object) {
  let hits = 0;
  const server = createServer((_req, res) => {
    hits++;
    res.writeHead(200, { 'Content-Type': 'application/json' });
    res.end(JSON.stringify(body));
  });
  await new Promise<void>((done) => server.listen(0, '127.0.0.1', done));
  const { port } = server.address() as { port: number };
  return { url: `http://127.0.0.1:${port}/latest`, hits: () => hits, close: () => server.close() };
}

test('a document typed into before a crash comes back from Home', async () => {
  const fast = { WORKDECK_AUTOSAVE_MS: '200' };
  app = await launchWith(fast);
  await typeNewDocument('Unsaved thoughts');
  await expect.poll(snapshots).toHaveLength(1);
  await crash();

  app = await launchWith(fast);
  await app.evaluate(({ dialog }) => {
    dialog.showMessageBoxSync = (() => 0) as never;
  });
  const home = await app.firstWindow();
  await expect(home.getByRole('heading', { name: 'Recovered files' })).toBeVisible();
  const [doc] = await Promise.all([
    app.waitForEvent('window'),
    home.getByRole('button', { name: 'Document1', exact: true }).click(),
  ]);
  await expect(doc.locator('[contenteditable="true"]').first()).toContainText('Unsaved thoughts');
  await expect(doc).toHaveTitle(/Document1 \(Recovered\)/);

  // Closing it on purpose (without saving) throws the copy away.
  await doc.close({ runBeforeUnload: true });
  await expect.poll(snapshots).toHaveLength(0);
  await home.reload();
  await expect(home.getByRole('heading', { name: 'Recovered files' })).toHaveCount(0);
});

test('a recovered file can be discarded, and a normal close leaves nothing to recover', async () => {
  const fast = { WORKDECK_AUTOSAVE_MS: '200' };
  app = await launchWith(fast);
  await typeNewDocument('Scratch');
  await expect.poll(snapshots).toHaveLength(1);
  await crash();

  app = await launchWith(fast);
  const home = await app.firstWindow();
  await home.getByRole('button', { name: 'Discard Document1' }).click();
  await expect(home.getByRole('heading', { name: 'Recovered files' })).toHaveCount(0);
  expect(snapshots()).toHaveLength(0);

  await app.evaluate(({ dialog }) => {
    dialog.showMessageBoxSync = (() => 0) as never;
  });
  const doc = await typeNewDocument('Gone on purpose');
  await expect.poll(snapshots).toHaveLength(1);
  await doc.close({ runBeforeUnload: true });
  await expect.poll(snapshots).toHaveLength(0);
});

test('Home says when a newer release is out, and only links to GitHub', async () => {
  const release = await releaseServer({
    tag_name: 'v99.0.0',
    html_url: 'https://evil.example/download',
  });
  try {
    app = await launchWith({ WORKDECK_UPDATE_URL: release.url });
    const home = await app.firstWindow();
    const notice = home.getByRole('status').filter({ hasText: 'Workdeck 99.0.0 is available.' });
    await expect(notice).toBeVisible();
    await expect(notice.getByRole('link', { name: 'Get the new version' })).toHaveAttribute(
      'href',
      'https://github.com/preetbohra-dev/OfficeSuiteByPreet/releases',
    );
  } finally {
    release.close();
  }
});

test('installed on Windows, Home offers to restart into the update, or links when it fails', async () => {
  test.skip(
    process.platform !== 'win32' || !process.env.WORKDECK_EXECUTABLE,
    'The in-app updater runs only in the installed Windows app',
  );
  const release = await releaseServer({ tag_name: 'v99.0.0' });
  // The feed names an installer that is not there, so the download fails.
  const feed = createServer((req, res) => {
    if (req.url !== '/latest.yml') return void res.writeHead(404).end();
    res.end(
      'version: 99.0.0\nfiles:\n  - url: Workdeck-99.0.0-Windows-Setup.exe\n    sha512: AAAA\n    size: 4\npath: Workdeck-99.0.0-Windows-Setup.exe\nsha512: AAAA\nreleaseDate: 2026-01-01T00:00:00.000Z\n',
    );
  });
  await new Promise<void>((done) => feed.listen(0, '127.0.0.1', done));
  const { port } = feed.address() as { port: number };
  try {
    app = await launchWith({
      WORKDECK_UPDATE_URL: release.url,
      WORKDECK_UPDATE_FEED: `http://127.0.0.1:${port}`,
    });
    const home = await app.firstWindow();
    const notice = home.getByRole('status').filter({ hasText: 'Workdeck 99.0.0 is available.' });
    await notice.getByRole('button', { name: 'Restart to update' }).click();
    await expect(
      notice.getByRole('link', { name: 'The update failed. Get it from GitHub' }),
    ).toBeVisible();
  } finally {
    release.close();
    feed.close();
  }
});

test('Home stays quiet when the latest release is not newer', async () => {
  const release = await releaseServer({ tag_name: 'v0.0.1' });
  try {
    app = await launchWith({ WORKDECK_UPDATE_URL: release.url });
    const home = await app.firstWindow();
    await expect.poll(release.hits).toBe(1);
    await expect(home.getByRole('heading', { level: 1 })).toBeVisible();
    await expect(home.getByText(/is available/)).toHaveCount(0);
  } finally {
    release.close();
  }
});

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

test('a new workbook opens in its own window', async () => {
  app = await launch();
  const home = await app.firstWindow();
  const [book] = await Promise.all([
    app.waitForEvent('window'),
    home.getByRole('button', { name: /Blank workbook/ }).click(),
  ]);
  await expect(book).toHaveTitle(/Workbook1/);
  for (const tab of ['Home', 'Insert', 'Formulas', 'Data', 'View']) {
    await expect(book.getByRole('tab', { name: tab, exact: true })).toBeVisible();
  }
  await book.screenshot({ path: 'test-results/sheets-window.png' });
});

test('Delete clears the cells selected with the mouse', async () => {
  app = await launch();
  const home = await app.firstWindow();
  const [book] = await Promise.all([
    app.waitForEvent('window'),
    home.getByRole('button', { name: /Blank workbook/ }).click(),
  ]);
  const grid = book.getByRole('application', { name: /grid/ });
  await expect(grid).toBeVisible();
  const box = (await grid.boundingBox())!;
  // Click a cell well inside the grid, below the headers, type two values down a column.
  const cell = { x: box.x + 200, y: box.y + 80 };
  await book.mouse.click(cell.x, cell.y);
  await book.keyboard.type('5');
  await book.keyboard.press('Enter');
  await book.keyboard.type('6');
  await book.keyboard.press('Enter');
  const bar = book.getByLabel('Formula Bar');

  // Drag-select both cells with the mouse, then press Delete.
  await book.mouse.move(cell.x, cell.y);
  await book.mouse.down();
  await book.mouse.move(cell.x, cell.y + 22, { steps: 4 });
  await book.mouse.up();
  await expect(bar).toHaveValue('5');
  await book.keyboard.press('Delete');
  await expect(bar).toHaveValue('');
  await book.mouse.click(cell.x, cell.y + 22);
  await expect(bar).toHaveValue('');
});

test('an array formula spills, is blocked by a typed value, and saves as a dynamic array', async () => {
  const target = join(userData, 'Spill.xlsx');
  app = await launch();
  await app.evaluate(({ dialog }, filePath) => {
    dialog.showSaveDialog = (async () => ({ canceled: false, filePath })) as never;
  }, target);
  const home = await app.firstWindow();
  const [book] = await Promise.all([
    app.waitForEvent('window'),
    home.getByRole('button', { name: /Blank workbook/ }).click(),
  ]);
  const nameBox = book.getByLabel('Name Box');
  const go = async (ref: string) => {
    await nameBox.fill(ref);
    await nameBox.press('Enter');
  };
  await go('A1');
  await book.keyboard.type('=SEQUENCE(3)');
  await book.keyboard.press('Enter');
  await go('A1:A3');
  await expect(book.getByText('Sum: 6')).toBeVisible();

  // A value typed into the spill area blocks it: #SPILL! plus the text, nothing to sum.
  await go('A2');
  await book.keyboard.type('x');
  await book.keyboard.press('Enter');
  await go('A1:A3');
  await expect(book.getByText('Count: 2')).toBeVisible();
  await expect(book.getByText(/Sum:/)).toHaveCount(0);

  // Clearing it lets the formula spill again.
  await go('A2');
  await book.keyboard.press('Delete');
  await go('A1:A3');
  await expect(book.getByText('Sum: 6')).toBeVisible();

  await book.keyboard.press('ControlOrMeta+S');
  await expect.poll(() => existsSync(target)).toBe(true);
  // Zip entry names are stored uncompressed, so the dynamic-array metadata part is findable.
  expect(readFileSync(target).includes('xl/metadata.xml')).toBe(true);
});

test('a workbook saved as .ods opens again with its formulas', async () => {
  const target = join(userData, 'Budget.ods');
  app = await launch();
  await app.evaluate(({ dialog }, filePath) => {
    dialog.showSaveDialog = (async () => ({ canceled: false, filePath })) as never;
  }, target);
  const home = await app.firstWindow();
  const [book] = await Promise.all([
    app.waitForEvent('window'),
    home.getByRole('button', { name: /Blank workbook/ }).click(),
  ]);
  const nameBox = book.getByLabel('Name Box');
  const go = async (ref: string) => {
    await nameBox.fill(ref);
    await nameBox.press('Enter');
  };
  await go('A1');
  await book.keyboard.type('40');
  await book.keyboard.press('Enter');
  await book.keyboard.type('=A1+2');
  await book.keyboard.press('Enter');
  await book.getByRole('button', { name: 'File', exact: true }).click();
  await book.getByRole('button', { name: 'Save As', exact: true }).click();
  await book.getByRole('button', { name: 'OpenDocument Spreadsheet (*.ods)' }).click();
  await expect.poll(() => existsSync(target)).toBe(true);
  expect(readFileSync(target).subarray(30, 84).toString()).toBe(
    'mimetypeapplication/vnd.oasis.opendocument.spreadsheet',
  );
  await app.evaluate(({ dialog }) => {
    dialog.showMessageBoxSync = (() => 0) as never;
  });
  await app.close();

  app = await launch(target);
  const reopened = await app.firstWindow();
  await expect(reopened).toHaveTitle(/Budget\.ods/);
  await reopened.getByLabel('Name Box').fill('A2');
  await reopened.getByLabel('Name Box').press('Enter');
  await expect(reopened.getByLabel('Formula Bar')).toHaveValue('=A1+2');
});

test('a presentation saved as .odp opens again with its slides', async () => {
  const target = join(userData, 'Deck.odp');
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
  await deck.keyboard.press('ControlOrMeta+M');
  await deck.keyboard.press('ControlOrMeta+M');
  await deck.getByRole('button', { name: 'File', exact: true }).click();
  await deck.getByRole('button', { name: 'Save As', exact: true }).click();
  await deck.getByRole('button', { name: /OpenDocument Presentation/ }).click();
  await expect.poll(() => existsSync(target)).toBe(true);
  expect(readFileSync(target).subarray(30, 85).toString()).toBe(
    'mimetypeapplication/vnd.oasis.opendocument.presentation',
  );
  await app.evaluate(({ dialog }) => {
    dialog.showMessageBoxSync = (() => 0) as never;
  });
  await app.close();

  app = await launch(target);
  const reopened = await app.firstWindow();
  await expect(reopened).toHaveTitle(/Deck\.odp/);
  await expect(reopened.getByRole('listbox', { name: 'Slides' }).getByRole('option')).toHaveCount(
    3,
  );
});

test('an RTF file opens in Writer with its formatting', async () => {
  const file = join(userData, 'Letter.rtf');
  writeFileSync(
    file,
    String.raw`{\rtf1\ansi{\fonttbl{\f0 Arial;}}\f0 Dear \b reader\b0 ,\par Thanks\par}`,
  );
  app = await launch(file);
  const doc = await app.firstWindow();
  await expect(doc).toHaveTitle(/Letter\.rtf/);
  const page = doc.locator('[contenteditable="true"]').first();
  await expect(page).toContainText('Dear reader,');
  await expect(page.locator('strong', { hasText: 'reader' })).toBeVisible();
});

test('Home search finds words inside recent files', async () => {
  const notes = join(userData, 'Notes.md');
  const sales = join(userData, 'Sales.csv');
  writeFileSync(notes, '# Plans\n\nShip the quarterly roadmap before the offsite.');
  writeFileSync(sales, 'Region,Total\nNorth,42\n');
  app = await launch(notes, sales);
  await expect.poll(() => app.windows().length).toBe(2);
  const [home] = await Promise.all([
    app.waitForEvent('window'),
    app.evaluate(({ Menu }) => {
      Menu.getApplicationMenu()?.getMenuItemById('home')?.click();
    }),
  ]);
  const search = home.getByLabel('Search recent files');
  await search.fill('roadmap');
  const found = home.getByRole('region', { name: 'Found inside files' });
  await expect(found.getByRole('button', { name: 'Notes.md' })).toBeVisible();
  await expect(found.locator('mark')).toHaveText('roadmap');
  await expect(found.getByText(/Ship the quarterly/)).toBeVisible();
  await expect(found.getByRole('button', { name: 'Sales.csv' })).toHaveCount(0);

  await search.fill('north');
  await expect(found.getByRole('button', { name: 'Sales.csv' })).toBeVisible();
  await search.fill('nowhere-to-be-found');
  await expect(home.getByRole('region', { name: 'Found inside files' })).toHaveCount(0);
});

test('saving over a file keeps its earlier versions, which open as copies', async () => {
  const file = join(userData, 'Plan.txt');
  writeFileSync(file, 'First draft');
  app = await launch(file);
  const doc = await app.firstWindow();
  const page = doc.locator('[contenteditable="true"]').first();
  await expect(page).toContainText('First draft');
  const box = (await page.boundingBox())!;
  await doc.mouse.click(box.x + box.width - 20, box.y + 20);
  await doc.keyboard.press('End');
  await doc.keyboard.type(' plus more');
  await doc.keyboard.press('ControlOrMeta+S');
  await expect.poll(() => readFileSync(file, 'utf8')).toContain('plus more');
  await doc.keyboard.type(' and again');
  await doc.keyboard.press('ControlOrMeta+S');
  await expect.poll(() => readFileSync(file, 'utf8')).toContain('and again');

  const home = await openHome();
  await home.getByRole('row', { name: /Plan\.txt/ }).hover();
  await home.getByRole('button', { name: 'Version history' }).first().click();
  const versions = home.getByRole('list', { name: 'Versions of Plan.txt' });
  await expect(versions.getByRole('listitem')).toHaveCount(2);
  const [copy] = await Promise.all([
    app.waitForEvent('window'),
    versions.getByRole('button', { name: 'Open a copy' }).last().click(),
  ]);
  await expect(copy).toHaveTitle(/Plan \(version .*\)\.txt/);
  await expect(copy.locator('[contenteditable="true"]').first()).toHaveText('First draft');
});

test('a file never saved over has no earlier versions', async () => {
  const file = join(userData, 'Fresh.csv');
  writeFileSync(file, 'a,b\n');
  app = await launch(file);
  await app.firstWindow();
  const home = await openHome();
  await home.getByRole('row', { name: /Fresh\.csv/ }).hover();
  await home.getByRole('button', { name: 'Version history' }).click();
  await expect(home.getByText(/No earlier versions yet/)).toBeVisible();
});

test('mail merge fills a letter from a CSV and saves one page per recipient', async () => {
  const merged = join(userData, 'Letters.docx');
  app = await launch();
  await app.evaluate(({ dialog }, filePath) => {
    dialog.showSaveDialog = (async () => ({ canceled: false, filePath })) as never;
  }, merged);
  const doc = await typeNewDocument('Dear ');
  await doc.getByTestId('recipients-input').setInputFiles({
    name: 'people.csv',
    mimeType: 'text/csv',
    buffer: Buffer.from(
      'Name,City' + String.fromCharCode(10) + 'Ada,Oslo' + String.fromCharCode(10) + 'Bo,Rome',
    ),
  });
  await expect(doc.getByText('2 recipients from people.csv')).toBeVisible();
  await doc.getByRole('tab', { name: 'Mailings' }).click();
  await doc.getByRole('button', { name: 'Insert Merge Field' }).click();
  await doc.getByRole('menuitem', { name: 'Name' }).click();
  const page = doc.locator('[contenteditable="true"]').first();
  await expect(page).toContainText('Dear «Name»');

  await doc.getByRole('button', { name: 'Preview Results' }).click();
  await expect(page.locator('.wd-merge-field')).toHaveAttribute('data-value', 'Ada');
  await doc.getByRole('button', { name: /Next/ }).click();
  await expect(page.locator('.wd-merge-field')).toHaveAttribute('data-value', 'Bo');

  await doc.getByRole('button', { name: 'Finish & Merge' }).click();
  await expect.poll(() => existsSync(merged)).toBe(true);
  const xml = new TextDecoder().decode(unzipSync(readFileSync(merged))['word/document.xml']);
  expect(xml).toContain('Ada');
  expect(xml).toContain('Bo');
  expect(xml).toContain('w:type="page"');
  // The window still holds the letter, not the merged file.
  await expect(doc).toHaveTitle(/Document1/);
});

test('Notes keeps Markdown notes in a folder, searchable and deletable', async () => {
  const folder = join(userData, 'Notes');
  mkdirSync(folder);
  writeFileSync(join(folder, 'Existing.md'), '# Reading list' + String.fromCharCode(10) + 'Dune');
  app = await launchWith({ WORKDECK_NOTES_DIR: folder });
  const home = await app.firstWindow();
  const [notes] = await Promise.all([
    app.waitForEvent('window'),
    home.getByRole('button', { name: 'Notes' }).click(),
  ]);
  const list = notes.getByRole('listbox', { name: 'All notes' });
  await expect(list.getByRole('option', { name: /Reading list/ })).toBeVisible();

  await notes.getByRole('button', { name: 'New note' }).click();
  const editor = notes.getByLabel('Note', { exact: true });
  await editor.fill('Groceries' + String.fromCharCode(10) + 'milk and eggs');
  await expect(notes.getByText('Saved')).toBeVisible();
  await expect(list.getByRole('option', { name: /Groceries/ })).toBeVisible();
  await expect.poll(() => readdirSync(folder).filter((f) => f.endsWith('.md')).length).toBe(2);
  const created = readdirSync(folder).find((f) => f !== 'Existing.md' && f.endsWith('.md'))!;
  await expect.poll(() => readFileSync(join(folder, created), 'utf8')).toContain('milk and eggs');

  await notes.getByLabel('Search notes').fill('dune');
  await expect(list.getByRole('option')).toHaveCount(1);
  await notes.getByLabel('Search notes').fill('');

  await list.getByRole('option', { name: /Groceries/ }).click();
  await notes.getByRole('button', { name: 'Delete note' }).click();
  await expect(list.getByRole('option', { name: /Groceries/ })).toHaveCount(0);
  await expect.poll(() => existsSync(join(folder, created))).toBe(false);
});

test('a file passed on the command line opens and joins the recent list', async () => {
  const file = join(userData, 'Quarterly Report.csv');
  writeFileSync(file, ['Region,Total', 'North,42', ''].join('\n'));
  app = await launch(file);
  const book = await app.firstWindow();
  await expect(book).toHaveTitle(/Quarterly Report\.csv/);
  await expect(book.getByLabel('Formula Bar')).toHaveValue('Region');

  const [home] = await Promise.all([
    app.waitForEvent('window'),
    app.evaluate(({ Menu }) => {
      Menu.getApplicationMenu()?.getMenuItemById('home')?.click();
    }),
  ]);
  await expect(home.getByRole('button', { name: 'Quarterly Report.csv' })).toBeVisible();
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

test('with a second display the slide show goes there and this window presents', async () => {
  app = await launch();
  // Pretend a projector is attached next to the primary display.
  await app.evaluate(({ screen }) => {
    const main = screen.getPrimaryDisplay();
    const projector = {
      ...main,
      id: main.id + 1,
      bounds: { ...main.bounds, x: main.bounds.x + 40 },
    };
    screen.getAllDisplays = () => [main, projector];
    screen.getDisplayMatching = () => main;
  });
  const home = await app.firstWindow();
  const [deck] = await Promise.all([
    app.waitForEvent('window'),
    home.getByRole('button', { name: /Blank presentation/ }).click(),
  ]);
  await expect(deck.getByRole('tab', { name: 'Design', exact: true })).toBeVisible();
  await deck.keyboard.press('ControlOrMeta+M');
  const [audience] = await Promise.all([app.waitForEvent('window'), deck.keyboard.press('F5')]);
  await expect(audience.getByRole('img', { name: 'Slide 1' })).toBeVisible();
  const show = deck.getByRole('dialog', { name: 'Slide show' });
  await expect(show.getByLabel('Speaker notes')).toBeVisible();
  await expect(deck.getByText('Slide 1 of 2')).toBeVisible();
  await expect(deck.getByRole('button', { name: 'Audience view' })).toHaveCount(0);

  // Keys in either window move the show on.
  await deck.keyboard.press('ArrowRight');
  await expect(audience.getByRole('img', { name: 'Slide 2' })).toBeVisible();
  await audience.keyboard.press('ArrowLeft');
  await expect(deck.getByText('Slide 1 of 2')).toBeVisible();

  // Ending the show closes the audience window.
  await deck.keyboard.press('Escape');
  await expect.poll(() => audience.isClosed()).toBe(true);
  await expect(deck.getByRole('dialog', { name: 'Slide show' })).toHaveCount(0);
});

test('with one display the slide show stays in its window', async () => {
  app = await launch();
  await app.evaluate(({ screen }) => {
    const main = screen.getPrimaryDisplay();
    screen.getAllDisplays = () => [main];
    screen.getDisplayMatching = () => main;
  });
  const home = await app.firstWindow();
  const [deck] = await Promise.all([
    app.waitForEvent('window'),
    home.getByRole('button', { name: /Blank presentation/ }).click(),
  ]);
  await expect(deck.getByRole('tab', { name: 'Design', exact: true })).toBeVisible();
  await deck.keyboard.press('F5');
  await expect(
    deck.getByRole('dialog', { name: 'Slide show' }).getByRole('img', { name: 'Slide 1' }),
  ).toBeVisible();
  expect(app.windows()).toHaveLength(2);
  await deck.keyboard.press('Escape');
});

test('a document saved as .odt opens again with its text', async () => {
  const target = join(userData, 'Minutes.odt');
  app = await launch();
  await app.evaluate(({ dialog }, filePath) => {
    dialog.showSaveDialog = (async () => ({ canceled: false, filePath })) as never;
  }, target);
  const doc = await typeNewDocument('Agreed to ship on Friday.');
  await doc.getByRole('button', { name: 'File', exact: true }).click();
  await doc.getByRole('button', { name: 'Save As', exact: true }).click();
  await doc.getByRole('button', { name: 'OpenDocument Text (*.odt)' }).click();
  await expect.poll(() => existsSync(target)).toBe(true);
  // An OpenDocument zip starts with its uncompressed mimetype entry.
  expect(readFileSync(target).subarray(30, 77).toString()).toBe(
    'mimetypeapplication/vnd.oasis.opendocument.text',
  );
  await expect(doc).toHaveTitle(/Minutes\.odt/);
  // Saved, so closing must not ask about unsaved changes.
  const asked = await app.evaluate(async ({ dialog, BrowserWindow }) => {
    let count = 0;
    dialog.showMessageBoxSync = (() => {
      count++;
      return 0;
    }) as never;
    BrowserWindow.getAllWindows()
      .find((w) => w.getTitle().includes('Minutes'))
      ?.close();
    await new Promise((done) => setTimeout(done, 500));
    return count;
  });
  expect(asked).toBe(0);
  await app.close();

  app = await launch(target);
  const reopened = await app.firstWindow();
  await expect(reopened).toHaveTitle(/Minutes\.odt/);
  await expect(reopened.locator('[contenteditable="true"]').first()).toContainText(
    'Agreed to ship on Friday.',
  );
});

test('Save As adds the right extension when another one is typed', async () => {
  const typed = join(userData, 'Notes.odt');
  app = await launch();
  await app.evaluate(({ dialog }, filePath) => {
    dialog.showSaveDialog = (async () => ({ canceled: false, filePath })) as never;
  }, typed);
  const doc = await typeNewDocument('Plain docx');
  await doc.keyboard.press('ControlOrMeta+S');
  await expect.poll(() => existsSync(`${typed}.docx`)).toBe(true);
  expect(existsSync(typed)).toBe(false);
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
  await expect(page).toBeVisible();
  // A real mouse click: locator.click() would scroll the page to the top edge first.
  const box = (await page.boundingBox())!;
  await doc.mouse.click(box.x + 120, box.y + 120);
  await doc.keyboard.type('Dear reader, Workdeck Writer works.');
  await expect(page).toContainText('Dear reader');
  await doc.screenshot({ path: 'test-results/writer-window.png' });

  await doc.keyboard.press('ControlOrMeta+S');
  await expect.poll(() => existsSync(target)).toBe(true);
  expect(readFileSync(target).subarray(0, 2).toString()).toBe('PK');
  await expect(doc).toHaveTitle(/Letter/);
});

test('Increase Indent never pushes text off the page', async () => {
  app = await launch();
  const home = await app.firstWindow();
  const [doc] = await Promise.all([
    app.waitForEvent('window'),
    home.getByRole('button', { name: /Blank document/ }).click(),
  ]);
  const text = doc.locator('[contenteditable="true"]').first();
  const box = (await text.boundingBox())!;
  await doc.mouse.click(box.x + 120, box.y + 120);
  await doc.keyboard.type('Indented text stays on the page.');
  for (let i = 0; i < 20; i++) await doc.keyboard.press('ControlOrMeta+M');

  const page = (await doc.locator('.wd-writer-page').first().boundingBox())!;
  const line = (await text.locator('p').first().boundingBox())!;
  expect(line.x).toBeGreaterThan(page.x);
  expect(line.x + line.width).toBeLessThanOrEqual(page.x + page.width);
  // The visible text itself, not only its box, must end inside the page.
  const right = await text
    .locator('p')
    .first()
    .evaluate((p) => {
      const range = document.createRange();
      range.selectNodeContents(p);
      return range.getBoundingClientRect().right;
    });
  expect(right).toBeLessThanOrEqual(page.x + page.width);
});

test('Office font names resolve to bundled metric-compatible fonts', async () => {
  app = await launch();
  const home = await app.firstWindow();
  const [doc] = await Promise.all([
    app.waitForEvent('window'),
    home.getByRole('button', { name: /Blank document/ }).click(),
  ]);
  await expect(doc.locator('[contenteditable="true"]').first()).toBeVisible();
  const result = await doc.evaluate(async () => {
    const pairs = [
      ['Calibri', 'Carlito'],
      ['Arial', 'Arimo'],
      ['Times New Roman', 'Tinos'],
      ['Courier New', 'Cousine'],
    ];
    const ctx = document.createElement('canvas').getContext('2d')!;
    const width = (family: string) => {
      ctx.font = `16px "${family}"`;
      return ctx.measureText('The quick brown fox jumps over the lazy dog 0123456789').width;
    };
    const gaps: Record<string, number> = {};
    for (const [office, open] of pairs) {
      await document.fonts.load(`16px "${office}"`);
      await document.fonts.load(`16px "${open}"`);
      gaps[office!] = Math.abs(width(office!) - width(open!));
    }
    const loaded = (family: string) =>
      [...document.fonts].some(
        (f) => f.family.replace(/"/g, '') === family && f.status === 'loaded',
      );
    return {
      gaps,
      loaded: pairs.map(([office]) => loaded(office!)),
      missing: loaded('No Such Font'),
    };
  });
  // Same advance widths whether the Office font is installed or its stand-in is used.
  for (const gap of Object.values(result.gaps)) expect(gap).toBeLessThan(0.5);
  expect(result.loaded).toEqual([true, true, true, true]);
  expect(result.missing).toBe(false);
});

test('Insert Page Number shows page numbers and saves them in the footer', async () => {
  const target = join(userData, 'Numbered.docx');
  app = await launch();
  await app.evaluate(({ dialog }, filePath) => {
    dialog.showSaveDialog = (async () => ({ canceled: false, filePath })) as never;
  }, target);
  const home = await app.firstWindow();
  const [doc] = await Promise.all([
    app.waitForEvent('window'),
    home.getByRole('button', { name: /Blank document/ }).click(),
  ]);
  await doc.getByRole('tab', { name: 'Insert', exact: true }).click();
  await doc.getByRole('button', { name: /Page Number/ }).click();
  await doc
    .getByRole('dialog', { name: 'Header & Footer' })
    .getByRole('button', { name: 'OK' })
    .click();
  await expect(doc.locator('.wd-writer-hf--footer').first()).toHaveText('Page 1 of 1');
  await doc.screenshot({ path: 'test-results/writer-footer.png' });

  await doc.keyboard.press('ControlOrMeta+S');
  await expect.poll(() => existsSync(target)).toBe(true);
  const zip = readFileSync(target);
  // The footer part holds a real PAGE field.
  expect(zip.includes(Buffer.from('word/footer1.xml'))).toBe(true);
});

test('References > Table of Contents lists headings with page numbers', async () => {
  app = await launch();
  const home = await app.firstWindow();
  const [doc] = await Promise.all([
    app.waitForEvent('window'),
    home.getByRole('button', { name: /Blank document/ }).click(),
  ]);
  const text = doc.locator('[contenteditable="true"]').first();
  const box = (await text.boundingBox())!;
  await doc.mouse.click(box.x + 120, box.y + 120);
  await doc.keyboard.press('ControlOrMeta+Alt+1');
  await doc.keyboard.type('Quarterly Results');
  await doc.keyboard.press('Enter');
  await doc.keyboard.type('Revenue grew in every region.');
  await doc.keyboard.press('ControlOrMeta+Home');
  await doc.getByRole('tab', { name: 'References', exact: true }).click();
  await doc.getByRole('button', { name: /^Table of Contents/ }).click();
  const toc = doc.locator('.wd-toc');
  await expect(toc).toContainText('Quarterly Results');
  await expect(toc.locator('.wd-toc-page')).toHaveText('1');
  await doc.screenshot({ path: 'test-results/writer-toc.png' });
});

test('Review > New Comment comments on the selection under the OS user name', async () => {
  const target = join(userData, 'Commented.docx');
  app = await launch();
  await app.evaluate(({ dialog }, filePath) => {
    dialog.showSaveDialog = (async () => ({ canceled: false, filePath })) as never;
  }, target);
  const user = userInfo().username;
  const home = await app.firstWindow();
  const [doc] = await Promise.all([
    app.waitForEvent('window'),
    home.getByRole('button', { name: /Blank document/ }).click(),
  ]);
  const text = doc.locator('[contenteditable="true"]').first();
  const box = (await text.boundingBox())!;
  await doc.mouse.click(box.x + 120, box.y + 120);
  await doc.keyboard.type('Needs a second look');
  await doc.keyboard.press('Shift+Home');
  await doc.getByRole('tab', { name: 'Review', exact: true }).click();
  await doc.getByRole('button', { name: /^New Comment/ }).click();
  const comment = doc.getByRole('textbox', { name: `Comment by ${user}` });
  await expect(comment).toBeFocused();
  await doc.keyboard.type('Check the figures');
  await expect(doc.locator('.wd-comment')).toHaveText('Needs a second look');
  await doc.screenshot({ path: 'test-results/writer-comments.png' });

  await doc.keyboard.press('ControlOrMeta+S');
  await expect.poll(() => existsSync(target)).toBe(true);
  expect(readFileSync(target).includes(Buffer.from('word/comments.xml'))).toBe(true);

  // Delete it again from the ribbon with the cursor inside the commented text.
  await doc.mouse.click(box.x + 140, box.y + 120);
  await doc.getByRole('button', { name: 'Delete', exact: true }).click();
  await doc.getByRole('menuitem', { name: /^Delete$/ }).click();
  await expect(doc.locator('.wd-comment')).toHaveCount(0);
  await expect(comment).toHaveCount(0);
});

test('References > Insert Footnote numbers the note and puts its text at the page bottom', async () => {
  const target = join(userData, 'Footnoted.docx');
  app = await launch();
  await app.evaluate(({ dialog }, filePath) => {
    dialog.showSaveDialog = (async () => ({ canceled: false, filePath })) as never;
  }, target);
  const home = await app.firstWindow();
  const [doc] = await Promise.all([
    app.waitForEvent('window'),
    home.getByRole('button', { name: /Blank document/ }).click(),
  ]);
  const text = doc.locator('[contenteditable="true"]').first();
  const box = (await text.boundingBox())!;
  await doc.mouse.click(box.x + 120, box.y + 120);
  await doc.keyboard.type('Revenue doubled');
  await doc.getByRole('tab', { name: 'References', exact: true }).click();
  await doc.getByRole('button', { name: /^Insert Footnote/ }).click();
  const note = doc.getByRole('textbox', { name: 'Footnote 1' });
  await expect(note).toBeFocused();
  await doc.keyboard.type('Annual report, page 4.');
  await expect(doc.locator('.wd-footnote-ref')).toHaveCount(1);

  // The note sits in the bottom margin area of page one, below the text.
  const page = (await doc.locator('.wd-writer-page').first().boundingBox())!;
  const noteBox = (await note.boundingBox())!;
  expect(noteBox.y).toBeGreaterThan(page.y + page.height / 2);
  expect(noteBox.y + noteBox.height).toBeLessThan(page.y + page.height);
  await doc.screenshot({ path: 'test-results/writer-footnote.png' });

  // Typing continues in the text after Escape.
  await doc.keyboard.press('Escape');
  await doc.keyboard.press('End');
  await doc.keyboard.type(' this year.');
  await expect(text).toContainText('Revenue doubled this year.');

  await doc.keyboard.press('ControlOrMeta+S');
  await expect.poll(() => existsSync(target)).toBe(true);
  expect(readFileSync(target).includes(Buffer.from('word/footnotes.xml'))).toBe(true);
});

test('Review > Track Changes records typing and deleting until accepted', async () => {
  const target = join(userData, 'Tracked.docx');
  app = await launch();
  await app.evaluate(({ dialog }, filePath) => {
    dialog.showSaveDialog = (async () => ({ canceled: false, filePath })) as never;
  }, target);
  const home = await app.firstWindow();
  const [doc] = await Promise.all([
    app.waitForEvent('window'),
    home.getByRole('button', { name: /Blank document/ }).click(),
  ]);
  const text = doc.locator('[contenteditable="true"]').first();
  const box = (await text.boundingBox())!;
  await doc.mouse.click(box.x + 120, box.y + 120);
  await doc.keyboard.type('The plan is final');
  await doc.keyboard.press('ControlOrMeta+Shift+E');
  for (let i = 0; i < 5; i++) await doc.keyboard.press('Backspace');
  await doc.keyboard.type('draft');
  await doc.getByRole('tab', { name: 'Review', exact: true }).click();
  await expect(doc.getByRole('button', { name: /^Track Changes/ })).toHaveAttribute(
    'aria-pressed',
    'true',
  );
  await expect(doc.locator('.wd-del')).toHaveText('final');
  await expect(doc.locator('.wd-ins')).toHaveText('draft');
  await expect(text).toContainText('The plan is draftfinal');
  await doc.screenshot({ path: 'test-results/writer-track-changes.png' });

  await doc.keyboard.press('ControlOrMeta+S');
  await expect.poll(() => existsSync(target)).toBe(true);
  expect(readFileSync(target).includes(Buffer.from('word/settings.xml'))).toBe(true);

  await doc.getByRole('button', { name: 'Accept options' }).click();
  await doc.getByRole('menuitem', { name: /Accept All Changes/ }).click();
  await expect(doc.locator('.wd-del, .wd-ins')).toHaveCount(0);
  await expect(text).toContainText('The plan is draft');
});
