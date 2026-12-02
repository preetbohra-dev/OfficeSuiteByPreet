import { _electron as electron, expect, test, type ElectronApplication } from '@playwright/test';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { createServer, type IncomingHttpHeaders } from 'node:http';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const appDir = join(import.meta.dirname, '..');
let userData: string;
let app: ElectronApplication | undefined;

test.beforeEach(() => {
  userData = mkdtempSync(join(tmpdir(), 'workdeck-ai-'));
});

test.afterEach(async () => {
  await app?.evaluate(({ dialog }) => {
    dialog.showMessageBoxSync = (() => 0) as never;
  });
  await app?.close();
  app = undefined;
  rmSync(userData, { recursive: true, force: true, maxRetries: 5, retryDelay: 200 });
});

/** The bits of the preload bridge these tests call. */
interface Workdeck {
  workdeck: {
    aiSettings(): Promise<Record<string, unknown>>;
    askAssistant(request: {
      app: string;
      context: string;
      messages: { role: string; content: string }[];
    }): Promise<string>;
  };
}

interface Seen {
  path: string;
  headers: IncomingHttpHeaders;
  body: Record<string, unknown>;
}

/** The API key a request carries (the SDK sends it as a Bearer token). */
const keyOf = (headers: IncomingHttpHeaders) =>
  (headers['x-api-key'] as string | undefined) ?? headers.authorization?.replace(/^Bearer /, '');

/** A stand-in for both Ollama (/api/chat) and the Anthropic Messages API (/v1/messages). */
async function fakeAi() {
  const seen: Seen[] = [];
  const server = createServer((req, res) => {
    let raw = '';
    req.on('data', (c) => (raw += c));
    req.on('end', () => {
      const body = JSON.parse(raw || '{}') as Record<string, unknown>;
      seen.push({ path: req.url ?? '', headers: req.headers, body });
      res.setHeader('Content-Type', 'application/json');
      if (req.url === '/api/chat') {
        res.end(
          JSON.stringify({ message: { role: 'assistant', content: 'Hello world (ollama)' } }),
        );
      } else if (req.url === '/v1/chat/completions') {
        const ok = ['sk-or-signed-in', 'gho_signed-in'].includes(keyOf(req.headers) ?? '');
        res.statusCode = ok ? 200 : 401;
        res.end(
          JSON.stringify(
            ok ? { choices: [{ message: { content: `Hello from ${String(body.model)}` } }] } : {},
          ),
        );
      } else if (req.url === '/api/v1/auth/keys') {
        // OpenRouter swaps the browser's code (plus the app's PKCE verifier) for a key.
        const ok = body.code === 'browser-code' && typeof body.code_verifier === 'string';
        res.statusCode = ok ? 200 : 400;
        res.end(JSON.stringify(ok ? { key: 'sk-or-signed-in' } : {}));
      } else if (req.url === '/login/device/code') {
        res.end(JSON.stringify({ device_code: 'dev-1', user_code: 'WDCK-1234', interval: 0.01 }));
      } else if (req.url === '/login/oauth/access_token') {
        // Pending once, as while the user is still typing the code.
        const polls = seen.filter((s) => s.path === req.url).length;
        res.end(
          JSON.stringify(
            polls < 2 ? { error: 'authorization_pending' } : { access_token: 'gho_signed-in' },
          ),
        );
      } else if (keyOf(req.headers) === 'sk-ant-api03-bad') {
        res.statusCode = 401;
        res.end(
          JSON.stringify({
            type: 'error',
            error: { type: 'authentication_error', message: 'invalid x-api-key' },
          }),
        );
      } else {
        res.end(
          JSON.stringify({
            id: 'msg_1',
            type: 'message',
            role: 'assistant',
            model: body.model,
            content: [{ type: 'text', text: 'Here it is:\n```text\nA polished sentence.\n```' }],
            stop_reason: 'end_turn',
            usage: { input_tokens: 10, output_tokens: 5 },
          }),
        );
      }
    });
  });
  await new Promise<void>((done) => server.listen(0, '127.0.0.1', done));
  const { port } = server.address() as { port: number };
  return { url: `http://127.0.0.1:${port}`, seen, close: () => server.close() };
}

test('the assistant runs on Ollama or Claude, keeps the key private and edits Writer text', async () => {
  const ai = await fakeAi();
  try {
    app = await electron.launch({
      args: [appDir],
      cwd: appDir,
      env: { ...process.env, WORKDECK_USER_DATA: userData, WORKDECK_ANTHROPIC_URL: ai.url },
    });
    const home = await app.firstWindow();
    await home.getByRole('button', { name: 'Settings' }).click();

    // Ollama on "this computer" (the fake server).
    await home.getByRole('radio', { name: /Ollama/ }).click();
    await expect(home.getByRole('radio', { name: /Ollama/ })).toBeChecked();
    const server = home.getByLabel('Server', { exact: true });
    await server.fill(ai.url);
    await server.blur();
    await home.getByRole('button', { name: 'Test the assistant' }).click();
    await expect(home.getByRole('status')).toContainText('Hello world (ollama)');
    expect(ai.seen.at(-1)).toMatchObject({
      path: '/api/chat',
      body: { model: 'llama3.2', stream: false },
    });

    // Claude with a key: a rejected key gives a clear message.
    await home.getByRole('radio', { name: /Claude/ }).click();
    await expect(home.getByRole('radio', { name: /Claude/ })).toBeChecked();
    await home.getByLabel('API key', { exact: true }).fill('sk-ant-api03-bad');
    await home.getByRole('button', { name: 'Save key' }).click();
    await expect(home.getByRole('status')).toContainText('Key saved');
    await home.getByRole('button', { name: 'Test the assistant' }).click();
    await expect(home.getByRole('status')).toContainText('did not accept the API key');

    await home.getByLabel('API key', { exact: true }).fill('sk-ant-api03-good');
    await home.getByRole('button', { name: 'Save key' }).click();
    await home.getByRole('button', { name: 'Test the assistant' }).click();
    await expect(home.getByRole('status')).toContainText('A polished sentence.');
    const request = ai.seen.at(-1)!;
    expect(request.path).toBe('/v1/messages');
    expect(keyOf(request.headers)).toBe('sk-ant-api03-good');
    expect(String(request.headers['anthropic-beta'])).toContain('server-side-fallback-2026-07-01');
    expect(request.body).toMatchObject({ model: 'claude-opus-5-5', fallbacks: 'default' });

    // The key is stored encrypted, never in the settings file, and never shown to pages.
    expect(readFileSync(join(userData, 'ai.json'), 'utf8')).not.toContain('sk-ant');
    expect(readFileSync(join(userData, 'ai-key.bin')).toString('latin1')).not.toContain(
      'sk-ant-api03-good',
    );
    const visible = await home.evaluate(() =>
      (window as unknown as Workdeck).workdeck.aiSettings(),
    );
    expect(JSON.stringify(visible)).not.toContain('sk-ant');
    expect(visible).toMatchObject({ provider: 'claude', hasKey: true });

    // In Writer: select the text, ask for a rewrite, and replace the selection.
    await home.getByRole('button', { name: 'Home', exact: true }).click();
    const [doc] = await Promise.all([
      app.waitForEvent('window'),
      home.getByRole('button', { name: /Blank document/ }).click(),
    ]);
    const page = doc.locator('[contenteditable="true"]').first();
    await expect(page).toBeVisible();
    const box = (await page.boundingBox())!;
    await doc.mouse.click(box.x + 120, box.y + 120);
    await doc.keyboard.type('this sentence are bad');
    await doc.keyboard.press('ControlOrMeta+A');
    // The floating button opens the pane in one click, and steps aside while it is open.
    const fab = doc.getByRole('button', { name: 'Ask the assistant' });
    await fab.click();
    await expect(fab).toBeHidden();
    await doc.getByRole('button', { name: 'Improve the writing of the selection' }).click();
    const result = doc.getByRole('region', { name: 'Assistant reply' });
    await expect(result).toContainText('A polished sentence.');
    expect(String(ai.seen.at(-1)!.body.system)).toContain('this sentence are bad');
    await result.getByRole('button', { name: 'Replace selection' }).click();
    await expect(page).toHaveText('A polished sentence.');
    await doc.getByRole('button', { name: 'Close assistant' }).click();
    await expect(fab).toBeVisible();

    // In Sheets: explain the formula in the active cell.
    const [book] = await Promise.all([
      app.waitForEvent('window'),
      home.getByRole('button', { name: /Blank workbook/ }).click(),
    ]);
    // A new window may not have focus yet; the Name Box puts it on A1.
    const nameBox = book.getByRole('combobox', { name: 'Name Box' });
    await nameBox.fill('A1');
    await nameBox.press('Enter');
    await expect(book.getByLabel('Cell editor')).toBeFocused();
    await book.keyboard.type('=1+2');
    await book.keyboard.press('Enter');
    await book.keyboard.press('ArrowUp');
    await book.getByRole('button', { name: 'Ask the assistant' }).click();
    // Nothing to select first: the whole workbook goes with the question.
    const message = book.getByRole('textbox', { name: 'Message the assistant' });
    await message.fill('What does A1 calculate?');
    await message.press('Enter');
    await expect(book.getByRole('region', { name: 'Assistant reply' })).toBeVisible();
    expect(String(ai.seen.at(-1)!.body.system)).toContain('=1+2 → 3');
    expect(ai.seen.at(-1)!.body.messages).toEqual([
      { role: 'user', content: 'What does A1 calculate?' },
    ]);
  } finally {
    ai.close();
  }
});

test('signing in to OpenRouter or GitHub sets up the assistant without pasting a key', async () => {
  const ai = await fakeAi();
  try {
    app = await electron.launch({
      args: [appDir],
      cwd: appDir,
      env: {
        ...process.env,
        WORKDECK_USER_DATA: userData,
        WORKDECK_OPENROUTER_URL: ai.url,
        WORKDECK_GITHUB_URL: ai.url,
        WORKDECK_GITHUB_CLIENT_ID: 'Iv1.test',
      },
    });
    // Stands in for the user's browser: approve OpenRouter by visiting the callback with a code.
    await app.evaluate(({ shell }) => {
      const opened: string[] = [];
      (globalThis as unknown as { opened: string[] }).opened = opened;
      shell.openExternal = async (url: string) => {
        opened.push(url);
        const callback = new URL(url).searchParams.get('callback_url');
        if (callback) await fetch(`${callback}?code=browser-code`);
      };
    });
    const home = await app.firstWindow();
    await home.getByRole('button', { name: 'Settings' }).click();
    await home.getByRole('radio', { name: /Another AI service/ }).click();
    const service = home.getByRole('combobox', { name: /^Service/ });
    const status = home.getByRole('status');

    await service.selectOption('openrouter');
    await home.getByRole('button', { name: 'Sign in with OpenRouter' }).click();
    await expect(status).toHaveText('Signed in to OpenRouter.');
    await expect(home.getByRole('button', { name: 'Sign in again with OpenRouter' })).toBeVisible();
    const auth = new URL(
      (await app.evaluate(() => (globalThis as unknown as { opened: string[] }).opened[0]))!,
    );
    expect(auth.pathname).toBe('/auth');
    expect(auth.searchParams.get('code_challenge_method')).toBe('S256');

    // The server and model are the service's own until changed; point the server at the fake.
    await expect(home.getByLabel('Model', { exact: true })).toHaveValue('openrouter/auto');
    const server = home.getByLabel('Server', { exact: true });
    await server.fill(`${ai.url}/v1`);
    await server.blur();
    await home.getByRole('button', { name: 'Test the assistant' }).click();
    await expect(status).toContainText('Hello from openrouter/auto');

    // GitHub: the code to type is shown and copied, then the app polls until approved.
    await service.selectOption('github');
    await expect(home.getByRole('button', { name: 'Sign in with GitHub Models' })).toBeVisible();
    await home.getByRole('button', { name: 'Sign in with GitHub Models' }).click();
    await expect(status).toHaveText('Signed in to GitHub Models.');
    expect(await app.evaluate(({ clipboard }) => clipboard.readText())).toBe('WDCK-1234');
    await server.fill(`${ai.url}/v1`);
    await server.blur();
    await home.getByRole('button', { name: 'Test the assistant' }).click();
    await expect(status).toContainText('Hello from openai/gpt-4.1');
    expect(keyOf(ai.seen.at(-1)!.headers)).toBe('gho_signed-in');

    // Tokens are stored encrypted and never reach the page.
    for (const file of ['ai-key-openrouter.bin', 'ai-key-github.bin', 'ai.json']) {
      const text = readFileSync(join(userData, file)).toString('latin1');
      expect(text).not.toContain('sk-or-signed-in');
      expect(text).not.toContain('gho_signed-in');
    }
    const visible = await home.evaluate(() =>
      (window as unknown as Workdeck).workdeck.aiSettings(),
    );
    expect(JSON.stringify(visible)).not.toMatch(/sk-or-|gho_/);
    expect(visible).toMatchObject({ provider: 'openai', service: 'github', hasServiceKey: true });
  } finally {
    ai.close();
  }
});

test('with the assistant off, asking explains how to turn it on', async () => {
  app = await electron.launch({
    args: [appDir],
    cwd: appDir,
    env: { ...process.env, WORKDECK_USER_DATA: userData },
  });
  const home = await app.firstWindow();
  const error = await home.evaluate(() =>
    (window as unknown as Workdeck).workdeck
      .askAssistant({ app: 'writer', context: '', messages: [{ role: 'user', content: 'x' }] })
      .then(
        () => 'no error',
        (e: Error) => e.message,
      ),
  );
  expect(error).toContain('Turn on the assistant in Settings');
});
