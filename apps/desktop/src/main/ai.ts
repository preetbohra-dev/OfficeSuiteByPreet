import Anthropic from '@anthropic-ai/sdk';
import { app, clipboard, net, safeStorage, shell } from 'electron';
import { createHash, randomBytes } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { mkdir, rename, rm, writeFile } from 'node:fs/promises';
import { createServer } from 'node:http';
import { join } from 'node:path';
import {
  AI_DEFAULTS,
  AI_SERVICES,
  assistantPrompt,
  GITHUB_CLIENT_ID,
  type AiRequest,
  type AiService,
  type AiSettings,
  type AiSettingsUpdate,
  type AiSignInService,
} from '../shared/ai';

/*
 * The writing assistant. Off until the user picks a provider in Settings: Claude (their own
 * Anthropic API key), a local Ollama server, or a service with the OpenAI chat API (a key,
 * or signing in to OpenRouter or GitHub). Keys are kept encrypted with the OS keychain. Text
 * goes only to the chosen provider, and only when the user asks for something.
 */

const settingsFile = () => join(app.getPath('userData'), 'ai.json');
/** The Anthropic key keeps its original file; each other service has its own. */
const keyFile = (service?: AiService) =>
  join(app.getPath('userData'), service ? `ai-key-${service}.bin` : 'ai-key.bin');

let settings: AiSettings | undefined;

const exists = (file: string) => {
  try {
    readFileSync(file);
    return true;
  } catch {
    return false;
  }
};

const githubClientId = () => process.env.WORKDECK_GITHUB_CLIENT_ID || GITHUB_CLIENT_ID;

/** Recomputes what the renderer may know about stored keys. */
function derive(s: AiSettings): AiSettings {
  return {
    ...s,
    hasKey: exists(keyFile()),
    hasServiceKey: exists(keyFile(s.service)),
    signIn: githubClientId() ? ['openrouter', 'github'] : ['openrouter'],
  };
}

function load(): AiSettings {
  if (settings) return settings;
  let saved: Partial<AiSettings> = {};
  try {
    saved = JSON.parse(readFileSync(settingsFile(), 'utf8')) as Partial<AiSettings>;
  } catch {
    // First run: defaults.
  }
  settings = derive({ ...AI_DEFAULTS, ...saved, hasKey: false, hasServiceKey: false, signIn: [] });
  if (!(settings.service in AI_SERVICES)) settings.service = 'openai';
  return settings;
}

/** Settings as the renderer sees them: never the keys themselves. */
export function aiSettings(): AiSettings {
  return { ...load() };
}

async function storeKey(service: AiService | undefined, key: string): Promise<void> {
  await mkdir(app.getPath('userData'), { recursive: true });
  if (!key.trim()) return rm(keyFile(service), { force: true });
  if (!safeStorage.isEncryptionAvailable()) {
    throw new Error('This computer cannot store the key securely, so it was not saved.');
  }
  await writeFile(keyFile(service), safeStorage.encryptString(key.trim()));
}

export async function updateAiSettings(update: AiSettingsUpdate): Promise<AiSettings> {
  const current = load();
  const { apiKey, serviceKey, ...rest } = update;
  const next: AiSettings = { ...current, ...rest };
  if (!['off', 'claude', 'ollama', 'openai'].includes(next.provider)) next.provider = 'off';
  if (!(next.service in AI_SERVICES)) next.service = current.service;
  if (rest.service && rest.service !== current.service) {
    next.serviceUrl = rest.serviceUrl ?? AI_SERVICES[next.service].url;
    next.serviceModel = rest.serviceModel ?? AI_SERVICES[next.service].model;
  }
  await mkdir(app.getPath('userData'), { recursive: true });
  if (apiKey !== undefined) await storeKey(undefined, apiKey);
  if (serviceKey !== undefined) await storeKey(next.service, serviceKey);
  // Keys live in their own encrypted files; the JSON only records the choices.
  const persisted: Partial<AiSettings> = { ...next };
  delete persisted.hasKey;
  delete persisted.hasServiceKey;
  delete persisted.signIn;
  await writeFile(`${settingsFile()}.tmp`, JSON.stringify(persisted));
  await rename(`${settingsFile()}.tmp`, settingsFile());
  settings = derive(next);
  return { ...settings };
}

function readKey(service?: AiService): string | undefined {
  try {
    return safeStorage.decryptString(readFileSync(keyFile(service)));
  } catch {
    return undefined;
  }
}

async function askClaude(s: AiSettings, system: string, user: string): Promise<string> {
  const key = readKey();
  if (!key) throw new Error('Add your Anthropic API key in Settings to use Claude.');
  const client = new Anthropic({
    apiKey: key,
    // Tests point this at a local server.
    ...(process.env.WORKDECK_ANTHROPIC_URL ? { baseURL: process.env.WORKDECK_ANTHROPIC_URL } : {}),
    maxRetries: 2,
  });
  try {
    const response = await client.beta.messages.create({
      model: s.claudeModel,
      max_tokens: 16000,
      output_config: { effort: 'medium' },
      // If the model declines, the API retries on a fallback model it picks by category.
      betas: ['server-side-fallback-2026-07-01'],
      fallbacks: 'default',
      system,
      messages: [{ role: 'user', content: user }],
    });
    if (response.stop_reason === 'refusal') throw new Error('Claude declined this request.');
    const text = response.content.flatMap((b) => (b.type === 'text' ? [b.text] : [])).join('');
    if (!text.trim()) throw new Error('Claude returned no text.');
    return text.trim();
  } catch (e) {
    if (e instanceof Anthropic.AuthenticationError)
      throw new Error('Claude did not accept the API key. Check it in Settings.', { cause: e });
    if (e instanceof Anthropic.RateLimitError)
      throw new Error('Claude is busy right now (rate limited). Try again shortly.', { cause: e });
    if (e instanceof Anthropic.APIConnectionError)
      throw new Error('Could not reach Claude. Check your internet connection.', { cause: e });
    if (e instanceof Anthropic.APIError)
      throw new Error(`Claude returned an error (${e.status ?? 'unknown'}).`, { cause: e });
    throw e;
  }
}

async function askOllama(s: AiSettings, system: string, user: string): Promise<string> {
  let res: Response;
  try {
    res = await net.fetch(`${s.ollamaUrl.replace(/\/+$/, '')}/api/chat`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        model: s.ollamaModel,
        stream: false,
        messages: [
          { role: 'system', content: system },
          { role: 'user', content: user },
        ],
      }),
    });
  } catch (e) {
    throw new Error(`Could not reach Ollama at ${s.ollamaUrl}. Is it running?`, { cause: e });
  }
  if (!res.ok)
    throw new Error(
      `Ollama returned an error (${res.status}). Is the model "${s.ollamaModel}" installed?`,
    );
  const body = (await res.json()) as { message?: { content?: unknown } };
  const text = typeof body.message?.content === 'string' ? body.message.content.trim() : '';
  if (!text) throw new Error('Ollama returned no text.');
  return text;
}

/** Any server with the OpenAI chat completions API. */
async function askService(s: AiSettings, system: string, user: string): Promise<string> {
  const { label, needsKey } = AI_SERVICES[s.service];
  const name = s.service === 'custom' ? 'The server' : label;
  const key = readKey(s.service);
  if (needsKey && !key) throw new Error(`Sign in or add your ${label} key in Settings.`);
  if (!s.serviceUrl.trim() || !s.serviceModel.trim())
    throw new Error('Enter the server and model in Settings.');
  let res: Response;
  try {
    res = await net.fetch(`${s.serviceUrl.trim().replace(/\/+$/, '')}/chat/completions`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        ...(key ? { Authorization: `Bearer ${key}` } : {}),
      },
      body: JSON.stringify({
        model: s.serviceModel.trim(),
        messages: [
          { role: 'system', content: system },
          { role: 'user', content: user },
        ],
      }),
    });
  } catch (e) {
    throw new Error(`Could not reach ${name}. Check the server and your connection.`, {
      cause: e,
    });
  }
  if (res.status === 401 || res.status === 403)
    throw new Error(`${name} did not accept the key. Sign in again or check it in Settings.`);
  if (res.status === 429)
    throw new Error(`${name} is busy right now (rate limited). Try again shortly.`);
  if (!res.ok)
    throw new Error(
      `${name} returned an error (${res.status}). Is the model "${s.serviceModel}" right?`,
    );
  const body = (await res.json()) as { choices?: { message?: { content?: unknown } }[] };
  const content = body.choices?.[0]?.message?.content;
  const text = typeof content === 'string' ? content.trim() : '';
  if (!text) throw new Error(`${name} returned no text.`);
  return text;
}

/** Runs one assistant request with the chosen provider. */
export async function askAssistant(request: AiRequest): Promise<string> {
  const s = load();
  if (s.provider === 'off') throw new Error('Turn on the assistant in Settings first.');
  const { system, user } = assistantPrompt(request);
  if (s.provider === 'claude') return askClaude(s, system, user);
  if (s.provider === 'ollama') return askOllama(s, system, user);
  return askService(s, system, user);
}

// ---------- Signing in ----------

const SIGN_IN_TIMEOUT = 5 * 60_000;
let signingIn: Promise<AiSettings> | undefined;

/**
 * Starts signing in to a service in the user's browser. Resolves once the browser is open,
 * with the code to type for GitHub; `finishAiSignIn` resolves when sign-in completes.
 */
export async function startAiSignIn(service: AiSignInService): Promise<{ userCode?: string }> {
  if (service !== 'openrouter' && !(service === 'github' && githubClientId()))
    throw new Error('Signing in to that service is not available.');
  const { userCode, done } = await (service === 'github' ? gitHubSignIn() : openRouterSignIn());
  signingIn = done;
  done.catch(() => {}); // finishAiSignIn reports it
  return { userCode };
}

export function finishAiSignIn(): Promise<AiSettings> {
  if (!signingIn) return Promise.reject(new Error('No sign-in has started.'));
  return signingIn.finally(() => (signingIn = undefined));
}

async function signedIn(service: AiService, key: string): Promise<AiSettings> {
  await storeKey(service, key);
  return updateAiSettings({ provider: 'openai', service });
}

/**
 * OpenRouter's PKCE flow: the browser comes back to a one-off server on this computer with a
 * code, which only this app (holding the verifier) can exchange for a key.
 */
async function openRouterSignIn(): Promise<{ userCode?: string; done: Promise<AiSettings> }> {
  // Tests point this at a local server.
  const base = process.env.WORKDECK_OPENROUTER_URL ?? 'https://openrouter.ai';
  const verifier = randomBytes(32).toString('base64url');
  const challenge = createHash('sha256').update(verifier).digest('base64url');
  const server = createServer();
  await new Promise<void>((done) => server.listen(0, 'localhost', done));
  const { port } = server.address() as { port: number };
  const callback = `http://localhost:${port}/callback`;
  const code = new Promise<string>((resolve, reject) => {
    const timer = setTimeout(() => reject(new Error('Sign-in timed out.')), SIGN_IN_TIMEOUT);
    server.on('request', (req, res) => {
      const url = new URL(req.url ?? '/', callback);
      if (url.pathname !== '/callback') return void res.writeHead(404).end();
      const got = url.searchParams.get('code');
      res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
      res.end(
        got
          ? '<h1>You are signed in.</h1><p>You can close this tab and go back to Workdeck.</p>'
          : '<h1>Sign-in was cancelled.</h1>',
      );
      clearTimeout(timer);
      if (got) resolve(got);
      else reject(new Error('Sign-in was cancelled.'));
    });
  }).finally(() => server.close());
  const auth = new URL('/auth', base);
  auth.search = new URLSearchParams({
    callback_url: callback,
    code_challenge: challenge,
    code_challenge_method: 'S256',
  }).toString();
  await shell.openExternal(auth.toString());
  const done = code.then(async (got) => {
    const res = await net.fetch(new URL('/api/v1/auth/keys', base).toString(), {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ code: got, code_verifier: verifier, code_challenge_method: 'S256' }),
    });
    const body = (await res.json().catch(() => ({}))) as { key?: unknown };
    if (!res.ok || typeof body.key !== 'string') throw new Error('OpenRouter sign-in failed.');
    return signedIn('openrouter', body.key);
  });
  return { done };
}

/** GitHub's device flow: the user types a short code on github.com; the app polls for a token. */
async function gitHubSignIn(): Promise<{ userCode: string; done: Promise<AiSettings> }> {
  // Tests point this at a local server.
  const base = process.env.WORKDECK_GITHUB_URL ?? 'https://github.com';
  const post = async (path: string, body: Record<string, string>) => {
    const res = await net.fetch(new URL(path, base).toString(), {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Accept: 'application/json' },
      body: JSON.stringify(body),
    });
    return (await res.json().catch(() => ({}))) as Record<string, unknown>;
  };
  const client_id = githubClientId();
  const start = await post('/login/device/code', { client_id });
  const { device_code, user_code, verification_uri } = start;
  if (typeof device_code !== 'string' || typeof user_code !== 'string')
    throw new Error('GitHub sign-in is not available right now.');
  let interval = (typeof start.interval === 'number' ? start.interval : 5) * 1000;
  clipboard.writeText(user_code);
  await shell.openExternal(
    typeof verification_uri === 'string' && verification_uri.startsWith(base)
      ? verification_uri
      : `${base}/login/device`,
  );
  const done = (async () => {
    const until = Date.now() + SIGN_IN_TIMEOUT;
    while (Date.now() < until) {
      await new Promise((r) => setTimeout(r, interval));
      const got = await post('/login/oauth/access_token', {
        client_id,
        device_code,
        grant_type: 'urn:ietf:params:oauth:grant-type:device_code',
      });
      if (typeof got.access_token === 'string') return signedIn('github', got.access_token);
      if (got.error === 'slow_down') interval += 5000;
      else if (got.error !== 'authorization_pending')
        throw new Error(
          got.error === 'access_denied' ? 'Sign-in was cancelled.' : 'GitHub sign-in failed.',
        );
    }
    throw new Error('Sign-in timed out.');
  })();
  return { userCode: user_code, done };
}
