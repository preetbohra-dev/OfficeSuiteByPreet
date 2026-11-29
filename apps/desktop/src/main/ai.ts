import Anthropic from '@anthropic-ai/sdk';
import { app, net, safeStorage } from 'electron';
import { readFileSync } from 'node:fs';
import { mkdir, rename, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import {
  AI_DEFAULTS,
  assistantPrompt,
  type AiRequest,
  type AiSettings,
  type AiSettingsUpdate,
} from '../shared/ai';

/*
 * The writing assistant. Off until the user picks a provider in Settings: Claude (their own
 * Anthropic API key, kept encrypted with the OS keychain) or a local Ollama server. Text goes
 * only to the chosen provider, and only when the user asks for something.
 */

const settingsFile = () => join(app.getPath('userData'), 'ai.json');
const keyFile = () => join(app.getPath('userData'), 'ai-key.bin');

let settings: AiSettings | undefined;

function load(): AiSettings {
  if (settings) return settings;
  try {
    const saved = JSON.parse(readFileSync(settingsFile(), 'utf8')) as Partial<AiSettings>;
    settings = { ...AI_DEFAULTS, ...saved, hasKey: false };
  } catch {
    settings = { ...AI_DEFAULTS, hasKey: false };
  }
  try {
    readFileSync(keyFile());
    settings.hasKey = true;
  } catch {
    settings.hasKey = false;
  }
  return settings;
}

/** Settings as the renderer sees them: never the key itself. */
export function aiSettings(): AiSettings {
  return { ...load() };
}

export async function updateAiSettings(update: AiSettingsUpdate): Promise<AiSettings> {
  const current = load();
  const { apiKey, ...rest } = update;
  const next: AiSettings = { ...current, ...rest };
  if (!['off', 'claude', 'ollama'].includes(next.provider)) next.provider = 'off';
  await mkdir(app.getPath('userData'), { recursive: true });
  if (apiKey !== undefined) {
    if (apiKey.trim()) {
      if (!safeStorage.isEncryptionAvailable()) {
        throw new Error('This computer cannot store the key securely, so it was not saved.');
      }
      await writeFile(keyFile(), safeStorage.encryptString(apiKey.trim()));
      next.hasKey = true;
    } else {
      await rm(keyFile(), { force: true });
      next.hasKey = false;
    }
  }
  // The key lives in its own encrypted file; the JSON only records the choices.
  const persisted: Partial<AiSettings> = { ...next };
  delete persisted.hasKey;
  await writeFile(`${settingsFile()}.tmp`, JSON.stringify(persisted));
  await rename(`${settingsFile()}.tmp`, settingsFile());
  settings = next;
  return { ...next };
}

function apiKey(): string {
  try {
    return safeStorage.decryptString(readFileSync(keyFile()));
  } catch (e) {
    throw new Error('Add your Anthropic API key in Settings to use Claude.', { cause: e });
  }
}

async function askClaude(s: AiSettings, system: string, user: string): Promise<string> {
  const client = new Anthropic({
    apiKey: apiKey(),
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

/** Runs one assistant request with the chosen provider. */
export async function askAssistant(request: AiRequest): Promise<string> {
  const s = load();
  if (s.provider === 'off') throw new Error('Turn on the assistant in Settings first.');
  const { system, user } = assistantPrompt(request);
  return s.provider === 'claude' ? askClaude(s, system, user) : askOllama(s, system, user);
}
