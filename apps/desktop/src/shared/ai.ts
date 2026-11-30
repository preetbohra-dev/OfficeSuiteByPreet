export type AiProvider = 'off' | 'claude' | 'ollama' | 'openai';

/** Services that speak the OpenAI chat completions API, with their usual server and model. */
export const AI_SERVICES = {
  openai: { label: 'OpenAI', url: 'https://api.openai.com/v1', model: 'gpt-5', needsKey: true },
  gemini: {
    label: 'Google Gemini',
    url: 'https://generativelanguage.googleapis.com/v1beta/openai',
    model: 'gemini-2.5-flash',
    needsKey: true,
  },
  deepseek: {
    label: 'DeepSeek',
    url: 'https://api.deepseek.com/v1',
    model: 'deepseek-chat',
    needsKey: true,
  },
  qwen: {
    label: 'Qwen (Alibaba Cloud)',
    url: 'https://dashscope-intl.aliyuncs.com/compatible-mode/v1',
    model: 'qwen-plus',
    needsKey: true,
  },
  openrouter: {
    label: 'OpenRouter',
    url: 'https://openrouter.ai/api/v1',
    model: 'openrouter/auto',
    needsKey: true,
  },
  github: {
    label: 'GitHub Models',
    url: 'https://models.github.ai/inference',
    model: 'openai/gpt-4.1',
    needsKey: true,
  },
  lmstudio: {
    label: 'LM Studio on this computer',
    url: 'http://localhost:1234/v1',
    model: '',
    needsKey: false,
  },
  custom: { label: 'Another server', url: '', model: '', needsKey: false },
} as const;
export type AiService = keyof typeof AI_SERVICES;

/** Services the user can sign in to instead of pasting a key. */
export type AiSignInService = 'openrouter' | 'github';

export interface AiSettings {
  provider: AiProvider;
  claudeModel: string;
  ollamaUrl: string;
  ollamaModel: string;
  service: AiService;
  serviceUrl: string;
  serviceModel: string;
  /** Whether an Anthropic API key is stored (the key itself never leaves the main process). */
  hasKey: boolean;
  /** Whether a key or sign-in is stored for `service`. */
  hasServiceKey: boolean;
  /** Services this build can sign in to (GitHub needs a registered app). */
  signIn: AiSignInService[];
}

type Derived = 'hasKey' | 'hasServiceKey' | 'signIn';

/**
 * A settings change; `apiKey` replaces the stored Anthropic key and `serviceKey` the key for
 * `service` ('' removes either). Changing `service` resets the server and model to its own.
 */
export type AiSettingsUpdate = Partial<Omit<AiSettings, Derived>> & {
  apiKey?: string;
  serviceKey?: string;
};

export const AI_DEFAULTS: Omit<AiSettings, Derived> = {
  provider: 'off',
  claudeModel: 'claude-opus-5-5',
  ollamaUrl: 'http://localhost:11434',
  ollamaModel: 'llama3.2',
  service: 'openai',
  serviceUrl: AI_SERVICES.openai.url,
  serviceModel: AI_SERVICES.openai.model,
};

/**
 * The client ID of Workdeck's GitHub App (device flow on, Models: read). Empty until one is
 * registered; GitHub sign-in stays hidden until then.
 */
export const GITHUB_CLIENT_ID = '';

export type AiAction =
  'improve' | 'shorter' | 'fix' | 'summarize' | 'explainFormula' | 'writeFormula' | 'custom';

export interface AiRequest {
  action: AiAction;
  /** The text (or formula) the request is about. */
  text: string;
  /** What the user typed, for custom requests and formula descriptions. */
  instruction?: string;
}

/** Longest text sent in one request; longer selections are refused rather than cut. */
export const AI_MAX_CHARS = 200_000;

const TASKS: Record<AiAction, string> = {
  improve: 'Improve the clarity and flow of the text, keeping its meaning, voice and language.',
  shorter: 'Make the text noticeably shorter, keeping every key point.',
  fix: 'Correct spelling, grammar and punctuation only. Change nothing else.',
  summarize: 'Summarize the text in a few sentences.',
  explainFormula:
    'Explain in plain language what this spreadsheet formula calculates, step by step, briefly.',
  writeFormula:
    'Write one spreadsheet formula (Excel syntax, starting with =) that does what is described. Reply with the formula only.',
  custom: 'Do what the user asks with the text.',
};

/** The system prompt and user message for an assistant request. */
export function assistantPrompt(request: AiRequest): { system: string; user: string } {
  if (request.text.length > AI_MAX_CHARS) {
    throw new Error('That is too much text for the assistant at once. Select a smaller part.');
  }
  const system =
    'You are the assistant inside Workdeck, an office suite. ' +
    `${TASKS[request.action]} ` +
    'Reply with the result only: no introduction, no quotation marks around it, no closing remarks.';
  const parts: string[] = [];
  if (request.instruction?.trim()) parts.push(`Request: ${request.instruction.trim()}`);
  if (request.text) parts.push(`<text>\n${request.text}\n</text>`);
  return { system, user: parts.join('\n\n') };
}
