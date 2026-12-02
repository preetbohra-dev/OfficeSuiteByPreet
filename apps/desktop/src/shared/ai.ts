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

export interface AiMessage {
  role: 'user' | 'assistant';
  content: string;
}

/** One turn of an assistant chat about an open document. */
export interface AiRequest {
  /** The app the chat is in, e.g. 'writer', 'sheets' or 'slides'. */
  app: string;
  /** The document as the app describes it (contents, selection), read fresh for each turn. */
  context: string;
  /** The conversation so far, oldest first, ending with the user's new message. */
  messages: AiMessage[];
}

/** Longest request (document plus chat); longer ones are refused rather than cut. */
export const AI_MAX_CHARS = 200_000;

const TEXT_BLOCK =
  'When the user asks for text to put in the document (new, rewritten, corrected or summarized), ' +
  'put exactly that text in one ```text fenced block, so the app can offer to insert it; keep ' +
  'any remarks outside the block short.';

const APP_RULES: Record<string, string> = {
  writer: TEXT_BLOCK,
  slides: TEXT_BLOCK,
  sheets: [
    'Answer from the workbook below: look across all its sheets for the data the user means.',
    'To change the workbook, reply with a JavaScript macro in one ```macro fenced block; the user ' +
      'reviews it and clicks Apply. It acts on the active sheet and may only use: ' +
      'sheet.get(ref) (shown value), sheet.getFormula(ref), sheet.set(ref, value) (text starting ' +
      'with = is a formula), sheet.clear(range), sheet.format(range, style) with style keys ' +
      'bold, italic, underline, strike, font, size, color, fill, numFmt, hAlign, vAlign, wrap; ' +
      'sheet.selection, sheet.usedRange and log(...). Refs are A1 addresses like "B2" or ranges ' +
      'like "A1:C9".',
    'Prefer formulas (Excel syntax) over computed numbers, so results stay live. Before the block, ' +
      'say in one or two sentences what it will do.',
  ].join('\n'),
};

/** The system prompt (with the document) and messages for an assistant chat turn. */
export function assistantPrompt(request: AiRequest): { system: string; messages: AiMessage[] } {
  const size = request.context.length + request.messages.reduce((n, m) => n + m.content.length, 0);
  if (size > AI_MAX_CHARS) {
    throw new Error('That is too much for the assistant at once. Start a new chat.');
  }
  const system = [
    'You are the assistant inside Workdeck, an office suite, chatting with the user about the ' +
      'document they have open. Work step by step with them: answer what they ask, and keep ' +
      'replies short.',
    'Use the document below as your source. If it does not contain what the user refers to, or ' +
      'the request could mean several things, ask one short question instead of guessing.',
    APP_RULES[request.app] ?? '',
    `<document>\n${request.context}\n</document>`,
  ]
    .filter(Boolean)
    .join('\n\n');
  return { system, messages: request.messages };
}
