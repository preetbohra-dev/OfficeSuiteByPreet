export type AiProvider = 'off' | 'claude' | 'ollama';

export interface AiSettings {
  provider: AiProvider;
  claudeModel: string;
  ollamaUrl: string;
  ollamaModel: string;
  /** Whether an Anthropic API key is stored (the key itself never leaves the main process). */
  hasKey: boolean;
}

/** A settings change; `apiKey` replaces the stored key ('' removes it). */
export type AiSettingsUpdate = Partial<Omit<AiSettings, 'hasKey'>> & { apiKey?: string };

export const AI_DEFAULTS: Omit<AiSettings, 'hasKey'> = {
  provider: 'off',
  claudeModel: 'claude-opus-5-5',
  ollamaUrl: 'http://localhost:11434',
  ollamaModel: 'llama3.2',
};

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
