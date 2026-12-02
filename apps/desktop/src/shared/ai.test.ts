import { describe, expect, it } from 'vitest';
import { AI_MAX_CHARS, assistantPrompt } from './ai';

const ask = (content: string) => [{ role: 'user' as const, content }];

describe('assistantPrompt', () => {
  it('puts the document in the system prompt and passes the chat through', () => {
    const messages = [
      { role: 'user' as const, content: 'Hi' },
      { role: 'assistant' as const, content: 'Hello' },
      { role: 'user' as const, content: 'Shorter please' },
    ];
    const prompt = assistantPrompt({ app: 'writer', context: 'My essay', messages });
    expect(prompt.system).toContain('<document>\nMy essay\n</document>');
    expect(prompt.system).toContain('ask one short question instead of guessing');
    expect(prompt.system).toContain('```text');
    expect(prompt.messages).toBe(messages);
  });

  it('tells Sheets how to propose changes as a macro', () => {
    const { system } = assistantPrompt({ app: 'sheets', context: '', messages: ask('Add totals') });
    expect(system).toContain('```macro');
    expect(system).toContain('sheet.set(ref, value)');
    expect(system).not.toContain('```text');
  });

  it('refuses a chat that is too long instead of cutting it', () => {
    expect(() =>
      assistantPrompt({ app: 'writer', context: 'x'.repeat(AI_MAX_CHARS), messages: ask('Hi') }),
    ).toThrow(/Start a new chat/);
  });
});
