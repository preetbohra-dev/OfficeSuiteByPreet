import { describe, expect, it } from 'vitest';
import { AI_MAX_CHARS, assistantPrompt } from './ai';

describe('assistantPrompt', () => {
  it('states the task in the system prompt and wraps the text', () => {
    const { system, user } = assistantPrompt({ action: 'fix', text: 'helo' });
    expect(system).toContain('Correct spelling, grammar and punctuation only');
    expect(system).toContain('Reply with the result only');
    expect(user).toBe('<text>\nhelo\n</text>');
  });

  it('puts a custom request before the text', () => {
    const { user } = assistantPrompt({
      action: 'custom',
      text: 'a b',
      instruction: ' Make a list ',
    });
    expect(user).toBe('Request: Make a list\n\n<text>\na b\n</text>');
  });

  it('refuses text that is too long instead of cutting it', () => {
    expect(() =>
      assistantPrompt({ action: 'summarize', text: 'x'.repeat(AI_MAX_CHARS + 1) }),
    ).toThrow(/too much text/);
  });
});
