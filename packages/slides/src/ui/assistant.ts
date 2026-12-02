import { plainText, textBodies } from '../model/ops';
import type { Presentation } from '../model/types';

/**
 * The presentation for the assistant: each slide's text and notes, marking the current
 * slide and the selected shapes.
 */
export function deckContext(deck: Presentation, currentId: string, selected: string[]): string {
  return deck.slides
    .map((slide, i) => {
      const head = `Slide ${i + 1}${slide.id === currentId ? ' (current)' : ''}:`;
      const shapes = slide.shapes.flatMap((shape) => {
        const text = textBodies(shape).map(plainText).join('\n').trim();
        if (!text) return [];
        return [`${selected.includes(shape.id) ? '[selected] ' : ''}${text}`];
      });
      const notes = slide.notes.trim() ? [`Notes: ${slide.notes.trim()}`] : [];
      return [head, ...shapes, ...notes].join('\n');
    })
    .join('\n\n');
}
