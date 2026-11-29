import { describe, expect, it } from 'vitest';
import { noteSummary } from './notes';

describe('noteSummary', () => {
  it('titles a note by its first line, without heading marks', () => {
    expect(noteSummary('# Groceries\n\n- milk\n- eggs')).toEqual({
      title: 'Groceries',
      preview: 'milk',
    });
    expect(noteSummary('  Plain title  \nsecond')).toEqual({
      title: 'Plain title',
      preview: 'second',
    });
  });

  it('calls an empty note "New note"', () => {
    expect(noteSummary('')).toEqual({ title: 'New note', preview: '' });
    expect(noteSummary('###\n')).toEqual({ title: 'New note', preview: '' });
  });
});
