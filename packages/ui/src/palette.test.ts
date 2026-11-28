import { describe, expect, it } from 'vitest';
import { CommandRegistry } from '@workdeck/core';
import { fuzzyScore, paletteResults } from './palette';
import { sliderToZoom, stepZoom, zoomToSlider } from './StatusBar';

function registry() {
  const r = new CommandRegistry();
  for (const [id, label] of [
    ['bold', 'Bold'],
    ['painter', 'Format Painter'],
    ['table', 'Insert Table'],
    ['save', 'Save'],
  ] as const)
    r.register({ id, label, run: () => {} });
  return r;
}

describe('fuzzyScore', () => {
  it('matches subsequences and prefers word starts', () => {
    expect(fuzzyScore('fmtp', 'Format Painter')).toBeGreaterThan(0);
    expect(fuzzyScore('xyz', 'Format Painter')).toBe(0);
    expect(fuzzyScore('fp', 'Format Painter')).toBeGreaterThan(fuzzyScore('ra', 'Format Painter'));
  });
});

describe('paletteResults', () => {
  it('adds fuzzy matches after the registry search', () => {
    const ids = paletteResults(registry(), 'fmtp', []).map((c) => c.id);
    expect(ids).toEqual(['painter']);
  });

  it('lists recent commands first', () => {
    expect(paletteResults(registry(), '', ['save', 'table']).map((c) => c.id)).toEqual([
      'save',
      'table',
      'bold',
      'painter',
    ]);
  });
});

describe('zoom slider mapping', () => {
  it('splits 10–100% and 100–500% around the centre', () => {
    expect(zoomToSlider(10)).toBe(0);
    expect(zoomToSlider(100)).toBe(50);
    expect(zoomToSlider(500)).toBe(100);
    expect(sliderToZoom(50)).toBe(100);
    expect(sliderToZoom(75)).toBe(300);
    expect(sliderToZoom(zoomToSlider(37))).toBe(37);
    expect(zoomToSlider(9999)).toBe(100);
  });

  it('steps by 10% and clamps', () => {
    expect(stepZoom(100, 1)).toBe(110);
    expect(stepZoom(105, -1)).toBe(100);
    expect(stepZoom(10, -1)).toBe(10);
    expect(stepZoom(500, 1)).toBe(500);
  });
});
