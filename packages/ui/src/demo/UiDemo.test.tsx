// @vitest-environment jsdom
import { act, cleanup, fireEvent, render, screen } from '@testing-library/react';
import { afterEach, describe, expect, it } from 'vitest';
import { UiDemo } from './UiDemo';

afterEach(cleanup);

describe('UiDemo', () => {
  it('renders the full chrome and round-trips Backstage and the palette', async () => {
    render(<UiDemo platform="windows" />);
    expect(screen.getAllByRole('tab').map((t) => t.textContent)).toEqual([
      'Home',
      'Insert',
      'Layout',
      'Review',
      'View',
    ]);
    expect(screen.getByRole('toolbar', { name: 'Quick Access Toolbar' })).toBeTruthy();

    // Bold toggles through the command registry and enables Undo.
    const undo = screen.getAllByRole('button', { name: 'Undo' })[0] as HTMLButtonElement;
    expect(undo.disabled).toBe(true);
    await act(async () => {
      fireEvent.click(screen.getByRole('button', { name: 'Bold' }));
    });
    expect(screen.getByRole('button', { name: 'Bold' }).getAttribute('aria-pressed')).toBe('true');
    expect(undo.disabled).toBe(false);

    fireEvent.click(screen.getByRole('button', { name: 'File' }));
    expect(screen.getByRole('dialog', { name: 'Workdeck Writer' })).toBeTruthy();
    fireEvent.keyDown(screen.getByRole('button', { name: 'Back to document' }), { key: 'Escape' });
    expect(screen.queryByRole('dialog')).toBeNull();

    fireEvent.click(screen.getByRole('button', { name: 'Tell me what you want to do' }));
    expect(screen.getByRole('dialog', { name: 'Command palette' })).toBeTruthy();
    // Renders the whole demo; give it room on busy CI runners.
  }, 20_000);
});
