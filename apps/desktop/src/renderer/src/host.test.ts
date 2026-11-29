import { afterEach, describe, expect, it, vi } from 'vitest';
import { createHost, keyForMenuCommand } from './host';

function fakeApi(dialogResult?: string) {
  return {
    platform: 'windows' as const,
    userName: 'ada',
    showSaveDialog: vi.fn(async () => dialogResult),
    writeFile: vi.fn(async () => {}),
    setTitle: vi.fn(),
    setDirty: vi.fn(),
  };
}

const bytes = new Uint8Array([1, 2, 3]);

describe('createHost', () => {
  it('saves an open file in place when the format matches', async () => {
    const api = fakeApi();
    const host = createHost(api, 'writer', 'C:\\Docs\\Report.docx', () => {});
    expect(await host.save(bytes, 'docx', { saveAs: false })).toBe('Report.docx');
    expect(api.showSaveDialog).not.toHaveBeenCalled();
    expect(api.writeFile).toHaveBeenCalledWith('C:\\Docs\\Report.docx', bytes);
    expect(api.setDirty).toHaveBeenCalledWith(false);
  });

  it('asks for a path for new files, Save As and format changes', async () => {
    const api = fakeApi('C:\\Docs\\Notes.docx');
    const host = createHost(api, 'writer', 'C:\\Docs\\Notes.md', () => {});
    await host.save(bytes, 'docx', { saveAs: false });
    expect(api.showSaveDialog).toHaveBeenLastCalledWith('writer', 'Notes.docx');

    const fresh = createHost(fakeApi('C:\\x.xlsx'), 'sheets', undefined, () => {});
    await fresh.save(bytes, 'xlsx', { saveAs: false });

    // After the first save, later saves go straight to the chosen file.
    await host.save(bytes, 'docx', { saveAs: false });
    expect(api.showSaveDialog).toHaveBeenCalledTimes(1);
    await host.save(bytes, 'docx', { saveAs: true });
    expect(api.showSaveDialog).toHaveBeenCalledTimes(2);
  });

  it('suggests an untitled name and returns undefined when cancelled', async () => {
    const api = fakeApi(undefined);
    const host = createHost(api, 'slides', undefined, () => {});
    expect(await host.save(bytes, 'pptx', { saveAs: false })).toBeUndefined();
    expect(api.showSaveDialog).toHaveBeenCalledWith('slides', 'Presentation1.pptx');
    expect(api.writeFile).not.toHaveBeenCalled();
  });
});

describe('keyForMenuCommand', () => {
  it('maps menu commands to the platform key', () => {
    expect(keyForMenuCommand('file.save', 'mac')).toMatchObject({ key: 's', metaKey: true });
    expect(keyForMenuCommand('file.save', 'windows')).toMatchObject({ key: 's', ctrlKey: true });
    expect(keyForMenuCommand('file.saveAs', 'windows')).toMatchObject({ key: 'F12' });
    expect(keyForMenuCommand('unknown', 'windows')).toBeUndefined();
  });
});

describe('autosave', () => {
  afterEach(() => vi.useRealTimers());

  it('snapshots on a timer only while there are unsaved changes', async () => {
    vi.useFakeTimers();
    const api = { ...fakeApi('C:/Docs/New.docx'), autosave: vi.fn(), autosaveInterval: 1000 };
    const host = createHost(api, 'writer', undefined, () => {});
    host.registerSnapshot!(() => bytes);
    vi.advanceTimersByTime(3000);
    expect(api.autosave).not.toHaveBeenCalled();
    host.setDirty(true);
    vi.advanceTimersByTime(2500);
    expect(api.autosave).toHaveBeenCalledTimes(2);
    expect(api.autosave).toHaveBeenCalledWith(bytes);
    host.setDirty(false);
    vi.advanceTimersByTime(5000);
    expect(api.autosave).toHaveBeenCalledTimes(2);
  });

  it('keeps a recovered document unsaved until it is saved under a name', async () => {
    vi.useFakeTimers();
    const api = {
      ...fakeApi('C:/Docs/Plan (Recovered).docx'),
      autosave: vi.fn(),
      autosaveInterval: 1000,
    };
    const host = createHost(api, 'writer', undefined, () => {}, 'Plan (Recovered).docx');
    host.registerSnapshot!(() => {
      throw new Error('not ready');
    });
    host.setDirty(false);
    expect(api.setDirty).toHaveBeenLastCalledWith(true);
    vi.advanceTimersByTime(1500);
    expect(api.autosave).not.toHaveBeenCalled();
    await host.save(bytes, 'docx', { saveAs: false });
    expect(api.showSaveDialog).toHaveBeenCalledWith('writer', 'Plan (Recovered).docx');
    host.setDirty(false);
    expect(api.setDirty).toHaveBeenLastCalledWith(false);
  });
});
