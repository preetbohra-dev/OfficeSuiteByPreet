import { describe, expect, it } from 'vitest';
import { UndoManager, type UndoStep } from './undo';

function counterStep(state: { n: number }, by: number, label = 'add'): UndoStep {
  state.n += by;
  return {
    label,
    undo: () => (state.n -= by),
    redo: () => (state.n += by),
  };
}

describe('UndoManager', () => {
  it('undoes and redoes in order', () => {
    const state = { n: 0 };
    const undo = new UndoManager();
    undo.push(counterStep(state, 1));
    undo.push(counterStep(state, 2));
    expect(state.n).toBe(3);
    undo.undo();
    expect(state.n).toBe(1);
    undo.redo();
    expect(state.n).toBe(3);
  });

  it('clears redo on new push', () => {
    const state = { n: 0 };
    const undo = new UndoManager();
    undo.push(counterStep(state, 1));
    undo.undo();
    undo.push(counterStep(state, 5));
    expect(undo.canRedo).toBe(false);
  });

  it('groups steps in a transaction, including nested ones', () => {
    const state = { n: 0 };
    const undo = new UndoManager();
    undo.transact('paste', () => {
      undo.push(counterStep(state, 1));
      undo.transact('inner', () => undo.push(counterStep(state, 10)));
    });
    expect(undo.undoLabel).toBe('paste');
    undo.undo();
    expect(state.n).toBe(0);
    expect(undo.canUndo).toBe(false);
  });

  it('merges steps when the previous step accepts', () => {
    const undo = new UndoManager();
    let merged = 0;
    const typing: UndoStep = {
      label: 'typing',
      undo() {},
      redo() {},
      merge: () => (merged++, true),
    };
    undo.push(typing);
    undo.push({ label: 'typing', undo() {}, redo() {} });
    expect(merged).toBe(1);
    undo.undo();
    expect(undo.canUndo).toBe(false);
  });

  it('drops oldest steps beyond the limit', () => {
    const state = { n: 0 };
    const undo = new UndoManager(2);
    for (let i = 0; i < 3; i++) undo.push(counterStep(state, 1));
    expect(undo.undo() && undo.undo()).toBe(true);
    expect(undo.undo()).toBe(false);
    expect(state.n).toBe(1);
  });
});
