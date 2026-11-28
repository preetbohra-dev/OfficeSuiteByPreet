import { Emitter } from './emitter';

export interface UndoStep {
  label: string;
  undo(): void;
  redo(): void;
  /**
   * Optionally absorb the next step into this one (e.g. consecutive typing).
   * Return true when merged; the next step is then dropped.
   */
  merge?(next: UndoStep): boolean;
}

/** Linear undo/redo history with grouping and a size limit. */
export class UndoManager {
  private done: UndoStep[] = [];
  private undone: UndoStep[] = [];
  private group: UndoStep[] | null = null;
  private groupLabel = '';
  private groupDepth = 0;
  readonly changed = new Emitter<void>();

  constructor(private readonly limit = 500) {}

  /** Records a step that has already been applied. Clears the redo stack. */
  push(step: UndoStep): void {
    if (this.group) {
      this.group.push(step);
      return;
    }
    const last = this.done.at(-1);
    if (!last?.merge?.(step)) {
      this.done.push(step);
      if (this.done.length > this.limit) this.done.shift();
    }
    this.undone = [];
    this.changed.emit();
  }

  /** Runs `fn`, recording every step it pushes as one undoable step. Nests safely. */
  transact(label: string, fn: () => void): void {
    if (this.groupDepth++ === 0) {
      this.group = [];
      this.groupLabel = label;
    }
    try {
      fn();
    } finally {
      if (--this.groupDepth === 0) {
        const steps = this.group ?? [];
        this.group = null;
        if (steps.length) this.push(composite(this.groupLabel, steps));
      }
    }
  }

  get canUndo(): boolean {
    return this.done.length > 0;
  }

  get canRedo(): boolean {
    return this.undone.length > 0;
  }

  get undoLabel(): string | undefined {
    return this.done.at(-1)?.label;
  }

  get redoLabel(): string | undefined {
    return this.undone.at(-1)?.label;
  }

  undo(): boolean {
    const step = this.done.pop();
    if (!step) return false;
    step.undo();
    this.undone.push(step);
    this.changed.emit();
    return true;
  }

  redo(): boolean {
    const step = this.undone.pop();
    if (!step) return false;
    step.redo();
    this.done.push(step);
    this.changed.emit();
    return true;
  }

  clear(): void {
    this.done = [];
    this.undone = [];
    this.changed.emit();
  }
}

function composite(label: string, steps: UndoStep[]): UndoStep {
  return {
    label,
    undo: () => {
      for (let i = steps.length - 1; i >= 0; i--) steps[i]!.undo();
    },
    redo: () => {
      for (const step of steps) step.redo();
    },
  };
}
