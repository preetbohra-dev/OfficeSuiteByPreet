import { Emitter } from './emitter';
import {
  matchesShortcut,
  parseShortcut,
  type KeyChord,
  type KeyEventLike,
  type Platform,
} from './shortcuts';

export interface Command<Ctx = unknown> {
  id: string;
  label: string;
  /** Extra words the command palette should match, e.g. ["bold", "strong"]. */
  keywords?: string[];
  /** Shortcut in `parseShortcut` syntax, e.g. "Mod+B". */
  shortcut?: string;
  run(ctx: Ctx): void | boolean | Promise<void | boolean>;
  isEnabled?(ctx: Ctx): boolean;
  isChecked?(ctx: Ctx): boolean;
}

interface Entry<Ctx> {
  command: Command<Ctx>;
  chord: KeyChord | undefined;
}

/**
 * Every user action (ribbon button, menu item, shortcut, palette entry) goes through
 * a registered command, so they all share enabled/checked state and one code path.
 */
export class CommandRegistry<Ctx = unknown> {
  private entries = new Map<string, Entry<Ctx>>();
  readonly changed = new Emitter<void>();

  register(command: Command<Ctx>): () => void {
    if (this.entries.has(command.id)) throw new Error(`Command "${command.id}" already registered`);
    const chord = command.shortcut ? parseShortcut(command.shortcut) : undefined;
    this.entries.set(command.id, { command, chord });
    this.changed.emit();
    return () => {
      if (this.entries.get(command.id)?.command === command) {
        this.entries.delete(command.id);
        this.changed.emit();
      }
    };
  }

  get(id: string): Command<Ctx> | undefined {
    return this.entries.get(id)?.command;
  }

  chord(id: string): KeyChord | undefined {
    return this.entries.get(id)?.chord;
  }

  list(): Command<Ctx>[] {
    return [...this.entries.values()].map((e) => e.command);
  }

  isEnabled(id: string, ctx: Ctx): boolean {
    const command = this.get(id);
    return !!command && (command.isEnabled?.(ctx) ?? true);
  }

  isChecked(id: string, ctx: Ctx): boolean {
    return this.get(id)?.isChecked?.(ctx) ?? false;
  }

  /** Runs the command if it exists and is enabled. Returns false when it did not run. */
  async execute(id: string, ctx: Ctx): Promise<boolean> {
    const command = this.get(id);
    if (!command || !(command.isEnabled?.(ctx) ?? true)) return false;
    const result = await command.run(ctx);
    return result !== false;
  }

  /** Finds the command bound to a key event, if any. */
  findByEvent(event: KeyEventLike, platform: Platform): Command<Ctx> | undefined {
    for (const { command, chord } of this.entries.values()) {
      if (chord && matchesShortcut(chord, event, platform)) return command;
    }
    return undefined;
  }

  /**
   * Command palette search. Ranks label-prefix matches first, then word-prefix,
   * then substring matches in label or keywords.
   */
  search(query: string, limit = 20): Command<Ctx>[] {
    const q = query.trim().toLowerCase();
    if (!q) return this.list().slice(0, limit);
    const scored: { command: Command<Ctx>; score: number }[] = [];
    for (const { command } of this.entries.values()) {
      const label = command.label.toLowerCase();
      let score = 0;
      if (label.startsWith(q)) score = 3;
      else if (label.split(/\s+/).some((w) => w.startsWith(q))) score = 2;
      else if (label.includes(q) || command.keywords?.some((k) => k.toLowerCase().includes(q)))
        score = 1;
      if (score) scored.push({ command, score });
    }
    scored.sort((a, b) => b.score - a.score || a.command.label.localeCompare(b.command.label));
    return scored.slice(0, limit).map((s) => s.command);
  }
}
