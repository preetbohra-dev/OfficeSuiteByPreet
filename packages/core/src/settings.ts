import { Emitter } from './emitter';

/**
 * Typed settings with defaults. Persistence is the host's job: pass stored values in,
 * and listen to `changed` to write them back.
 */
export class Settings<T extends object> {
  private values: T;
  readonly changed = new Emitter<{ key: keyof T; value: T[keyof T] }>();

  constructor(
    private readonly defaults: T,
    stored: Partial<T> = {},
  ) {
    this.values = { ...defaults };
    for (const key of Object.keys(stored) as (keyof T)[]) {
      // Ignore stale keys and wrong-typed values from older versions.
      if (key in defaults && typeof stored[key] === typeof defaults[key]) {
        this.values[key] = stored[key] as T[keyof T];
      }
    }
  }

  get<K extends keyof T>(key: K): T[K] {
    return this.values[key];
  }

  set<K extends keyof T>(key: K, value: T[K]): void {
    if (Object.is(this.values[key], value)) return;
    this.values[key] = value;
    this.changed.emit({ key, value });
  }

  reset<K extends keyof T>(key: K): void {
    this.set(key, this.defaults[key]);
  }

  toJSON(): T {
    return { ...this.values };
  }
}
