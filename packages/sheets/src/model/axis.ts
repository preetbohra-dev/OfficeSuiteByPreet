/**
 * Sizes along one axis (rows or columns) with sparse overrides. Offsets and hit-tests are
 * O(log n) in the number of overrides, so a million rows cost nothing until resized.
 */
export class Axis {
  private readonly sizes = new Map<number, number>();
  private readonly hidden = new Set<number>();
  private keys: number[] = [];
  /** prefix[i] = sum of (size - default) over keys[0..i]. */
  private prefix: number[] = [];
  private dirty = false;

  constructor(
    readonly count: number,
    private defaultSizeValue: number,
  ) {}

  get defaultSize(): number {
    return this.defaultSizeValue;
  }

  set defaultSize(px: number) {
    this.defaultSizeValue = px;
    this.dirty = true;
  }

  /** Displayed size (0 when hidden). */
  size(i: number): number {
    if (this.hidden.has(i)) return 0;
    return this.sizes.get(i) ?? this.defaultSizeValue;
  }

  /** Size ignoring hidden state. */
  rawSize(i: number): number {
    return this.sizes.get(i) ?? this.defaultSizeValue;
  }

  /** Explicit size, if one was set. */
  customSize(i: number): number | undefined {
    return this.sizes.get(i);
  }

  setSize(i: number, px: number | undefined): void {
    if (px === undefined) this.sizes.delete(i);
    else this.sizes.set(i, Math.max(0, px));
    this.dirty = true;
  }

  isHidden(i: number): boolean {
    return this.hidden.has(i);
  }

  setHidden(i: number, hidden: boolean): void {
    if (hidden) this.hidden.add(i);
    else this.hidden.delete(i);
    this.dirty = true;
  }

  hiddenIndices(): number[] {
    return [...this.hidden].sort((a, b) => a - b);
  }

  customSizes(): [number, number][] {
    return [...this.sizes].sort((a, b) => a[0] - b[0]);
  }

  private rebuild(): void {
    if (!this.dirty) return;
    const set = new Set<number>([...this.sizes.keys(), ...this.hidden]);
    this.keys = [...set].sort((a, b) => a - b);
    this.prefix = [];
    let acc = 0;
    for (const k of this.keys) {
      acc += this.size(k) - this.defaultSizeValue;
      this.prefix.push(acc);
    }
    this.dirty = false;
  }

  /** Number of keys strictly below i. */
  private keysBelow(i: number): number {
    let lo = 0;
    let hi = this.keys.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (this.keys[mid]! < i) lo = mid + 1;
      else hi = mid;
    }
    return lo;
  }

  /** Start position of index i. `offset(count)` is the total length. */
  offset(i: number): number {
    this.rebuild();
    const n = this.keysBelow(i);
    return i * this.defaultSizeValue + (n > 0 ? this.prefix[n - 1]! : 0);
  }

  total(): number {
    return this.offset(this.count);
  }

  /** Index whose span contains `pos` (clamped to the axis). Hidden indices are skipped. */
  indexAt(pos: number): number {
    if (pos <= 0) return this.firstVisible(0);
    let lo = 0;
    let hi = this.count - 1;
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1;
      if (this.offset(mid) <= pos) lo = mid;
      else hi = mid - 1;
    }
    return lo;
  }

  /** First non-hidden index at or after i (or i itself if everything after is hidden). */
  firstVisible(i: number): number {
    let j = i;
    while (j < this.count - 1 && this.hidden.has(j)) j++;
    return j;
  }

  /** Next visible index in a direction, or the start if none. */
  step(i: number, delta: 1 | -1): number {
    let j = i + delta;
    while (j >= 0 && j < this.count && this.hidden.has(j)) j += delta;
    if (j < 0 || j >= this.count) return i;
    return j;
  }

  /** Inserts (count > 0) or deletes indices at `at`, moving sizes after it. */
  shift(at: number, count: number): void {
    const move = (i: number): number | undefined => {
      if (i < at) return i;
      if (count > 0) return i + count < this.count ? i + count : undefined;
      if (i < at - count) return undefined;
      return i + count;
    };
    const sizes = [...this.sizes];
    const hidden = [...this.hidden];
    this.sizes.clear();
    this.hidden.clear();
    for (const [i, s] of sizes) {
      const j = move(i);
      if (j !== undefined) this.sizes.set(j, s);
    }
    for (const i of hidden) {
      const j = move(i);
      if (j !== undefined) this.hidden.add(j);
    }
    this.dirty = true;
  }

  clone(): Axis {
    const a = new Axis(this.count, this.defaultSizeValue);
    for (const [i, s] of this.sizes) a.sizes.set(i, s);
    for (const i of this.hidden) a.hidden.add(i);
    a.dirty = true;
    return a;
  }
}
