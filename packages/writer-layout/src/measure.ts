/** A fully resolved font. Sizes are in points. */
export interface FontSpec {
  family: string;
  size: number;
  bold: boolean;
  italic: boolean;
}

export interface TextMetrics {
  /** Advance width of the text in points. */
  width: number;
  /** Font ascent above the baseline in points (font-level, not glyph bounds). */
  ascent: number;
  /** Font descent below the baseline in points, positive. */
  descent: number;
}

/**
 * Measures text. The app supplies a canvas/HarfBuzz backed implementation;
 * tests use {@link MonospaceMeasurer}. Must be deterministic and additive
 * enough that measuring a word equals the sum of its pieces (kerning aside).
 */
export interface TextMeasurer {
  measure(text: string, font: FontSpec): TextMetrics;
}

export const DEFAULT_FONT: FontSpec = { family: 'Carlito', size: 11, bold: false, italic: false };

export function resolveFont(...layers: (Partial<FontSpec> | undefined)[]): FontSpec {
  const font: FontSpec = { ...DEFAULT_FONT };
  for (const layer of layers) if (layer) Object.assign(font, layer);
  return font;
}

/** A stable key for a font, also usable as a CSS `font` shorthand. */
export function cssFont(font: FontSpec): string {
  return `${font.italic ? 'italic ' : ''}${font.bold ? 'bold ' : ''}${font.size}pt ${font.family}`;
}

/**
 * Deterministic fake: every UTF-16 code unit is `widthRatio × size` wide,
 * ascent is 0.8 × size and descent 0.2 × size, so a single-spaced line is
 * exactly `size` tall.
 */
export class MonospaceMeasurer implements TextMeasurer {
  calls = 0;

  constructor(
    private readonly widthRatio = 0.6,
    private readonly ascentRatio = 0.8,
    private readonly descentRatio = 0.2,
  ) {}

  measure(text: string, font: FontSpec): TextMetrics {
    this.calls++;
    return {
      width: text.length * this.widthRatio * font.size,
      ascent: this.ascentRatio * font.size,
      descent: this.descentRatio * font.size,
    };
  }
}

/** Memoises an expensive measurer (canvas, HarfBuzz) per font and string. */
export class CachingMeasurer implements TextMeasurer {
  private readonly cache = new Map<string, Map<string, TextMetrics>>();

  constructor(
    private readonly inner: TextMeasurer,
    private readonly maxEntriesPerFont = 20000,
  ) {}

  measure(text: string, font: FontSpec): TextMetrics {
    const key = cssFont(font);
    let byText = this.cache.get(key);
    if (!byText) this.cache.set(key, (byText = new Map()));
    let metrics = byText.get(text);
    if (!metrics) {
      if (byText.size >= this.maxEntriesPerFont) byText.clear();
      metrics = this.inner.measure(text, font);
      byText.set(text, metrics);
    }
    return metrics;
  }
}
