import {
  CachingMeasurer,
  cssFont,
  MonospaceMeasurer,
  type FontSpec,
  type TextMeasurer,
  type TextMetrics,
} from '@workdeck/writer-layout';
import { LINE_HEIGHT_FACTOR } from '../styles';

/**
 * Measures with the browser's own text shaping (`CanvasRenderingContext2D.measureText`), the
 * same engine that draws the editing surface, so line breaks agree with what the user sees.
 *
 * The line box is reported as `LINE_HEIGHT_FACTOR × size` (the CSS line-height the editor
 * uses) rather than the font's real ascent + descent, so engine line heights match the DOM.
 */
export class CanvasMeasurer implements TextMeasurer {
  private font = '';

  constructor(private readonly ctx: CanvasRenderingContext2D) {}

  measure(text: string, font: FontSpec): TextMetrics {
    const css = cssFont(font);
    if (css !== this.font) {
      this.ctx.font = css;
      this.font = css;
    }
    // Canvas widths are CSS px; the engine works in points.
    const width = this.ctx.measureText(text).width * 0.75;
    const line = font.size * LINE_HEIGHT_FACTOR;
    return { width, ascent: line * 0.78, descent: line * 0.22 };
  }
}

/** Fallback without canvas (tests, jsdom): proportional average widths. */
class EstimateMeasurer extends MonospaceMeasurer {
  constructor() {
    super(0.5, LINE_HEIGHT_FACTOR * 0.78, LINE_HEIGHT_FACTOR * 0.22);
  }
}

export function createMeasurer(): TextMeasurer {
  let ctx: CanvasRenderingContext2D | null = null;
  try {
    // jsdom has no canvas; it would log "not implemented" on getContext.
    const jsdom = typeof navigator !== 'undefined' && /jsdom/i.test(navigator.userAgent);
    if (typeof document !== 'undefined' && !jsdom) {
      ctx = document.createElement('canvas').getContext('2d');
    }
  } catch {
    ctx = null;
  }
  return new CachingMeasurer(ctx ? new CanvasMeasurer(ctx) : new EstimateMeasurer());
}
