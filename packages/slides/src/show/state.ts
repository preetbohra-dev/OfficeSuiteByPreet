import type { Animation, Presentation, Slide } from '../model/types';

export interface TimedAnimation {
  animation: Animation;
  /** Milliseconds after the step starts. */
  delay: number;
}

/**
 * Build steps of a slide. Step 0 plays automatically when the slide appears (animations
 * set to With/After Previous before the first On Click one); each later step is one click.
 */
export function buildSteps(slide: Slide): TimedAnimation[][] {
  const steps: TimedAnimation[][] = [[]];
  let prevStart = 0;
  let prevEnd = 0;
  for (const animation of slide.animations) {
    if (animation.trigger === 'onClick') {
      steps.push([]);
      prevStart = 0;
      prevEnd = 0;
    }
    const delay =
      animation.trigger === 'afterPrevious'
        ? prevEnd
        : animation.trigger === 'withPrevious'
          ? prevStart
          : 0;
    steps.at(-1)!.push({ animation, delay });
    prevStart = delay;
    prevEnd = Math.max(prevEnd, delay + (animation.effect === 'appear' ? 0 : animation.duration));
  }
  return steps;
}

/** Number of clicks a slide needs before the next click advances to the next slide. */
export function clickCount(slide: Slide): number {
  return buildSteps(slide).length - 1;
}

/** Shapes hidden once steps 0..`step` have played. */
export function hiddenShapesAt(slide: Slide, step: number): Set<string> {
  const steps = buildSteps(slide);
  const state = new Map<string, boolean>();
  for (const a of slide.animations) {
    if (!state.has(a.shapeId)) state.set(a.shapeId, a.kind === 'exit');
  }
  for (let s = 0; s <= step && s < steps.length; s++) {
    for (const { animation } of steps[s]!)
      state.set(animation.shapeId, animation.kind === 'entrance');
  }
  return new Set([...state].filter(([, visible]) => !visible).map(([id]) => id));
}

export type ShowMove = 'start' | 'forward' | 'backward' | 'jump';

export interface ShowState {
  /** Index into `presentation.slides`. */
  slide: number;
  /** Build step reached on this slide (0 = initial). */
  step: number;
  /** Past the last slide: the black "end of slide show" screen. */
  ended: boolean;
  blank: 'black' | 'white' | null;
  /** Digits typed for "number + Enter" navigation. */
  typed: string;
  /** How we got here, to decide whether to play transitions and animations. */
  move: ShowMove;
}

export type ShowAction =
  | { type: 'next' }
  | { type: 'prev' }
  | { type: 'first' }
  | { type: 'last' }
  | { type: 'goto'; slide: number }
  | { type: 'digit'; digit: string }
  | { type: 'enter' }
  | { type: 'blank'; color: 'black' | 'white' };

export interface ShowInfo {
  hidden: boolean[];
  clicks: number[];
}

export function showInfo(p: Presentation): ShowInfo {
  return { hidden: p.slides.map((s) => !!s.hidden), clicks: p.slides.map(clickCount) };
}

function visible(info: ShowInfo): number[] {
  const out: number[] = [];
  info.hidden.forEach((h, i) => {
    if (!h) out.push(i);
  });
  return out;
}

export function startShow(info: ShowInfo, from = 0): ShowState {
  const order = visible(info);
  // Starting on a hidden slide (From Current) shows it anyway, as PowerPoint does.
  const slide = info.hidden.length === 0 ? 0 : Math.min(Math.max(0, from), info.hidden.length - 1);
  return {
    slide,
    step: 0,
    ended: order.length === 0,
    blank: null,
    typed: '',
    move: 'start',
  };
}

/** Pure slide show navigation. */
export function reduceShow(state: ShowState, action: ShowAction, info: ShowInfo): ShowState {
  const order = visible(info);
  const count = info.hidden.length;
  const base = { ...state, typed: '', blank: null };
  switch (action.type) {
    case 'blank':
      return { ...state, typed: '', blank: state.blank === action.color ? null : action.color };
    case 'digit':
      return { ...state, typed: (state.typed + action.digit).slice(-4) };
    case 'enter': {
      if (state.typed) {
        const n = Number(state.typed) - 1;
        if (n >= 0 && n < count) return { ...base, slide: n, step: 0, ended: false, move: 'jump' };
        return base;
      }
      return reduceShow(state, { type: 'next' }, info);
    }
    case 'goto':
      if (action.slide < 0 || action.slide >= count) return base;
      return { ...base, slide: action.slide, step: 0, ended: false, move: 'jump' };
    case 'first':
      return order.length
        ? { ...base, slide: order[0]!, step: 0, ended: false, move: 'jump' }
        : base;
    case 'last':
      return order.length
        ? {
            ...base,
            slide: order.at(-1)!,
            step: info.clicks[order.at(-1)!] ?? 0,
            ended: false,
            move: 'jump',
          }
        : base;
    case 'next': {
      if (state.blank) return { ...state, blank: null, typed: '' };
      if (state.ended) return base;
      if (state.step < (info.clicks[state.slide] ?? 0)) {
        return { ...base, step: state.step + 1, move: 'forward' };
      }
      const next = order.find((i) => i > state.slide);
      if (next === undefined) return { ...base, ended: true, move: 'forward' };
      return { ...base, slide: next, step: 0, move: 'forward' };
    }
    case 'prev': {
      if (state.blank) return { ...state, blank: null, typed: '' };
      if (state.ended) {
        const last = order.at(-1);
        return last === undefined
          ? base
          : { ...base, ended: false, slide: last, step: info.clicks[last] ?? 0, move: 'backward' };
      }
      if (state.step > 0) return { ...base, step: state.step - 1, move: 'backward' };
      const prev = [...order].reverse().find((i) => i < state.slide);
      if (prev === undefined) return base;
      return { ...base, slide: prev, step: info.clicks[prev] ?? 0, move: 'backward' };
    }
  }
}

/** Keyboard mapping for the slide show. `exit` and `presenter` are handled by the caller. */
export function keyToShowAction(
  key: string,
  shift = false,
): ShowAction | 'exit' | 'presenter' | undefined {
  switch (key) {
    case 'ArrowRight':
    case 'ArrowDown':
    case 'PageDown':
    case ' ':
    case 'n':
    case 'N':
      return shift && key === ' ' ? { type: 'prev' } : { type: 'next' };
    case 'Enter':
      return { type: 'enter' };
    case 'ArrowLeft':
    case 'ArrowUp':
    case 'PageUp':
    case 'Backspace':
    case 'p':
      return { type: 'prev' };
    case 'Home':
      return { type: 'first' };
    case 'End':
      return { type: 'last' };
    case 'b':
    case 'B':
    case '.':
      return { type: 'blank', color: 'black' };
    case 'w':
    case 'W':
    case ',':
      return { type: 'blank', color: 'white' };
    case 'Escape':
      return 'exit';
    case 'P':
      return 'presenter';
    default:
      if (/^[0-9]$/.test(key)) return { type: 'digit', digit: key };
      return undefined;
  }
}
