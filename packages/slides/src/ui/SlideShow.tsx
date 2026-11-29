import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import { boundsOf } from '../model/geometry';
import { getShape } from '../model/ops';
import type { MediaStore } from '../model/store';
import type { Animation, Presentation, Slide, Transition } from '../model/types';
import { SlideView } from '../render/SlideView';
import {
  buildSteps,
  hiddenShapesAt,
  keyToShowAction,
  reduceShow,
  showInfo,
  startShow,
  type ShowAction,
  type ShowState,
} from '../show/state';
import { slidesIcon } from './icons';

export interface SlideShowProps {
  deck: Presentation;
  media: MediaStore;
  from: number;
  presenter: boolean;
  onPresenterChange(presenter: boolean): void;
  onExit(): void;
  /**
   * Opens a window on a second display for the audience, or returns null when there is
   * none. With one, this window shows the presenter view.
   */
  openAudience?: () => Window | null;
}

/** Gives the audience window the app's styles and a black page. */
function prepareAudience(win: Window): void {
  const doc = win.document;
  doc.title = 'Slide Show';
  for (const node of document.head.querySelectorAll<HTMLElement>('style, link[rel="stylesheet"]')) {
    const copy = node.cloneNode(true) as HTMLElement;
    // about:blank has no base URL of its own, so stylesheet links need absolute addresses.
    if (node instanceof HTMLLinkElement) copy.setAttribute('href', node.href);
    doc.head.appendChild(copy);
  }
  doc.body.style.cssText = 'margin:0;background:#000;overflow:hidden';
}

const sizeOf = (win: Window) => ({ w: win.innerWidth, h: win.innerHeight });

function keyframes(a: Animation, slide: Slide, deck: Presentation): Keyframe[] {
  let frames: Keyframe[];
  switch (a.effect) {
    case 'appear':
      frames = [{ opacity: 0 }, { opacity: 1 }];
      break;
    case 'fade':
      frames = [{ opacity: 0 }, { opacity: 1 }];
      break;
    case 'zoom':
      frames = [
        { transform: 'scale(0.05)', opacity: 0 },
        { transform: 'scale(1)', opacity: 1 },
      ];
      break;
    case 'fly': {
      const shape = getShape(slide, a.shapeId);
      const b = shape ? boundsOf(shape) : { x: 0, y: 0, w: 0, h: 0 };
      const { width: W, height: H } = deck.size;
      const dir = a.direction ?? 'd';
      const [ox, oy] =
        dir === 'l'
          ? [-(b.x + b.w), 0]
          : dir === 'r'
            ? [W - b.x, 0]
            : dir === 'u'
              ? [0, -(b.y + b.h)]
              : [0, H - b.y];
      frames = [{ transform: `translate(${ox}px, ${oy}px)` }, { transform: 'translate(0px, 0px)' }];
      break;
    }
  }
  return a.kind === 'exit' ? [...frames].reverse() : frames;
}

function transitionFrames(t: Transition): { current: Keyframe[]; previous?: Keyframe[] } {
  const dir = t.direction;
  switch (t.type) {
    case 'fade':
      return { current: [{ opacity: 0 }, { opacity: 1 }] };
    case 'push': {
      const from =
        { u: '0, 100%', d: '0, -100%', l: '100%, 0', r: '-100%, 0' }[
          (dir as 'u' | 'd' | 'l' | 'r') ?? 'u'
        ] ?? '0, 100%';
      const to =
        { u: '0, -100%', d: '0, 100%', l: '-100%, 0', r: '100%, 0' }[
          (dir as 'u' | 'd' | 'l' | 'r') ?? 'u'
        ] ?? '0, -100%';
      return {
        current: [{ transform: `translate(${from})` }, { transform: 'translate(0, 0)' }],
        previous: [{ transform: 'translate(0, 0)' }, { transform: `translate(${to})` }],
      };
    }
    case 'wipe': {
      const start =
        {
          d: 'inset(0 0 100% 0)',
          u: 'inset(100% 0 0 0)',
          l: 'inset(0 0 0 100%)',
          r: 'inset(0 100% 0 0)',
        }[(dir as 'u' | 'd' | 'l' | 'r') ?? 'l'] ?? 'inset(0 0 0 100%)';
      return { current: [{ clipPath: start }, { clipPath: 'inset(0 0 0 0)' }] };
    }
    case 'split': {
      const [orient, inOut] = ((dir as string) ?? 'vert-out').split('-');
      const closed = orient === 'horz' ? 'inset(50% 0 50% 0)' : 'inset(0 50% 0 50%)';
      return inOut === 'in'
        ? { current: [], previous: [{ clipPath: 'inset(0 0 0 0)' }, { clipPath: closed }] }
        : { current: [{ clipPath: closed }, { clipPath: 'inset(0 0 0 0)' }] };
    }
    default:
      return { current: [] };
  }
}

function formatTime(ms: number): string {
  const s = Math.floor(ms / 1000);
  const h = Math.floor(s / 3600);
  const mm = String(Math.floor((s % 3600) / 60)).padStart(2, '0');
  const ss = String(s % 60).padStart(2, '0');
  return h ? `${h}:${mm}:${ss}` : `${mm}:${ss}`;
}

/**
 * Full-window slide show with transitions, click-through animations and a presenter view.
 * With a second display the audience sees the show there and this window presents.
 */
export function SlideShow({
  deck,
  media,
  from,
  presenter,
  onPresenterChange,
  onExit,
  openAudience,
}: SlideShowProps) {
  const info = useMemo(() => showInfo(deck), [deck]);
  const [state, setState] = useState<ShowState>(() => startShow(info, from));
  const [previous, setPrevious] = useState<number | null>(null);
  const rootRef = useRef<HTMLDivElement>(null);
  const currentRef = useRef<HTMLDivElement>(null);
  const previousRef = useRef<HTMLDivElement>(null);
  const running = useRef<globalThis.Animation[]>([]);
  const last = useRef<ShowState | null>(null);
  const [startedAt, setStartedAt] = useState(() => Date.now());
  const [pausedAt, setPausedAt] = useState<number | null>(null);
  const [now, setNow] = useState(() => Date.now());
  const [viewport, setViewport] = useState({ w: 1280, h: 720 });
  const [audience, setAudience] = useState<Window | null>(null);
  const [audienceSize, setAudienceSize] = useState({ w: 1280, h: 720 });
  const exitRef = useRef(onExit);
  exitRef.current = onExit;

  // The audience window lives as long as the show; closing it ends the show.
  useEffect(() => {
    const win = openAudience?.() ?? null;
    if (!win) return;
    prepareAudience(win);
    setAudience(win);
    const measure = () => setAudienceSize(sizeOf(win));
    measure();
    const gone = () => exitRef.current();
    win.addEventListener('resize', measure);
    win.addEventListener('pagehide', gone);
    return () => {
      win.removeEventListener('pagehide', gone);
      win.removeEventListener('resize', measure);
      win.close();
      setAudience(null);
    };
  }, [openAudience]);

  const stateRef = useRef(state);
  stateRef.current = state;
  const dispatch = useCallback(
    (action: ShowAction) => {
      const s = stateRef.current;
      if (action.type === 'next' && s.ended && !s.blank) {
        onExit();
        return;
      }
      setState(reduceShow(s, action, info));
    },
    [info, onExit],
  );
  /** Navigates, keeping the outgoing slide on screen for its transition. */
  const go = useCallback(
    (action: ShowAction) => {
      const s = stateRef.current;
      const next = reduceShow(s, action, info);
      const t = deck.slides[next.slide]?.transition;
      const animated = t && t.type !== 'none' && next.move === 'forward';
      if (next.slide !== s.slide && !s.ended && animated) setPrevious(s.slide);
      dispatch(action);
    },
    [deck, dispatch, info],
  );

  // Fullscreen for the lifetime of the show; leaving fullscreen (Esc) ends it.
  useEffect(() => {
    const el = rootRef.current;
    let entered = false;
    const onChange = () => {
      if (document.fullscreenElement === el) entered = true;
      else if (entered) onExit();
    };
    document.addEventListener('fullscreenchange', onChange);
    if (el && typeof el.requestFullscreen === 'function' && !document.fullscreenElement) {
      el.requestFullscreen().catch(() => {});
    }
    el?.focus();
    return () => {
      document.removeEventListener('fullscreenchange', onChange);
      if (document.fullscreenElement === el) document.exitFullscreen?.().catch(() => {});
    };
  }, [onExit]);

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      const action = keyToShowAction(e.key, e.shiftKey);
      if (!action) return;
      e.preventDefault();
      e.stopPropagation();
      if (action === 'exit') onExit();
      else if (action === 'presenter') {
        if (!audience) onPresenterChange(!presenter);
      } else go(action);
    };
    const windows = audience ? [window, audience] : [window];
    for (const w of windows) w.addEventListener('keydown', onKey, true);
    return () => {
      for (const w of windows) w.removeEventListener('keydown', onKey, true);
    };
  }, [go, onExit, onPresenterChange, presenter, audience]);

  useEffect(() => {
    const id = setInterval(() => setNow(Date.now()), 500);
    return () => clearInterval(id);
  }, []);

  useLayoutEffect(() => {
    const measure = () => setViewport({ w: window.innerWidth, h: window.innerHeight });
    measure();
    window.addEventListener('resize', measure);
    return () => window.removeEventListener('resize', measure);
  }, []);

  const slide = deck.slides[state.slide];
  const steps = useMemo(() => (slide ? buildSteps(slide) : []), [slide]);
  const forward = state.move === 'forward' || state.move === 'start';
  const playing = forward && slide && !state.ended ? (steps[state.step] ?? []) : [];
  const hidden = useMemo(() => {
    if (!slide) return new Set<string>();
    const set = hiddenShapesAt(slide, state.step);
    // Exits playing now stay rendered until their animation hides them.
    for (const { animation } of playing)
      if (animation.kind === 'exit') set.delete(animation.shapeId);
    return set;
  }, [slide, state.step, playing]);

  useLayoutEffect(() => {
    for (const a of running.current) a.finish();
    running.current = [];
    const prev = last.current;
    last.current = state;
    if (!slide || state.ended) return;
    const canAnimate = typeof Element !== 'undefined' && 'animate' in Element.prototype;
    if (!canAnimate) {
      setPrevious(null);
      return;
    }
    const slideChanged = !prev || prev.slide !== state.slide || prev.ended;
    if (slideChanged && forward && slide.transition && slide.transition.type !== 'none') {
      const frames = transitionFrames(slide.transition);
      const opts = {
        duration: slide.transition.duration,
        easing: 'ease-in-out',
        fill: 'both' as const,
      };
      if (frames.current.length && currentRef.current) {
        running.current.push(currentRef.current.animate(frames.current, opts));
      }
      if (frames.previous && previousRef.current) {
        const anim = previousRef.current.animate(frames.previous, opts);
        running.current.push(anim);
      }
      const done = Promise.all(running.current.map((a) => a.finished.catch(() => undefined)));
      void done.then(() => setPrevious(null));
    } else {
      setPrevious(null);
    }
    if (forward) {
      const root = currentRef.current;
      const base =
        slideChanged && slide.transition && slide.transition.type !== 'none'
          ? slide.transition.duration
          : 0;
      for (const { animation, delay } of steps[state.step] ?? []) {
        const el = root?.querySelector<SVGGElement>(`[data-anim="${animation.shapeId}"]`);
        if (!el) continue;
        el.style.transformBox = 'fill-box';
        el.style.transformOrigin = 'center';
        running.current.push(
          el.animate(keyframes(animation, slide, deck), {
            duration: animation.effect === 'appear' ? 1 : animation.duration,
            delay: base + delay,
            easing: animation.effect === 'fly' ? 'ease-out' : 'ease-in-out',
            fill: 'both',
          }),
        );
      }
    }
    // Only navigation changes replay effects (deps deliberately limited).
  }, [state.slide, state.step, state.ended, state.move]);

  const aspect = deck.size.width / deck.size.height;
  const presenting = presenter || !!audience;
  const area = presenting
    ? { w: viewport.w * 0.62, h: viewport.h * 0.7 }
    : { w: viewport.w, h: viewport.h };
  const fit = (a: { w: number; h: number }) => {
    const w = Math.min(a.w, a.h * aspect);
    return { w, h: w / aspect };
  };
  const visibleCount = info.hidden.filter((h) => !h).length;
  const position = info.hidden.slice(0, state.slide + 1).filter((h) => !h).length;
  const nextIndex = info.hidden.findIndex((h, i) => i > state.slide && !h);
  const elapsed = (pausedAt ?? now) - startedAt;

  /** The live stage plays transitions and animations; a mirror shows the same slide still. */
  const stageEl = ({ w, h }: { w: number; h: number }, live: boolean) => (
    <div
      className="wd-sl-show-stage"
      style={{ width: w, height: h }}
      onClick={() => go({ type: 'next' })}
      onContextMenu={(e) => {
        e.preventDefault();
        go({ type: 'prev' });
      }}
      onWheel={(e) => go({ type: e.deltaY > 0 ? 'next' : 'prev' })}
    >
      {live && previous !== null && deck.slides[previous] && (
        <div className="wd-sl-show-layer" ref={previousRef}>
          <SlideView
            slide={deck.slides[previous]!}
            deck={deck}
            media={media}
            hidden={hiddenShapesAt(deck.slides[previous]!, info.clicks[previous] ?? 0)}
          />
        </div>
      )}
      {state.ended ? (
        <div className="wd-sl-show-end">End of slide show, click to exit.</div>
      ) : (
        slide && (
          <div
            className="wd-sl-show-layer"
            ref={live ? currentRef : undefined}
            key={`slide-${state.slide}`}
          >
            <SlideView
              slide={slide}
              deck={deck}
              media={media}
              hidden={hidden}
              label={`Slide ${state.slide + 1}`}
            />
          </div>
        )
      )}
      {state.blank && <div className={`wd-sl-show-blank wd-sl-show-blank--${state.blank}`} />}
    </div>
  );
  const stage = stageEl(fit(area), !audience);

  return (
    <div
      ref={rootRef}
      className={presenting ? 'wd-sl-show wd-sl-show--presenter' : 'wd-sl-show'}
      role="dialog"
      aria-modal="true"
      aria-label="Slide show"
      tabIndex={-1}
    >
      {audience &&
        createPortal(
          <div className="wd-sl-show" aria-label="Slide show audience view">
            {stageEl(fit(audienceSize), true)}
          </div>,
          audience.document.body,
        )}
      {presenting ? (
        <div className="wd-sl-presenter">
          <header className="wd-sl-presenter-bar">
            <span className="wd-sl-presenter-timer" aria-label="Elapsed time">
              {slidesIcon('timer', 16)} {formatTime(elapsed)}
            </span>
            <button
              type="button"
              onClick={() => {
                if (pausedAt === null) setPausedAt(Date.now());
                else {
                  setStartedAt((s) => s + (Date.now() - pausedAt));
                  setPausedAt(null);
                }
              }}
            >
              {pausedAt === null ? 'Pause' : 'Resume'}
            </button>
            <button
              type="button"
              onClick={() => {
                setStartedAt(Date.now());
                setPausedAt(pausedAt === null ? null : Date.now());
              }}
            >
              Reset
            </button>
            <span className="wd-sl-presenter-spacer" />
            {!audience && (
              <button type="button" onClick={() => onPresenterChange(false)}>
                Audience view
              </button>
            )}
            <button type="button" onClick={onExit}>
              End Show
            </button>
          </header>
          <div className="wd-sl-presenter-main">
            <div className="wd-sl-presenter-current">{stage}</div>
            <aside className="wd-sl-presenter-side">
              <div className="wd-sl-presenter-label">Next</div>
              <div
                className="wd-sl-presenter-next"
                style={{ aspectRatio: `${deck.size.width} / ${deck.size.height}` }}
              >
                {state.step < (info.clicks[state.slide] ?? 0) && slide ? (
                  <SlideView
                    slide={slide}
                    deck={deck}
                    media={media}
                    hidden={hiddenShapesAt(slide, state.step + 1)}
                  />
                ) : nextIndex >= 0 ? (
                  <SlideView
                    slide={deck.slides[nextIndex]!}
                    deck={deck}
                    media={media}
                    hidden={hiddenShapesAt(deck.slides[nextIndex]!, 0)}
                  />
                ) : (
                  <div className="wd-sl-show-end">End of slide show</div>
                )}
              </div>
              <div className="wd-sl-presenter-label">Notes</div>
              <div className="wd-sl-presenter-notes" aria-label="Speaker notes">
                {slide?.notes || <em>No notes</em>}
              </div>
            </aside>
          </div>
          <footer className="wd-sl-presenter-nav">
            <button type="button" aria-label="Previous" onClick={() => go({ type: 'prev' })}>
              ◀
            </button>
            <span aria-live="polite">
              Slide {state.ended ? visibleCount : position} of {visibleCount}
            </span>
            <button type="button" aria-label="Next" onClick={() => go({ type: 'next' })}>
              ▶
            </button>
            <button type="button" onClick={() => dispatch({ type: 'blank', color: 'black' })}>
              Black screen (B)
            </button>
          </footer>
        </div>
      ) : (
        stage
      )}
      {state.typed && <div className="wd-sl-show-typed">Go to slide {state.typed}</div>}
    </div>
  );
}
