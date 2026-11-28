import { useState, type DragEvent, type KeyboardEvent } from 'react';
import type { MenuItemDef } from '@workdeck/ui';
import { LAYOUTS } from '../model/layouts';
import { moveSlides } from '../model/ops';
import type { Presentation } from '../model/types';
import { SlideView } from '../render/SlideView';
import type { SlidesController } from './controller';
import type { ContextMenuState } from './ContextMenu';
import { slidesIcon } from './icons';
import { newSlide } from './commands';

export interface SlideListProps {
  ctl: SlidesController;
  deck: Presentation;
  currentId: string | undefined;
  selectedIds: string[];
  variant: 'rail' | 'sorter';
  /** Sorter thumbnail width in px. */
  thumbWidth?: number;
  onContextMenu(menu: ContextMenuState): void;
}

const DRAG_TYPE = 'application/x-workdeck-slides';

/**
 * Slide thumbnails: the left rail in Normal view and the grid in Slide Sorter. Click to
 * select (Ctrl toggles, Shift extends), drag to reorder, right-click for slide commands.
 */
export function SlideList({
  ctl,
  deck,
  currentId,
  selectedIds,
  variant,
  thumbWidth = 200,
  onContextMenu,
}: SlideListProps) {
  const [dropIndex, setDropIndex] = useState<number | null>(null);
  const slides = deck.slides;

  const contextItems = (): MenuItemDef[] => [
    { id: 'new', command: 'slide.new' },
    { id: 'dup', command: 'slide.duplicate' },
    { id: 'del', command: 'slide.delete' },
    { type: 'separator' },
    {
      id: 'layout',
      label: 'Layout',
      items: LAYOUTS.map((l) => ({ id: l.id, command: `slide.layout.${l.id}`, label: l.name })),
    },
    { id: 'reset', command: 'slide.reset', label: 'Reset Slide' },
    { id: 'hide', command: 'slide.hide' },
    { type: 'separator' },
    { id: 'cut', label: 'Paste', command: 'edit.paste' },
  ];

  const dropAt = (index: number) => {
    const ids = selectedIds.length ? selectedIds : currentId ? [currentId] : [];
    if (!ids.length) return;
    ctl.store.apply('Move Slide', (d) => moveSlides(d, ids, index));
  };

  const onKeyDown = (e: KeyboardEvent<HTMLDivElement>) => {
    const i = slides.findIndex((s) => s.id === currentId);
    const cols =
      variant === 'sorter'
        ? Math.max(1, Math.floor((e.currentTarget.clientWidth - 16) / (thumbWidth + 24)))
        : 1;
    const go = (j: number) => {
      const target = slides[Math.min(slides.length - 1, Math.max(0, j))];
      if (target) ctl.selectSlide(target.id, e.shiftKey ? 'range' : 'none');
    };
    const keys: Record<string, number> = {
      ArrowUp: -cols,
      ArrowDown: cols,
      ArrowLeft: variant === 'sorter' ? -1 : 0,
      ArrowRight: variant === 'sorter' ? 1 : 0,
      PageUp: -cols * 3,
      PageDown: cols * 3,
    };
    if (e.key in keys && keys[e.key]) {
      e.preventDefault();
      go(i + keys[e.key]!);
    } else if (e.key === 'Home') {
      e.preventDefault();
      go(0);
    } else if (e.key === 'End') {
      e.preventDefault();
      go(slides.length - 1);
    } else if (e.key === 'Enter' && variant === 'rail') {
      e.preventDefault();
      newSlide(ctl);
    } else if (e.key === 'Enter' && variant === 'sorter' && currentId) {
      e.preventDefault();
      ctl.setUi({ view: 'normal' });
    }
  };

  const indexFromEvent = (e: DragEvent<HTMLElement>, index: number) => {
    const r = e.currentTarget.getBoundingClientRect();
    const after =
      variant === 'sorter' ? e.clientX > r.left + r.width / 2 : e.clientY > r.top + r.height / 2;
    return after ? index + 1 : index;
  };

  return (
    <div
      className={`wd-sl-list wd-sl-list--${variant}`}
      role="listbox"
      aria-label="Slides"
      aria-multiselectable="true"
      tabIndex={0}
      onKeyDown={onKeyDown}
      onDragOver={(e) => {
        if (e.dataTransfer.types.includes(DRAG_TYPE) && e.target === e.currentTarget) {
          e.preventDefault();
          setDropIndex(slides.length);
        }
      }}
      onDrop={(e) => {
        e.preventDefault();
        if (dropIndex !== null) dropAt(dropIndex);
        setDropIndex(null);
      }}
      onContextMenu={(e) => {
        if (e.target !== e.currentTarget) return;
        e.preventDefault();
        onContextMenu({
          x: e.clientX,
          y: e.clientY,
          items: [
            { id: 'new', command: 'slide.new' },
            { id: 'paste', command: 'edit.paste' },
          ],
        });
      }}
    >
      {slides.map((slide, index) => {
        const selected = selectedIds.includes(slide.id) || slide.id === currentId;
        const animated = slide.animations.length > 0 || !!slide.transition;
        return (
          <div
            key={slide.id}
            role="option"
            aria-selected={selected}
            aria-current={slide.id === currentId ? 'true' : undefined}
            aria-label={`Slide ${index + 1}${slide.hidden ? ' (hidden)' : ''}`}
            className={
              'wd-sl-thumb' +
              (selected ? ' is-selected' : '') +
              (slide.id === currentId ? ' is-current' : '') +
              (dropIndex === index ? ' drop-before' : '') +
              (dropIndex === index + 1 && index === slides.length - 1 ? ' drop-after' : '')
            }
            style={variant === 'sorter' ? { width: thumbWidth } : undefined}
            draggable
            onDragStart={(e) => {
              if (!selectedIds.includes(slide.id)) ctl.selectSlide(slide.id);
              e.dataTransfer.setData(DRAG_TYPE, slide.id);
              e.dataTransfer.effectAllowed = 'move';
            }}
            onDragOver={(e) => {
              if (!e.dataTransfer.types.includes(DRAG_TYPE)) return;
              e.preventDefault();
              setDropIndex(indexFromEvent(e, index));
            }}
            onDragEnd={() => setDropIndex(null)}
            onDrop={(e) => {
              e.preventDefault();
              e.stopPropagation();
              dropAt(indexFromEvent(e, index));
              setDropIndex(null);
            }}
            onMouseDown={(e) => {
              if (e.button === 2 && selected) return;
              ctl.selectSlide(
                slide.id,
                e.shiftKey ? 'range' : e.ctrlKey || e.metaKey ? 'toggle' : 'none',
              );
            }}
            onDoubleClick={() => {
              if (variant === 'sorter') ctl.setUi({ view: 'normal' });
            }}
            onContextMenu={(e) => {
              e.preventDefault();
              onContextMenu({ x: e.clientX, y: e.clientY, items: contextItems() });
            }}
          >
            <div className="wd-sl-thumb-meta">
              <span className={slide.hidden ? 'wd-sl-thumb-num is-hidden' : 'wd-sl-thumb-num'}>
                {index + 1}
              </span>
              {animated && (
                <span className="wd-sl-thumb-anim" title="Has transitions or animations">
                  {slidesIcon('animation', 12)}
                </span>
              )}
            </div>
            <div
              className="wd-sl-thumb-frame"
              style={{ aspectRatio: `${deck.size.width} / ${deck.size.height}` }}
            >
              <SlideView
                slide={slide}
                deck={deck}
                media={ctl.store.media}
                label={`Slide ${index + 1}`}
              />
            </div>
          </div>
        );
      })}
    </div>
  );
}
