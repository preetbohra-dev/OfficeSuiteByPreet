import {
  Fragment,
  useCallback,
  useEffect,
  useId,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  type CSSProperties,
  type KeyboardEvent as ReactKeyboardEvent,
} from 'react';
import { useCommandContext } from '../commands';
import { Icon } from '../icons';
import { cx, focusableWithin } from '../util';
import { RibbonGroupView } from './controls';
import { FILE_TAB_ID, assignKeyTips, matchKeyTip, panelTargets, tabTargets } from './keytips';
import { computeGroupSizes, estimateGroupWidths, type LabelOf } from './layout';
import type { RibbonControl, RibbonDefinition, RibbonTab } from './types';

export interface RibbonProps {
  definition: RibbonDefinition;
  /** Controlled selected tab id. */
  selectedTab?: string;
  onSelectTab?(id: string): void;
  /** Controlled collapsed (tabs-only) state. Ctrl+F1 and the pin button toggle it. */
  collapsed?: boolean;
  onCollapsedChange?(collapsed: boolean): void;
  /** Alt/F10 KeyTips. Defaults to on for Windows. */
  keyTips?: boolean;
  /** Fixed available width in px; otherwise measured with ResizeObserver. */
  width?: number;
  className?: string;
  'aria-label'?: string;
}

type KeyTipLevel = 'off' | 'tabs' | 'panel';

/** Space reserved at the right of the panel for the collapse/pin button. */
const PANEL_RESERVE = 36;

function findTarget(root: HTMLElement | null, id: string): HTMLElement | undefined {
  if (!root) return undefined;
  return [...root.querySelectorAll<HTMLElement>('[data-ktid]')].find(
    (el) => el.dataset.ktid === id,
  );
}

/**
 * The Office-style ribbon: File tab, tabs (including contextual ones), groups that shrink
 * as the window narrows, KeyTips, arrow-key navigation, and collapse/pin (Ctrl+F1).
 */
export function Ribbon({
  definition,
  selectedTab,
  onSelectTab,
  collapsed: collapsedProp,
  onCollapsedChange,
  keyTips,
  width: widthProp,
  className,
  'aria-label': ariaLabel = 'Ribbon',
}: RibbonProps) {
  const commands = useCommandContext();
  const { registry, platform } = commands;
  const baseId = useId();
  const rootRef = useRef<HTMLDivElement>(null);
  const tabsRef = useRef<HTMLDivElement>(null);
  const panelRef = useRef<HTMLDivElement>(null);
  const groupsRef = useRef<HTMLDivElement>(null);

  const visibleTabs = useMemo(
    () => definition.tabs.filter((t) => !t.contextual || t.visible),
    [definition.tabs],
  );
  const [innerTab, setInnerTab] = useState(visibleTabs[0]?.id ?? '');
  const requested = selectedTab ?? innerTab;
  const currentTab: RibbonTab | undefined =
    visibleTabs.find((t) => t.id === requested) ?? visibleTabs[0];

  const selectTab = useCallback(
    (id: string) => {
      setInnerTab(id);
      onSelectTab?.(id);
    },
    [onSelectTab],
  );

  const [innerCollapsed, setInnerCollapsed] = useState(false);
  const collapsed = collapsedProp ?? innerCollapsed;
  const setCollapsed = useCallback(
    (value: boolean) => {
      setInnerCollapsed(value);
      onCollapsedChange?.(value);
    },
    [onCollapsedChange],
  );
  const [floating, setFloating] = useState(false);
  const panelShown = !collapsed || floating;

  // Available width.
  const [measured, setMeasured] = useState(0);
  useLayoutEffect(() => {
    const el = rootRef.current;
    if (!el || widthProp !== undefined) return;
    setMeasured(el.clientWidth);
    if (typeof ResizeObserver === 'undefined') return;
    const observer = new ResizeObserver((entries) => {
      const entry = entries[0];
      if (entry) setMeasured(entry.contentRect.width);
    });
    observer.observe(el);
    return () => observer.disconnect();
  }, [widthProp]);
  const available = widthProp ?? (measured > 0 ? measured : Infinity);

  // Extra width to give up when the estimate was too optimistic; reset when the space or tab changes.
  const [deficit, setDeficit] = useState(0);
  useLayoutEffect(() => setDeficit(0), [available, currentTab?.id]);

  const labelOf = useCallback<LabelOf>(
    (control: RibbonControl) => {
      if ('label' in control && control.label) return control.label;
      if ('command' in control && control.command)
        return registry.get(control.command)?.label ?? control.id;
      return control.id;
    },
    // Labels can change when commands register.
    [registry, commands.version],
  );

  const sizes = useMemo(() => {
    if (!currentTab) return [];
    const measures = currentTab.groups.map((group) => ({
      id: group.id,
      widths: estimateGroupWidths(group, labelOf),
      priority: group.priority ?? 0,
    }));
    return computeGroupSizes(measures, available - PANEL_RESERVE - deficit);
  }, [currentTab, labelOf, available, deficit]);

  // Widths are estimated from label lengths, so real labels can still overflow. Measure
  // the rendered row and shrink further by the overflow until everything fits.
  useLayoutEffect(() => {
    const el = groupsRef.current;
    if (!el) return;
    const overflow = el.scrollWidth - el.clientWidth;
    if (overflow > 1 && deficit < available) setDeficit((d) => d + overflow + 8);
  }, [sizes, deficit, available]);

  // ---- KeyTips -------------------------------------------------------------------------
  const keyTipsEnabled = keyTips ?? platform === 'windows';
  const [level, setLevel] = useState<KeyTipLevel>('off');
  const [typed, setTyped] = useState('');
  const floatedByKeyTips = useRef(false);

  const tabTips = useMemo(
    () => assignKeyTips(tabTargets(visibleTabs, definition.fileTab)),
    [visibleTabs, definition.fileTab],
  );
  const panelTips = useMemo(
    () =>
      currentTab
        ? assignKeyTips(panelTargets(currentTab, sizes, labelOf))
        : new Map<string, string>(),
    [currentTab, sizes, labelOf],
  );
  const tips = level === 'tabs' ? tabTips : level === 'panel' ? panelTips : null;

  const exitKeyTips = useCallback(() => {
    setLevel('off');
    setTyped('');
  }, []);

  const activate = useCallback(
    (id: string, from: KeyTipLevel) => {
      if (from === 'tabs') {
        if (id === FILE_TAB_ID) {
          exitKeyTips();
          definition.fileTab?.onOpen();
          return;
        }
        const tabId = id.slice('tab:'.length);
        selectTab(tabId);
        if (collapsed) {
          setFloating(true);
          floatedByKeyTips.current = true;
        }
        setLevel('panel');
        setTyped('');
        return;
      }
      exitKeyTips();
      const el = findTarget(panelRef.current, id);
      if (!el) return;
      if (el instanceof HTMLInputElement) {
        el.focus();
        el.select();
      } else {
        el.focus();
        el.click();
      }
    },
    [collapsed, definition.fileTab, exitKeyTips, selectTab],
  );

  useEffect(() => {
    if (!keyTipsEnabled) return;
    let altAlone = false;
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Alt') {
        altAlone = !event.repeat;
        return;
      }
      altAlone = false;
      if (
        event.key === 'F10' &&
        !event.ctrlKey &&
        !event.altKey &&
        !event.metaKey &&
        !event.shiftKey
      ) {
        event.preventDefault();
        setTyped('');
        setLevel((l) => (l === 'off' ? 'tabs' : 'off'));
        return;
      }
      const isTipKey =
        event.key.length === 1 && /[a-z0-9]/i.test(event.key) && !event.ctrlKey && !event.metaKey;
      if (level === 'off' || !tips) {
        // Alt+letter jumps straight to a tab, e.g. Alt+H shows the Home tab's KeyTips.
        if (event.altKey && isTipKey && !registry.findByEvent(event, platform)) {
          const match = matchKeyTip(tabTips, event.key);
          if (match.kind === 'exact') {
            event.preventDefault();
            activate(match.id, 'tabs');
          }
        }
        return;
      }
      if (event.key === 'Escape') {
        event.preventDefault();
        event.stopPropagation();
        if (typed) setTyped('');
        else if (level === 'panel') {
          setLevel('tabs');
          if (floatedByKeyTips.current) {
            setFloating(false);
            floatedByKeyTips.current = false;
          }
        } else exitKeyTips();
        return;
      }
      if (isTipKey) {
        event.preventDefault();
        event.stopPropagation();
        const next = typed + event.key.toUpperCase();
        const match = matchKeyTip(tips, next);
        if (match.kind === 'exact') activate(match.id, level);
        else if (match.kind === 'partial') setTyped(next);
        return;
      }
      if (!['Shift', 'Control', 'Meta'].includes(event.key)) exitKeyTips();
    };
    const onKeyUp = (event: KeyboardEvent) => {
      if (event.key !== 'Alt' || !altAlone) return;
      altAlone = false;
      event.preventDefault();
      setTyped('');
      setLevel((l) => (l === 'off' ? 'tabs' : 'off'));
    };
    const onPointer = () => {
      altAlone = false;
      if (level !== 'off') exitKeyTips();
    };
    window.addEventListener('keydown', onKeyDown, true);
    window.addEventListener('keyup', onKeyUp, true);
    window.addEventListener('pointerdown', onPointer, true);
    window.addEventListener('blur', exitKeyTips);
    return () => {
      window.removeEventListener('keydown', onKeyDown, true);
      window.removeEventListener('keyup', onKeyUp, true);
      window.removeEventListener('pointerdown', onPointer, true);
      window.removeEventListener('blur', exitKeyTips);
    };
  }, [keyTipsEnabled, level, tips, tabTips, typed, activate, exitKeyTips, registry, platform]);

  // Badge positions, recomputed whenever the visible tips change.
  const [badges, setBadges] = useState<{ tip: string; style: CSSProperties }[]>([]);
  useLayoutEffect(() => {
    const root = rootRef.current;
    if (!tips || !root) {
      setBadges([]);
      return;
    }
    const origin = root.getBoundingClientRect();
    const scope = level === 'tabs' ? root : panelRef.current;
    const next: { tip: string; style: CSSProperties }[] = [];
    for (const [id, tip] of tips) {
      if (typed && !tip.startsWith(typed)) continue;
      const el = findTarget(scope, id);
      if (!el) continue;
      const r = el.getBoundingClientRect();
      next.push({
        tip,
        style: { left: r.left - origin.left + r.width / 2, top: r.bottom - origin.top - 8 },
      });
    }
    setBadges(next);
  }, [tips, typed, level, sizes, floating]);

  // ---- Collapse / floating -------------------------------------------------------------
  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'F1' && event.ctrlKey && !event.altKey && !event.shiftKey) {
        event.preventDefault();
        setFloating(false);
        setCollapsed(!collapsed);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [collapsed, setCollapsed]);

  useEffect(() => {
    if (!floating) return;
    const onPointerDown = (event: PointerEvent | MouseEvent) => {
      const target = event.target as Element | null;
      if (rootRef.current?.contains(target) || target?.closest?.('[data-wd-popover]')) return;
      setFloating(false);
    };
    document.addEventListener('mousedown', onPointerDown, true);
    return () => document.removeEventListener('mousedown', onPointerDown, true);
  }, [floating]);

  useEffect(() => {
    if (!collapsed) setFloating(false);
  }, [collapsed]);

  // ---- Keyboard navigation -------------------------------------------------------------
  const tabElements = () => [
    ...(tabsRef.current?.querySelectorAll<HTMLElement>('[role="tab"]') ?? []),
  ];

  const focusPanel = () => {
    if (collapsed) setFloating(true);
    requestAnimationFrame(() => {
      const panel = panelRef.current;
      if (panel) focusableWithin(panel)[0]?.focus();
    });
  };

  const onTabsKeyDown = (event: ReactKeyboardEvent) => {
    const tabs = tabElements();
    const index = tabs.indexOf(document.activeElement as HTMLElement);
    if (index < 0) return;
    let next: HTMLElement | undefined;
    if (event.key === 'ArrowRight') next = tabs[(index + 1) % tabs.length];
    else if (event.key === 'ArrowLeft') next = tabs[(index - 1 + tabs.length) % tabs.length];
    else if (event.key === 'Home') next = tabs[0];
    else if (event.key === 'End') next = tabs.at(-1);
    else if (event.key === 'ArrowDown') {
      event.preventDefault();
      focusPanel();
      return;
    }
    if (!next) return;
    event.preventDefault();
    const id = next.dataset.tabId;
    if (id) selectTab(id);
    next.focus();
  };

  const onPanelKeyDown = (event: ReactKeyboardEvent) => {
    if (event.defaultPrevented) return;
    const target = event.target as HTMLElement;
    if (target instanceof HTMLInputElement) return;
    if (target.closest('[data-wd-popover]')) return;
    const panel = panelRef.current;
    if (!panel) return;
    const items = [...panel.querySelectorAll<HTMLElement>('[data-rb-focus]')].filter(
      (el) => !(el as HTMLButtonElement).disabled && !el.closest('[data-wd-popover]'),
    );
    const index = items.indexOf(target);
    if (event.key === 'ArrowRight' || event.key === 'ArrowLeft') {
      event.preventDefault();
      const d = event.key === 'ArrowRight' ? 1 : -1;
      items[(index + d + items.length) % items.length]?.focus();
    } else if (event.key === 'ArrowUp') {
      event.preventDefault();
      tabElements()
        .find((t) => t.getAttribute('aria-selected') === 'true')
        ?.focus();
    } else if (event.key === 'Escape' && floating) {
      event.preventDefault();
      setFloating(false);
    }
  };

  // ---- Render --------------------------------------------------------------------------
  const tabButton = (tab: RibbonTab) => {
    const selected = tab.id === currentTab?.id;
    return (
      <button
        key={tab.id}
        type="button"
        role="tab"
        id={`${baseId}-tab-${tab.id}`}
        data-tab-id={tab.id}
        data-ktid={`tab:${tab.id}`}
        aria-selected={selected && panelShown}
        aria-controls={`${baseId}-panel`}
        tabIndex={selected ? 0 : -1}
        className={cx('wd-rb-tab', selected && 'is-selected', tab.contextual && 'is-contextual')}
        style={
          tab.contextual?.color
            ? ({ '--wd-ctx-accent': tab.contextual.color } as CSSProperties)
            : undefined
        }
        onClick={() => {
          if (collapsed) setFloating(!(floating && selected));
          selectTab(tab.id);
        }}
        onDoubleClick={() => setCollapsed(!collapsed)}
      >
        {tab.label}
      </button>
    );
  };

  // Group consecutive contextual tabs of the same set under one heading.
  const tabRow: { set?: RibbonTab['contextual']; tabs: RibbonTab[] }[] = [];
  for (const tab of visibleTabs) {
    const last = tabRow.at(-1);
    if (tab.contextual && last?.set?.id === tab.contextual.id) last.tabs.push(tab);
    else tabRow.push({ set: tab.contextual, tabs: [tab] });
  }

  return (
    <div
      ref={rootRef}
      className={cx(
        'wd-ribbon',
        collapsed && 'is-collapsed',
        floating && 'is-floating',
        level !== 'off' && 'is-keytips',
        className,
      )}
      role="region"
      aria-label={ariaLabel}
    >
      <div className="wd-rb-tabrow">
        {definition.fileTab && (
          <button
            type="button"
            className="wd-rb-file"
            data-ktid={FILE_TAB_ID}
            aria-haspopup="dialog"
            onClick={() => definition.fileTab?.onOpen()}
          >
            {definition.fileTab.label ?? 'File'}
          </button>
        )}
        <div
          ref={tabsRef}
          role="tablist"
          aria-label={ariaLabel}
          className="wd-rb-tabs"
          onKeyDown={onTabsKeyDown}
        >
          {tabRow.map((entry, i) =>
            entry.set ? (
              <div
                key={`ctx-${entry.set.id}-${i}`}
                role="presentation"
                className="wd-rb-ctxset"
                style={
                  entry.set.color
                    ? ({ '--wd-ctx-accent': entry.set.color } as CSSProperties)
                    : undefined
                }
              >
                <span className="wd-rb-ctxlabel" aria-hidden="true">
                  {entry.set.label}
                </span>
                <div role="presentation" className="wd-rb-ctxtabs">
                  {entry.tabs.map(tabButton)}
                </div>
              </div>
            ) : (
              <Fragment key={entry.tabs[0]?.id ?? i}>{entry.tabs.map(tabButton)}</Fragment>
            ),
          )}
        </div>
      </div>
      {panelShown && currentTab && (
        <div
          ref={panelRef}
          id={`${baseId}-panel`}
          role="tabpanel"
          aria-labelledby={`${baseId}-tab-${currentTab.id}`}
          className="wd-rb-panel"
          onKeyDown={onPanelKeyDown}
          onClick={(event) => {
            // A floating ribbon closes once a command ran, like Office.
            if (!floating) return;
            const button = (event.target as Element).closest('button');
            if (
              button &&
              !button.hasAttribute('aria-haspopup') &&
              panelRef.current?.contains(button)
            )
              setFloating(false);
          }}
        >
          <div
            ref={groupsRef}
            role="toolbar"
            aria-label={currentTab.label}
            className="wd-rb-groups"
          >
            {currentTab.groups.map((group, i) => (
              <RibbonGroupView key={group.id} group={group} size={sizes[i] ?? 'large'} />
            ))}
          </div>
          <button
            type="button"
            className="wd-rb-pin"
            aria-label={collapsed ? 'Pin the ribbon' : 'Collapse the ribbon'}
            title={collapsed ? 'Pin the ribbon' : 'Collapse the ribbon (Ctrl+F1)'}
            onClick={() => {
              setFloating(false);
              setCollapsed(!collapsed);
            }}
          >
            <Icon name={collapsed ? 'pin' : 'chevronUp'} size={12} />
          </button>
        </div>
      )}
      {badges.length > 0 && (
        <div className="wd-keytips" aria-hidden="true">
          {badges.map((b) => (
            <span key={b.tip} className="wd-keytip" style={b.style}>
              {b.tip}
            </span>
          ))}
        </div>
      )}
    </div>
  );
}
