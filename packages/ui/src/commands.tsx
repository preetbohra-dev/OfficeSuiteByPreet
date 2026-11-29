import {
  createContext,
  useCallback,
  useContext,
  useEffect,
  useMemo,
  useRef,
  useState,
  type ReactNode,
} from 'react';
import { formatShortcut, type Command, type CommandRegistry, type Platform } from '@workdeck/core';

/** Best guess at the platform the UI runs on; apps can override it on the provider. */
export function detectPlatform(): Platform {
  if (typeof navigator === 'undefined') return 'windows';
  const nav = navigator as Navigator & { userAgentData?: { platform?: string } };
  const name = nav.userAgentData?.platform ?? nav.platform ?? nav.userAgent;
  return /mac|iphone|ipad/i.test(name) ? 'mac' : 'windows';
}

export interface CommandContextValue {
  registry: CommandRegistry<unknown>;
  ctx: unknown;
  platform: Platform;
  /** Command ids run most recently, newest first. */
  recent: string[];
  /** Runs a command through the registry, records it as recent and refreshes the UI. */
  execute(id: string): Promise<boolean>;
  /** Forces every command-bound control to re-read enabled/checked state. */
  refresh(): void;
  /** Bumped on every refresh; lets memoised consumers depend on command state. */
  version: number;
}

const CommandContext = createContext<CommandContextValue | null>(null);

export interface CommandProviderProps<Ctx> {
  registry: CommandRegistry<Ctx>;
  /** Passed to `run`, `isEnabled` and `isChecked`. A new value refreshes every control. */
  ctx: Ctx;
  platform?: Platform;
  /** Bump to re-read command state when it changed without a new `ctx`. */
  revision?: number;
  /** Seed for the palette's recent list, e.g. loaded from settings. */
  initialRecent?: string[];
  onRecentChange?(recent: string[]): void;
  /** Run commands from their shortcuts on window keydown. Off when Electron menus do it. */
  handleShortcuts?: boolean;
  children?: ReactNode;
}

const MAX_RECENT = 10;

/** Makes a command registry available to every Workdeck control below it. */
export function CommandProvider<Ctx>({
  registry,
  ctx,
  platform,
  revision = 0,
  initialRecent = [],
  onRecentChange,
  handleShortcuts = false,
  children,
}: CommandProviderProps<Ctx>) {
  const [version, setVersion] = useState(0);
  const [recent, setRecent] = useState<string[]>(initialRecent);
  const ctxRef = useRef(ctx);
  ctxRef.current = ctx;
  const onRecentRef = useRef(onRecentChange);
  onRecentRef.current = onRecentChange;
  const resolvedPlatform = useMemo(() => platform ?? detectPlatform(), [platform]);

  const refresh = useCallback(() => setVersion((v) => v + 1), []);

  useEffect(() => registry.changed.on(refresh), [registry, refresh]);

  // Lets end-to-end tests drive every command the window offers.
  useEffect(() => {
    const target = globalThis as { __workdeckCommands?: unknown };
    target.__workdeckCommands = {
      ids: () => registry.list().map((c) => c.id),
      isEnabled: (id: string) => registry.isEnabled(id, ctxRef.current),
      run: (id: string) => registry.execute(id, ctxRef.current),
    };
    return () => {
      delete target.__workdeckCommands;
    };
  }, [registry]);

  const execute = useCallback(
    async (id: string) => {
      const ran = await registry.execute(id, ctxRef.current);
      if (ran) {
        setRecent((prev) => {
          const next = [id, ...prev.filter((r) => r !== id)].slice(0, MAX_RECENT);
          onRecentRef.current?.(next);
          return next;
        });
      }
      refresh();
      return ran;
    },
    [registry, refresh],
  );

  useEffect(() => {
    if (!handleShortcuts) return;
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.defaultPrevented) return;
      const command = registry.findByEvent(event, resolvedPlatform);
      if (!command) return;
      event.preventDefault();
      void execute(command.id);
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [handleShortcuts, registry, resolvedPlatform, execute]);

  const value = useMemo<CommandContextValue>(
    () => ({
      registry: registry as CommandRegistry<unknown>,
      ctx,
      platform: resolvedPlatform,
      recent,
      execute,
      refresh,
      version: version + revision,
    }),
    [registry, ctx, resolvedPlatform, recent, execute, refresh, version, revision],
  );

  return <CommandContext.Provider value={value}>{children}</CommandContext.Provider>;
}

export function useCommandContext(): CommandContextValue {
  const value = useContext(CommandContext);
  if (!value) throw new Error('Workdeck UI controls must be rendered inside <CommandProvider>');
  return value;
}

export interface CommandState {
  command: Command<unknown> | undefined;
  label: string;
  enabled: boolean;
  checked: boolean;
  /** Platform display text, e.g. "Ctrl+B" or "⌘B". */
  shortcut: string | undefined;
  run(): Promise<boolean>;
}

/** Resolves a command's display and state; missing commands render disabled. */
export function commandState(value: CommandContextValue, id: string): CommandState {
  const { registry, ctx, platform } = value;
  const command = registry.get(id);
  const chord = registry.chord(id);
  return {
    command,
    label: command?.label ?? id,
    enabled: registry.isEnabled(id, ctx),
    checked: registry.isChecked(id, ctx),
    shortcut: chord ? formatShortcut(chord, platform) : undefined,
    run: () => value.execute(id),
  };
}

export function useCommand(id: string): CommandState;
export function useCommand(id: string | undefined): CommandState | undefined;
export function useCommand(id: string | undefined): CommandState | undefined {
  const value = useCommandContext();
  return id === undefined ? undefined : commandState(value, id);
}
