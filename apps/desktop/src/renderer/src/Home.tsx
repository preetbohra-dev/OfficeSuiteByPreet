import { Fragment, useEffect, useMemo, useState } from 'react';
import {
  APPS,
  EDITOR_KINDS,
  baseName,
  kindFromPath,
  dirName,
  type FileVersion,
  type RecentFile,
  type RecoveredFile,
} from '../../shared/documents';
import type { ContentMatch } from '../../shared/search';
import type { UpdateInfo } from '../../shared/updates';
import logoUrl from '../../../build/icon.svg';
import { AppIcon } from './AppIcon';
import { Settings } from './Settings';

type Tab = 'recent' | 'pinned';
type Section = 'home' | 'new' | 'open' | 'settings';

function greeting(now: Date): string {
  const hour = now.getHours();
  if (hour < 12) return 'Good morning';
  if (hour < 18) return 'Good afternoon';
  return 'Good evening';
}

function formatOpened(openedAt: number, now: number): string {
  const date = new Date(openedAt);
  const days = Math.floor((now - openedAt) / 86_400_000);
  if (days < 1 && new Date(now).getDate() === date.getDate()) {
    return `Today, ${date.toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' })}`;
  }
  if (days < 2) return 'Yesterday';
  return date.toLocaleDateString([], { day: 'numeric', month: 'short', year: 'numeric' });
}

export function Home() {
  const api = window.workdeck;
  const [section, setSection] = useState<Section>('home');
  const [tab, setTab] = useState<Tab>('recent');
  const [query, setQuery] = useState('');
  const [recent, setRecent] = useState<RecentFile[]>([]);
  const [recovered, setRecovered] = useState<RecoveredFile[]>([]);
  const [update, setUpdate] = useState<UpdateInfo>();
  const [installing, setInstalling] = useState<'busy' | 'failed'>();
  const [inside, setInside] = useState<ContentMatch[]>([]);
  const [history, setHistory] = useState<{ path: string; versions: FileVersion[] }>();

  // Searching file contents waits for a pause in typing.
  useEffect(() => {
    const q = query.trim();
    if (q.length < 2) {
      setInside([]);
      return;
    }
    let current = true;
    const timer = setTimeout(() => {
      void api.searchContents(q).then((found) => {
        if (current) setInside(found);
      });
    }, 250);
    return () => {
      current = false;
      clearTimeout(timer);
    };
  }, [api, query]);

  useEffect(() => {
    void api.checkForUpdate().then(setUpdate);
  }, [api]);

  useEffect(() => {
    api.setTitle('Workdeck');
    const refresh = () => {
      void api.listRecent().then(setRecent);
      void api.listRecovered().then(setRecovered);
    };
    refresh();
    window.addEventListener('focus', refresh);
    return () => window.removeEventListener('focus', refresh);
  }, [api]);

  const shown = useMemo(() => {
    const q = query.trim().toLowerCase();
    return recent
      .filter((f) => tab === 'recent' || f.pinned)
      .filter((f) => !q || f.name.toLowerCase().includes(q));
  }, [recent, tab, query]);

  const now = Date.now();

  return (
    <div className="home">
      <nav className="home__rail" aria-label="Workdeck">
        <div className="home__brand">
          <img src={logoUrl} alt="" width={28} height={28} />
          Workdeck
        </div>
        <RailButton
          icon="⌂"
          label="Home"
          active={section === 'home'}
          onClick={() => setSection('home')}
        />
        <RailButton
          icon="＋"
          label="New"
          active={section === 'new'}
          onClick={() => setSection('new')}
        />
        <RailButton
          icon="▤"
          label="Open"
          active={section === 'open'}
          onClick={() => void api.showOpenDialog()}
        />
        <RailButton
          icon="✎"
          label="Notes"
          active={false}
          onClick={() => void api.openWindow({ view: 'notes' })}
        />
        <RailButton
          icon="⚙"
          label="Settings"
          active={section === 'settings'}
          onClick={() => setSection('settings')}
        />
        <div className="home__rail-spacer" />
        <div className="home__version">Version {api.version}</div>
      </nav>

      <main className="home__main">
        <header className="home__header">
          <h1>{greeting(new Date())}</h1>
          <input
            className="home__search"
            type="search"
            placeholder="Search recent files"
            aria-label="Search recent files"
            value={query}
            onChange={(e) => setQuery(e.target.value)}
          />
        </header>

        {update && (
          <div className="home__notice" role="status">
            Workdeck {update.version} is available.
            {update.installable && installing !== 'failed' ? (
              <button
                type="button"
                disabled={installing === 'busy'}
                onClick={() => {
                  setInstalling('busy');
                  api.installUpdate().catch(() => setInstalling('failed'));
                }}
              >
                {installing === 'busy' ? 'Downloading…' : 'Restart to update'}
              </button>
            ) : (
              <a href={update.url} target="_blank" rel="noreferrer">
                {installing === 'failed'
                  ? 'The update failed. Get it from GitHub'
                  : 'Get the new version'}
              </a>
            )}
          </div>
        )}

        {recovered.length > 0 && (
          <section className="home__recovered" aria-labelledby="recovered-heading">
            <h2 id="recovered-heading">Recovered files</h2>
            <p>Workdeck closed before these changes were saved. Open one to keep it.</p>
            <ul>
              {recovered.map((r) => (
                <li key={r.id}>
                  <AppIcon kind={r.kind} size={22} />
                  <button
                    className="link-button"
                    onClick={() => void api.openWindow({ view: r.kind, recovered: r.id })}
                  >
                    {r.name}
                  </button>
                  <span className="home__recovered-date">{formatOpened(r.savedAt, now)}</span>
                  <button
                    className="icon-button"
                    title="Discard"
                    aria-label={`Discard ${r.name}`}
                    onClick={() => void api.discardRecovered(r.id).then(setRecovered)}
                  >
                    ✕
                  </button>
                </li>
              ))}
            </ul>
          </section>
        )}

        {section === 'settings' && <Settings />}

        {section !== 'settings' && (
          <section aria-labelledby="new-heading">
            <h2 id="new-heading">New</h2>
            <div className="home__new">
              {EDITOR_KINDS.map((kind) => (
                <button
                  key={kind}
                  className={`new-tile new-tile--${kind}`}
                  onClick={() => void api.openWindow({ view: kind })}
                >
                  <span className="new-tile__page">
                    <AppIcon kind={kind} size={40} />
                  </span>
                  <span className="new-tile__label">{APPS[kind].newLabel}</span>
                  <span className="new-tile__app">{APPS[kind].name}</span>
                </button>
              ))}
            </div>
          </section>
        )}

        {section !== 'new' && section !== 'settings' && (
          <section className="home__files" aria-label="Files">
            <div className="home__tabs" role="tablist">
              <TabButton tab="recent" current={tab} onSelect={setTab}>
                Recent
              </TabButton>
              <TabButton tab="pinned" current={tab} onSelect={setTab}>
                Pinned
              </TabButton>
            </div>

            {inside.length > 0 && (
              <section className="home__inside" aria-labelledby="inside-heading">
                <h2 id="inside-heading">Found inside files</h2>
                <ul>
                  {inside.map((m) => {
                    const kind = kindFromPath(m.path);
                    return (
                      <li key={m.path}>
                        {kind && <AppIcon kind={kind} size={22} />}
                        <button
                          className="link-button"
                          onClick={() => kind && void api.openWindow({ view: kind, path: m.path })}
                        >
                          {baseName(m.path)}
                        </button>
                        <span className="home__snippet">
                          {m.before}
                          <mark>{m.match}</mark>
                          {m.after}
                        </span>
                      </li>
                    );
                  })}
                </ul>
              </section>
            )}

            {shown.length === 0 ? (
              <div className="home__empty">
                {query
                  ? 'No files match your search.'
                  : tab === 'pinned'
                    ? 'Pin files you use often and they will stay at the top.'
                    : 'Files you open will show up here. Create a new file or open one to get started.'}
                {!query && (
                  <button className="link-button" onClick={() => void api.showOpenDialog()}>
                    Open a file…
                  </button>
                )}
              </div>
            ) : (
              <table className="files">
                <thead>
                  <tr>
                    <th>Name</th>
                    <th>Location</th>
                    <th>Opened</th>
                    <th aria-label="Actions" />
                  </tr>
                </thead>
                <tbody>
                  {shown.map((file) => (
                    <Fragment key={file.path}>
                      <tr
                        tabIndex={0}
                        onDoubleClick={() =>
                          void api.openWindow({ view: file.kind, path: file.path })
                        }
                        onKeyDown={(e) => {
                          if (e.key === 'Enter')
                            void api.openWindow({ view: file.kind, path: file.path });
                        }}
                      >
                        <td className="files__name">
                          <AppIcon kind={file.kind} size={22} />
                          <button
                            className="link-button"
                            onClick={() =>
                              void api.openWindow({ view: file.kind, path: file.path })
                            }
                          >
                            {file.name}
                          </button>
                        </td>
                        <td className="files__location" title={file.path}>
                          {dirName(file.path)}
                        </td>
                        <td className="files__date">{formatOpened(file.openedAt, now)}</td>
                        <td className="files__actions">
                          <button
                            className="icon-button"
                            title={file.pinned ? 'Unpin' : 'Pin to list'}
                            aria-pressed={!!file.pinned}
                            onClick={() =>
                              void api.setPinned(file.path, !file.pinned).then(setRecent)
                            }
                          >
                            {file.pinned ? '★' : '☆'}
                          </button>
                          <button
                            className="icon-button"
                            title="Version history"
                            aria-label="Version history"
                            aria-expanded={history?.path === file.path}
                            onClick={() =>
                              history?.path === file.path
                                ? setHistory(undefined)
                                : void api
                                    .listVersions(file.path)
                                    .then((versions) => setHistory({ path: file.path, versions }))
                            }
                          >
                            ⟲
                          </button>
                          <button
                            className="icon-button"
                            title="Show in folder"
                            onClick={() => void api.revealInFolder(file.path)}
                          >
                            ↗
                          </button>
                          <button
                            className="icon-button"
                            title="Remove from list"
                            onClick={() => void api.removeRecent(file.path).then(setRecent)}
                          >
                            ✕
                          </button>
                        </td>
                      </tr>
                      {history?.path === file.path && (
                        <tr className="files__history">
                          <td colSpan={4}>
                            {history.versions.length === 0 ? (
                              'No earlier versions yet. Workdeck keeps one each time you save over this file.'
                            ) : (
                              <ul aria-label={`Versions of ${file.name}`}>
                                {history.versions.map((v) => (
                                  <li key={v.id}>
                                    <span>{formatOpened(v.savedAt, now)}</span>
                                    <span className="files__size">
                                      {Math.max(1, Math.round(v.size / 1024))} KB
                                    </span>
                                    <button
                                      className="link-button"
                                      onClick={() =>
                                        void api.openWindow({ view: file.kind, version: v.id })
                                      }
                                    >
                                      Open a copy
                                    </button>
                                  </li>
                                ))}
                              </ul>
                            )}
                          </td>
                        </tr>
                      )}
                    </Fragment>
                  ))}
                </tbody>
              </table>
            )}
          </section>
        )}
      </main>
    </div>
  );
}

function RailButton(props: { icon: string; label: string; active: boolean; onClick: () => void }) {
  return (
    <button
      className={`rail-button${props.active ? ' rail-button--active' : ''}`}
      aria-current={props.active ? 'page' : undefined}
      onClick={props.onClick}
    >
      <span className="rail-button__icon" aria-hidden="true">
        {props.icon}
      </span>
      {props.label}
    </button>
  );
}

function TabButton(props: {
  tab: Tab;
  current: Tab;
  onSelect: (tab: Tab) => void;
  children: string;
}) {
  const selected = props.tab === props.current;
  return (
    <button
      role="tab"
      aria-selected={selected}
      className={`tab${selected ? ' tab--selected' : ''}`}
      onClick={() => props.onSelect(props.tab)}
    >
      {props.children}
    </button>
  );
}
