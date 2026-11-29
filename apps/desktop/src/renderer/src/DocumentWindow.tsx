import { SlidesApp } from '@workdeck/slides';
import '@workdeck/ui/styles.css';
import '@workdeck/slides/styles.css';
import { WriterApp } from '@workdeck/writer';
import '@workdeck/writer/styles.css';
import { UiDemo } from '@workdeck/ui';
import { useEffect, useMemo, useState } from 'react';
import { APPS, type DocumentKind, type OpenedFile } from '../../shared/documents';
import { AppIcon } from './AppIcon';
import { createHost } from './host';

/**
 * One document window: reads the file through the approved-path bridge, then mounts
 * the app's editor with a host that saves through the native dialogs. Apps whose
 * editor has not landed yet show the shared ribbon chrome with a notice.
 */
export function DocumentWindow({ kind, path }: { kind: DocumentKind; path?: string }) {
  const app = APPS[kind];
  const [file, setFile] = useState<OpenedFile>();
  const [error, setError] = useState<string>();
  const host = useMemo(() => createHost(window.workdeck, kind, path), [kind, path]);
  const loading = !!path && !file && !error;

  useEffect(() => {
    if (!path) {
      window.workdeck.setTitle(`${app.label}1 - Workdeck ${app.name}`);
      return;
    }
    window.workdeck
      .readFile(path)
      .then((opened) => {
        setFile(opened);
        window.workdeck.setTitle(`${opened.name} - Workdeck ${app.name}`);
      })
      .catch((e: unknown) => setError(e instanceof Error ? e.message : String(e)));
  }, [app, path]);

  if (error) {
    return (
      <div className={`doc-window doc-window--${kind}`}>
        <div className="doc-window__notice" role="alert">
          <AppIcon kind={kind} size={16} />
          <span>Workdeck could not open this file: {error}</span>
        </div>
      </div>
    );
  }
  if (loading) return <div className={`doc-window doc-window--${kind}`} aria-busy="true" />;

  if (kind === 'slides' || kind === 'writer') {
    const Editor = kind === 'slides' ? SlidesApp : WriterApp;
    return (
      <div className={`doc-window doc-window--${kind}`}>
        <div className="doc-window__chrome">
          <Editor file={file && { name: file.name, data: file.data }} host={host} />
        </div>
      </div>
    );
  }

  return (
    <div className={`doc-window doc-window--${kind}`}>
      <div className="doc-window__notice" role="status">
        <AppIcon kind={kind} size={16} />
        <span>
          Workdeck {app.name} is coming soon.
          {file && ` ${file.name} opened (${file.data.byteLength.toLocaleString()} bytes).`}
        </span>
      </div>
      <div className="doc-window__chrome">
        <UiDemo platform={host.platform} />
      </div>
    </div>
  );
}
