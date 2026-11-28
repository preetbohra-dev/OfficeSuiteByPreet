import { useEffect, useState } from 'react';
import { APPS, type DocumentKind, type OpenedFile } from '../../shared/documents';
import { AppIcon } from './AppIcon';

/**
 * Placeholder document window until each app's editor lands. Proves the file round
 * trip: the file is read through the approved-path bridge and its size shown.
 */
export function DocumentWindow({ kind, path }: { kind: DocumentKind; path?: string }) {
  const app = APPS[kind];
  const [file, setFile] = useState<OpenedFile>();
  const [error, setError] = useState<string>();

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

  return (
    <div className={`doc-window doc-window--${kind}`}>
      <header className="doc-window__titlebar">
        <AppIcon kind={kind} size={20} />
        <span>{file?.name ?? (path ? 'Opening…' : `${app.label}1`)}</span>
      </header>
      <main className="doc-window__body">
        {error ? (
          <p role="alert">Workdeck could not open this file: {error}</p>
        ) : (
          <p>
            Workdeck {app.name} is coming soon.
            {file && ` ${file.name} opened (${file.data.byteLength.toLocaleString()} bytes).`}
          </p>
        )}
      </main>
    </div>
  );
}
