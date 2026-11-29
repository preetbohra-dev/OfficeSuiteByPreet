import '@workdeck/ui/styles.css';
import { SheetsApp } from '@workdeck/sheets';
import '@workdeck/sheets/styles.css';
import { SlidesApp } from '@workdeck/slides';
import '@workdeck/slides/styles.css';
import { PdfApp } from '@workdeck/pdf';
import '@workdeck/pdf/styles.css';
import { WriterApp } from '@workdeck/writer';
import '@workdeck/writer/styles.css';
import { useEffect, useMemo, useState } from 'react';
import { APPS, type DocumentKind, type OpenedFile } from '../../shared/documents';
import { AppIcon } from './AppIcon';
import { createHost } from './host';

const EDITORS = { writer: WriterApp, sheets: SheetsApp, slides: SlidesApp, pdf: PdfApp };

/**
 * One document window: reads the file through the approved-path bridge, then mounts
 * the app's editor with a host that saves through the native dialogs.
 */
export function DocumentWindow({
  kind,
  path,
  recovered,
  version,
}: {
  kind: DocumentKind;
  path?: string;
  /** Id of an autosaved copy to open instead of a file. */
  recovered?: string;
  /** Id of an earlier version to open as an unsaved copy. */
  version?: string;
}) {
  const app = APPS[kind];
  const [file, setFile] = useState<OpenedFile>();
  const [error, setError] = useState<string>();
  const host = useMemo(
    () =>
      createHost(
        window.workdeck,
        kind,
        path,
        undefined,
        file && (recovered || version) ? file.name : undefined,
      ),
    [kind, path, recovered, version, file],
  );
  const loading = (!!path || !!recovered || !!version) && !file && !error;

  useEffect(() => {
    if (!path && !recovered && !version) {
      window.workdeck.setTitle(`${app.label}1 - Workdeck ${app.name}`);
      return;
    }
    (recovered
      ? window.workdeck.readRecovered(recovered)
      : version
        ? window.workdeck.readVersion(version)
        : window.workdeck.readFile(path!)
    )
      .then((opened) => {
        setFile(opened);
        window.workdeck.setTitle(`${opened.name} - Workdeck ${app.name}`);
      })
      .catch((e: unknown) => setError(e instanceof Error ? e.message : String(e)));
  }, [app, path, recovered, version]);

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

  const Editor = EDITORS[kind];
  return (
    <div className={`doc-window doc-window--${kind}`}>
      <div className="doc-window__chrome">
        <Editor file={file && { name: file.name, data: file.data }} host={host} />
      </div>
    </div>
  );
}
