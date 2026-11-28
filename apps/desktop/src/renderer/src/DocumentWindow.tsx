import { UiDemo } from '@workdeck/ui';
import '@workdeck/ui/styles.css';
import { useEffect, useState } from 'react';
import { APPS, type DocumentKind, type OpenedFile } from '../../shared/documents';
import { AppIcon } from './AppIcon';

/**
 * Placeholder document window until each app's editor lands: the shared ribbon chrome
 * from @workdeck/ui, plus a notice that proves the file round trip (the file is read
 * through the approved-path bridge and its size shown).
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

  const platform = window.workdeck.platform === 'mac' ? 'mac' : 'windows';

  return (
    <div className={`doc-window doc-window--${kind}`}>
      <div className="doc-window__notice" role={error ? 'alert' : 'status'}>
        <AppIcon kind={kind} size={16} />
        {error ? (
          <span>Workdeck could not open this file: {error}</span>
        ) : (
          <span>
            Workdeck {app.name} is coming soon.
            {file && ` ${file.name} opened (${file.data.byteLength.toLocaleString()} bytes).`}
          </span>
        )}
      </div>
      <div className="doc-window__chrome">
        <UiDemo platform={platform} />
      </div>
    </div>
  );
}
