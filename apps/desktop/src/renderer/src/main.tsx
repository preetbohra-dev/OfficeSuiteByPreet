import { StrictMode } from 'react';
import { createRoot } from 'react-dom/client';
import { setPdfWorker } from '@workdeck/pdf';
import pdfWorker from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import { targetFromSearch } from '../../shared/documents';
import { DocumentWindow } from './DocumentWindow';
import { loadDefaultFonts, registerOfficeFonts } from './fonts';
import { Home } from './Home';
import { NotesWindow } from './NotesWindow';
import { forwardMenuCommands } from './host';
import './styles.css';

const target = targetFromSearch(window.location.search);
document.documentElement.dataset.platform = window.workdeck.platform;
// Picks the app's accent colour from @workdeck/ui (Writer indigo, Sheets amber, Slides rose).
if (target.view !== 'home') document.documentElement.dataset.wdApp = target.view;
forwardMenuCommands(window.workdeck);
setPdfWorker(pdfWorker);
registerOfficeFonts();

// Documents lay out once the default fonts are ready, so page breaks are right from the start.
void (
  target.view === 'home' || target.view === 'notes' ? Promise.resolve() : loadDefaultFonts()
).then(() =>
  createRoot(document.getElementById('root')!).render(
    <StrictMode>
      {target.view === 'home' ? (
        <Home />
      ) : target.view === 'notes' ? (
        <NotesWindow />
      ) : (
        <DocumentWindow
          kind={target.view}
          path={target.path}
          recovered={target.recovered}
          version={target.version}
        />
      )}
    </StrictMode>,
  ),
);
