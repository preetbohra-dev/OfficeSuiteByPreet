import { StrictMode } from 'react';
import { createRoot } from 'react-dom/client';
import { targetFromSearch } from '../../shared/documents';
import { DocumentWindow } from './DocumentWindow';
import { Home } from './Home';
import { forwardMenuCommands } from './host';
import './styles.css';

const target = targetFromSearch(window.location.search);
document.documentElement.dataset.platform = window.workdeck.platform;
forwardMenuCommands(window.workdeck);

createRoot(document.getElementById('root')!).render(
  <StrictMode>
    {target.view === 'home' ? <Home /> : <DocumentWindow kind={target.view} path={target.path} />}
  </StrictMode>,
);
