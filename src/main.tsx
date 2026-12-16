import { StrictMode } from 'react';
import { createRoot } from 'react-dom/client';
import './styles/app.css';
import { App } from './App';

import { installMobileViewport } from './hooks/mobileViewport';

import { restoreLocalFonts } from './platform/localFonts';

const disposeViewport = installMobileViewport(document.getElementById('root')!);
import.meta.hot?.dispose(disposeViewport);

// Metadata only. Opening the first document must use the same fonts as later saves.
void restoreLocalFonts().then(() => createRoot(document.getElementById('root')!).render(
  <StrictMode>
    <App />
  </StrictMode>,
));
