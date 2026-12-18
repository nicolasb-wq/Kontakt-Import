/**
 * @file main.tsx
 * @description Einstiegspunkt des React-Renderers für `Kontakt-Import`.
 * Hängt die Wurzelkomponente `App` (`src/App.tsx`) in das `#root`-Element aus `index.html` ein
 * und lädt die globalen Tailwind-CSS-Regeln (`src/index.css`).
 */

import { StrictMode } from 'react';
import { createRoot } from 'react-dom/client';
import { App } from './App';
import './index.css';

// Initialisiert den React-19-Root im DOM-Container `#root` und aktiviert `StrictMode` für Entwicklungsprüfungen
createRoot(document.getElementById('root')!).render(
  <StrictMode>
    {/* Hauptkomponente des 3-Schritt-Assistenten rendern */}
    <App />
  </StrictMode>,
);
