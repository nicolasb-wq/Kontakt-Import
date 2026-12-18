/**
 * @file vite.config.ts
 * @description Vite-Build- und Entwicklungsserver-Konfiguration für den React-Renderer
 * der Anwendung `Kontakt-Import` (`apps/desktop/src`).
 * Verknüpft `index.html` und `src/main.tsx` mit React 19 sowie Tailwind CSS v4 und
 * sorgt mit `base: './'` dafür, dass das gebaute Bundle im paketierten Electron-Client
 * (`electron/main.ts`) über das `file://`-Protokoll fehlerfrei geladen werden kann.
 */

import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';
import tailwindcss from '@tailwindcss/vite';

/** Exportierte Vite-Konfiguration für lokalen Dev-Betrieb und Desktop-Produktionsbuild. */
export default defineConfig({
  // Aktiviert JSX/Fast-Refresh für React-Komponenten sowie Tailwind CSS v4 direkt im Bundler
  plugins: [react(), tailwindcss()],
  // Relative Asset-Pfade sind zwingend nötig, damit Electron die `dist/index.html` lokal per `loadFile` laden kann
  base: './',
  // Fester Dev-Port 5173, auf den das `dev`-Skript in `package.json` (`wait-on`) und `electron/main.ts` warten
  server: {
    port: 5173,
    strictPort: true,
  },
  // Ausgabeziel `dist/`, das `electron-builder` anschließend in die ausführbare Desktop-App verpackt
  build: {
    outDir: 'dist',
    emptyOutDir: true,
  },
});
