/**
 * @file server.ts
 * @description Einstiegspunkt zum Starten des optionalen Express-Backend-Servers (`apps/backend`).
 *
 * Aufgabe & Wichtigkeit:
 * - Lädt als allererstes `dotenv/config`, damit alle Umgebungsvariablen (`PORT`, `AI_API_KEY`,
 *   `BACKEND_API_SECRET`, `RESEND_API_KEY`, `SMTP_HOST`, `CORS_ORIGIN`) bereits vor der
 *   App-Erstellung in `app.ts` und `aiExtractor.ts` zur Verfügung stehen.
 * - Startet den HTTP-Listener getrennt von `createApp()`, damit `app.test.ts` die Express-Instanz
 *   isoliert auf Port `0` ohne Portkonflikte testen kann.
 *
 * Modul-Zusammenhänge:
 * - Bezieht die konfigurierte Express-App aus `./app.js` (`createApp`).
 * - Bedient optionale Fallback- und KI-Anfragen des Frontends (`fileProcessor.ts`, `graphClient.ts`).
 */

import 'dotenv/config';
import { createApp } from './app.js';

/** Zielport des Backend-HTTP-Servers (über `PORT` konfigurierbar, Standard `4000`). */
const PORT = Number(process.env.PORT || 4000);
/** Vollständig konfigurierte Express-Anwendungsinstanz inklusive Middleware und Routen. */
const app = createApp();

// HTTP-Server auf dem gewählten Port starten und lokale Erreichbarkeit im Terminal protokollieren
app.listen(PORT, () => {
  console.log(`[Kontakt-Import Backend] läuft auf http://localhost:${PORT}`);
});

