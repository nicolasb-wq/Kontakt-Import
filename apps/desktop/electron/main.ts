/**
 * @file main.ts
 * @description Zentraler Electron-Main-Prozess für die Desktop-Anwendung Kontakt-Import.
 *
 * Aufgabe & Wichtigkeit:
 * - Startet und schützt das Hauptfenster (`BrowserWindow`) mit Sandbox, `contextIsolation`
 *   und strikter Navigations-/Popup-Kontrolle gegen fremde Webinhalte.
 * - Stellt den lokalen OAuth-2.0-PKCE-Loopback-Server für die sichere Microsoft-365-Anmeldung bereit.
 * - Kapselt alle privilegierten Betriebssystem-, Dateisystem-, Outlook-COM-, SMTP-, Access-DB-,
 *   Dokumentextraktions-, PDF-Druck- und Auto-Update-Funktionen außerhalb des Renderers.
 *
 * Modul-Zusammenhänge:
 * - Die hier registrierten `ipcMain.handle`-Kanäle werden ausschließlich über `preload.ts`
 *   (`window.kontaktDesktop`) an das React-Frontend (`App.tsx`, `Header.tsx`, `UploadStep.tsx`,
 *   `SaveStep.tsx`, `HistoryModal.tsx`, `fileProcessor.ts`, `graphClient.ts`, `historyStore.ts`)
 *   freigegeben.
 * - Fachlogik wird an `updater.ts`, `directEmail.ts`, `localOutlook.ts` und `documentExtractor.ts`
 *   delegiert.
 */

import { app, BrowserWindow, dialog, ipcMain, shell } from 'electron';
import { autoUpdater } from 'electron-updater';
import crypto from 'node:crypto';
import fs from 'node:fs/promises';
import http from 'node:http';
import os from 'node:os';
import path from 'node:path';
import {
  sendDirectSmtpVCard,
  verifyEmailPasswordLogin,
  type EmailAccountCredentials,
} from './directEmail';
import { extractUniversalDocument, inspectAccessDatabase } from './documentExtractor';
import {
  connectLocalOutlook,
  createLocalOutlookFolder,
  listLocalOutlookContacts,
  listLocalOutlookFolders,
  syncLocalOutlookContacts,
  undoLocalOutlookSync,
  type LocalSyncRequestItem,
} from './localOutlook';
import {
  clearPersistedDesktopSession,
  loadPersistedDesktopSession,
  savePersistedDesktopSession,
  type PersistedDesktopSession,
} from './sessionStore';
import {
  checkForGitHubUpdate,
  compareSemver,
  getInstalledVersion,
  installGitHubUpdate,
  type UpdateStatusPayload,
} from './updater';

/** Fester lokaler Loopback-Port für den Microsoft-OAuth-Redirect (`http://localhost:45892/callback`). */
const OAUTH_PORT = 45892;
/** Vollständige Redirect-URI, die in der Azure-App-Registrierung hinterlegt sein muss. */
const REDIRECT_URI = `http://localhost:${OAUTH_PORT}/callback`;
/** Maximale Einzeldateigröße beim rekursiven Ordner-Import (50 MB Schutzgrenze gegen RAM-/IPC-Überlauf). */
const MAX_FOLDER_FILE_BYTES = 50 * 1024 * 1024;

/** Erlaubte Dateiendungen beim rekursiven Ordner-Import (`file:pick-folder`). */
const SUPPORTED_FOLDER_EXTS = new Set([
  '.xlsx',
  '.xls',
  '.xlsm',
  '.xlsb',
  '.ods',
  '.accdb',
  '.mdb',
  '.csv',
  '.tsv',
  '.vcf',
  '.vcard',
  '.ldif',
  '.json',
  '.xml',
  '.pdf',
  '.docx',
  '.odt',
  '.pptx',
  '.rtf',
  '.msg',
  '.eml',
  '.html',
  '.htm',
  '.txt',
  '.jpg',
  '.jpeg',
  '.png',
  '.webp',
]);

/** Referenz auf das aktuell aktive Hauptfenster der Desktop-Anwendung. */
let mainWindow: BrowserWindow | null = null;
/** Aktiver OAuth-Loopback-Server, um parallele Login-Kollisionen (`EADDRINUSE`) sauber zu schließen. */
let activeOAuthServer: http.Server | null = null;

/**
 * Ordnet einer Dateiendung beim rekursiven Ordner-Import den passenden MIME-Typ zu.
 * Wichtig, damit `App.tsx` aus den rohen IPC-Bytes korrekte Browser-`File`-Objekte
 * für `fileProcessor.ts` rekonstruieren kann.
 * @param ext Dateiendung mit führendem Punkt (z. B. `.pdf`).
 * @returns Zugehöriger MIME-Typ (Fallback: `application/octet-stream`).
 */
function getMimeType(ext: string): string {
  // Dateiendung case-insensitiv auf den passenden Standard-MIME-Typ abbilden
  switch (ext.toLowerCase()) {
    case '.jpg':
    case '.jpeg':
      return 'image/jpeg';
    case '.png':
      return 'image/png';
    case '.webp':
      return 'image/webp';
    case '.pdf':
      return 'application/pdf';
    case '.docx':
      return 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
    case '.xlsx':
      return 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    case '.csv':
      return 'text/csv';
    case '.vcf':
    case '.vcard':
      return 'text/vcard';
    default:
      return 'application/octet-stream';
  }
}

/**
 * Sendet den aktuellen Update-Status sicher über den Kanal `update:status` an das Renderer-Fenster.
 * Nutzt Optional Chaining, damit Statusmeldungen während des Beendens keine Fehler werfen.
 * @param payload Statusdaten für die Anzeige im Header (`Header.tsx` über `preload.ts` / `App.tsx`).
 */
function emitUpdateStatus(payload: UpdateStatusPayload): void {
  mainWindow?.webContents.send('update:status', payload);
}

/**
 * Initialisiert die automatische Update-Überwachung beim App-Start:
 * - Im gepackten Installer (`app.isPackaged`) über `electron-updater`
 * - Bei Source-/CLI-Installationen über den GitHub-Versionscheck in `updater.ts`.
 */
function setupAutoUpdater(): void {
  // Gepackte Desktop-Builds nutzen den nativen NSIS-/DMG-Auto-Updater
  if (app.isPackaged) {
    try {
      autoUpdater.autoDownload = true;
      autoUpdater.autoInstallOnAppQuit = true;

      // Im gepackten Modus lädt electron-updater zuerst im Hintergrund -> noch kein Sofort-Neustart erlauben
      autoUpdater.on('update-available', (info) => {
        emitUpdateStatus({
          status: 'available',
          currentVersion: getInstalledVersion(),
          version: info.version,
          canInstallDirect: false,
        });
      });
      // Explizites Event bei aktuellem Stand, damit der Prüf-Button im Header nicht hängen bleibt
      autoUpdater.on('update-not-available', (info) => {
        emitUpdateStatus({
          status: 'up-to-date',
          currentVersion: getInstalledVersion(),
          version: info?.version || getInstalledVersion(),
        });
      });
      // Fortschrittsmeldung beim Download neuer Installationspakete an das UI durchreichen
      autoUpdater.on('download-progress', (progress) => {
        // Nur gültige Prozentwerte runden, sonst sicher auf 0 % zurückfallen
        const pct = Number.isFinite(progress?.percent) ? Math.round(progress.percent) : 0;
        emitUpdateStatus({
          status: 'downloading',
          currentVersion: getInstalledVersion(),
          message: `Lade Update (${pct} %)…`,
          canInstallDirect: false,
        });
      });
      // Erst nach vollständigem Download ist Neustart + Installation bereit
      autoUpdater.on('update-downloaded', (info) => {
        emitUpdateStatus({
          status: 'downloaded',
          currentVersion: getInstalledVersion(),
          version: info.version,
          canInstallDirect: true,
        });
      });
      // Updater-Fehler (z. B. fehlendes Internet) als Status-Event melden statt stiller Abstürze
      autoUpdater.on('error', (err) => {
        emitUpdateStatus({
          status: 'error',
          currentVersion: getInstalledVersion(),
          message: err?.message || 'Update check failed',
        });
      });

      // Kurze Verzögerung, damit das UI erst vollständig rendert, bevor die Netzwerkanfrage startet
      setTimeout(() => {
        autoUpdater.checkForUpdates().catch(() => {});
      }, 4500);
      return;
    } catch {
      // Fallback auf GitHub-Check, falls electron-updater im lokalen Kontext nicht initialisierbar ist
    }
  }

  // Bei npx-/Quell-Installation nach 4 Sekunden automatisch gegen GitHub prüfen
  setTimeout(() => {
    checkForGitHubUpdate(emitUpdateStatus).catch(() => {});
  }, 4000);
}

/**
 * Erstellt das sicherheitsgehärtete Hauptfenster der Desktop-Anwendung mit aktiver Sandbox,
 * deaktivierter Node-Integration, blockierter Popup-Erzeugung und strenger Navigationskontrolle.
 * Lädt im Dev-Modus den Vite-Server und produktiv das gebaute `dist/index.html`.
 */
function createWindow(): void {
  mainWindow = new BrowserWindow({
    width: 1280,
    height: 860,
    minWidth: 960,
    minHeight: 640,
    title: 'Kontakt-Import',
    icon: path.join(__dirname, '../build/icon.png'),
    backgroundColor: '#f3f4f6',
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  });

  // Unerwünschte Popup-Fenster innerhalb von Electron blockieren; HTTP(S)-Links stattdessen im Systembrowser öffnen
  mainWindow.webContents.setWindowOpenHandler(({ url }) => {
    // Nur explizite HTTP-/HTTPS-URLs an den Standardbrowser übergeben (schützt vor file:// oder custom schemes)
    if (/^https?:\/\//i.test(url)) {
      shell.openExternal(url).catch(() => {});
    }
    return { action: 'deny' };
  });

  const devUrl =
    process.env.VITE_DEV_SERVER_URL ||
    (process.argv.includes('--dev') ? 'http://localhost:5173' : '');
  const expectedFileUrl = path.join(__dirname, '../dist/index.html');

  // Navigation auf fremde Webseiten oder lokale Fremddateien innerhalb des App-Fensters strikt unterbinden
  mainWindow.webContents.on('will-navigate', (event, targetUrl) => {
    try {
      const parsed = new URL(targetUrl);
      // Im Entwicklungsmodus ausschließlich die Origin des eigenen Vite-Dev-Servers zulassen
      if (devUrl) {
        const allowedDevOrigin = new URL(devUrl).origin;
        if (parsed.origin === allowedDevOrigin) return;
      }
      // Im Produktionsmodus exakt die eigene gebaute index.html als file://-Ziel erlauben
      if (parsed.protocol === 'file:' && path.resolve(decodeURIComponent(parsed.pathname)) === path.resolve(expectedFileUrl)) {
        return;
      }
      // Auf Windows enthält parsed.pathname ein führendes `/C:/...` -> Laufwerksbuchstaben vor dem Pfadvergleich normalisieren
      if (
        process.platform === 'win32' &&
        parsed.protocol === 'file:' &&
        path.resolve(decodeURIComponent(parsed.pathname.replace(/^\/([a-zA-Z]:)/, '$1'))) ===
          path.resolve(expectedFileUrl)
      ) {
        return;
      }
    } catch {
      // Ungültige URLs ebenfalls blockieren
    }
    event.preventDefault();
  });

  // Im Entwicklungsmodus bevorzugt den Vite-Dev-Server laden und bei Nichterreichbarkeit auf dist/index.html zurückfallen
  if (devUrl) {
    mainWindow.loadURL(devUrl).catch(() => {
      mainWindow?.loadFile(expectedFileUrl);
    });
  } else {
    mainWindow.loadFile(expectedFileUrl);
  }
}

// Nach Initialisierung von Electron Hauptfenster erstellen, Auto-Updater anwerfen und macOS-Reaktivierung behandeln
app.whenReady().then(() => {
  createWindow();
  setupAutoUpdater();

  // Unter macOS beim Klick auf das Dock-Icon ein neues Fenster öffnen, falls alle Fenster geschlossen wurden
  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
});

// Anwendung auf Windows/Linux vollständig beenden, sobald das letzte Fenster geschlossen ist (macOS bleibt im Dock aktiv)
app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});

/**
 * Kodiert ein Byte-Array URL-sicher nach Base64URL ohne abschließendes `=`-Padding.
 * Benötigt für PKCE `code_verifier`, `code_challenge` und CSRF-`state` im OAuth-2.0-Flow.
 * @param buf Zufallsbytes oder SHA-256-Digest.
 * @returns URL-sicherer Base64URL-String.
 */
function base64UrlEncode(buf: Buffer): string {
  return buf.toString('base64').replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}

/**
 * IPC-Handler `auth:microsoft-login` (aufgerufen über `preload.ts` -> `graphClient.ts`):
 * Führt den offiziellen Microsoft OAuth 2.0 Authorization-Code-Flow mit PKCE im Systembrowser durch
 * und empfängt den Autorisierungscode über einen temporären lokalen Loopback-HTTP-Server.
 * Schließt vorab eventuell hängende Loopback-Server, damit kein `EADDRINUSE` entsteht.
 */
ipcMain.handle(
  'auth:microsoft-login',
  async (
    _event,
    {
      clientId,
      tenantId = 'common',
      loginHint,
    }: { clientId: string; tenantId?: string; loginHint?: string },
  ) => {
    // Ohne gültige Azure-Client-ID ist kein Microsoft-OAuth-Flow möglich
    if (!clientId) {
      throw new Error('Keine Microsoft Client ID konfiguriert.');
    }

    // Leeren Tenant-String sicher auf 'common' zurückführen (für private & geschäftliche Microsoft-Konten)
    const safeTenantId = (tenantId ?? '').trim() || 'common';

    // Noch laufenden Loopback-Server eines abgebrochenen Login-Versuchs sofort beenden, um Port-Konflikte zu vermeiden
    if (activeOAuthServer) {
      try {
        activeOAuthServer.closeAllConnections?.();
        activeOAuthServer.close();
      } catch {
        // Ignorieren, falls bereits geschlossen
      }
      activeOAuthServer = null;
    }

    const codeVerifier = base64UrlEncode(crypto.randomBytes(32));
    const codeChallenge = base64UrlEncode(
      crypto.createHash('sha256').update(codeVerifier).digest(),
    );
    const state = base64UrlEncode(crypto.randomBytes(16));

    const scopes = ['openid', 'profile', 'email', 'offline_access', 'User.Read', 'Contacts.ReadWrite'];

    const authUrl = new URL(
      `https://login.microsoftonline.com/${encodeURIComponent(safeTenantId)}/oauth2/v2.0/authorize`,
    );
    authUrl.searchParams.set('client_id', clientId);
    authUrl.searchParams.set('response_type', 'code');
    authUrl.searchParams.set('redirect_uri', REDIRECT_URI);
    authUrl.searchParams.set('response_mode', 'query');
    authUrl.searchParams.set('scope', scopes.join(' '));
    authUrl.searchParams.set('state', state);
    authUrl.searchParams.set('code_challenge', codeChallenge);
    authUrl.searchParams.set('code_challenge_method', 'S256');
    // Optionale E-Mail-Vorbelegung (loginHint) an Microsoft übergeben, falls vom Nutzer eingetragen
    if (loginHint?.trim()) {
      authUrl.searchParams.set('login_hint', loginHint.trim());
    }

    // Auf den Callback des Systembrowsers warten und gleichzeitig Timeout- und Server-Cleanup verwalten
    const authCode = await new Promise<string>((resolve, reject) => {
      let settled = false;
      let timeoutHandle: ReturnType<typeof setTimeout> | null = null;

      /**
       * Beendet den temporären Loopback-Server deterministisch, löscht den Timeout-Timer
       * und gibt die globale Referenz `activeOAuthServer` wieder frei.
       * @param srv Zu schließende HTTP-Server-Instanz.
       */
      const cleanupServer = (srv: http.Server) => {
        // Laufenden Anmelde-Timeout abbrechen, damit kein verzögerter Reject mehr feuert
        if (timeoutHandle) {
          clearTimeout(timeoutHandle);
          timeoutHandle = null;
        }
        try {
          srv.closeAllConnections?.();
          srv.close();
        } catch {
          // Bereits beendet
        }
        // Globale Referenz nur zurücksetzen, wenn noch genau dieser Server aktiv registriert ist
        if (activeOAuthServer === srv) {
          activeOAuthServer = null;
        }
      };

      // Lokaler HTTP-Callback-Server für `http://127.0.0.1:45892/callback`
      const server = http.createServer((req, res) => {
        let parsedUrl: URL;
        // Eingehende Request-URL sicher parsen; fehlerhafte Requests sofort mit 400 abweisen
        try {
          parsedUrl = new URL(req.url ?? '/', `http://localhost:${OAUTH_PORT}`);
        } catch {
          res.writeHead(400, { Connection: 'close' });
          res.end('Bad request');
          return;
        }

        // Exakten Pfad `/callback` prüfen statt unscharfem Prefix-Vergleich (z. B. Browser-Favicon ignorieren)
        if (parsedUrl.pathname !== '/callback') {
          res.writeHead(404, { Connection: 'close' });
          res.end('Not found');
          return;
        }

        const code = parsedUrl.searchParams.get('code');
        const returnedState = parsedUrl.searchParams.get('state');
        const error =
          parsedUrl.searchParams.get('error_description') || parsedUrl.searchParams.get('error');

        res.writeHead(200, {
          'Content-Type': 'text/html; charset=utf-8',
          Connection: 'close',
        });

        // Bei OAuth-Fehler, fehlendem Code oder CSRF-State-Abweichung Anmeldung sauber abbrechen
        if (error || !code || returnedState !== state) {
          res.end(
            '<html><body style="font-family:Segoe UI,sans-serif;padding:40px;text-align:center;"><h2>Anmeldung abgebrochen</h2><p>Du kannst dieses Fenster schließen und zu Kontakt-Import zurückkehren.</p></body></html>',
          );
          // Promise nur einmalig auflösen/ablehnen
          if (!settled) {
            settled = true;
            cleanupServer(server);
            reject(new Error(error || 'Ungültige OAuth-Antwort von Microsoft.'));
          }
          return;
        }

        res.end(
          '<html><body style="font-family:Segoe UI,sans-serif;padding:40px;text-align:center;"><h2 style="color:#0078d4;">Erfolgreich mit Microsoft verbunden!</h2><p>Du kannst dieses Browserfenster schließen und zu Kontakt-Import zurückkehren.</p></body></html>',
        );
        // Autorisierungscode genau einmal an den Token-Austausch übergeben und App-Fenster fokussieren
        if (!settled) {
          settled = true;
          cleanupServer(server);
          mainWindow?.focus();
          resolve(code);
        }
      });

      activeOAuthServer = server;

      // Loopback-Server ausschließlich an localhost (127.0.0.1) binden und danach Login-URL im Systembrowser öffnen
      server.listen(OAUTH_PORT, '127.0.0.1', () => {
        shell.openExternal(authUrl.toString()).catch(() => {});
      });

      // Serverfehler (z. B. blockierter Port) sauber als abgelehntes Login-Promise melden
      server.on('error', (err) => {
        if (!settled) {
          settled = true;
          cleanupServer(server);
          reject(err);
        }
      });

      // Timeout nach 3 Minuten sauber aufräumen, damit keine offenen Ports im Hintergrund verbleiben
      timeoutHandle = setTimeout(() => {
        if (!settled) {
          settled = true;
          cleanupServer(server);
          reject(new Error('Zeitüberschreitung bei der Microsoft-Anmeldung.'));
        }
      }, 180_000);
    });

    const tokenUrl = `https://login.microsoftonline.com/${encodeURIComponent(safeTenantId)}/oauth2/v2.0/token`;
    const body = new URLSearchParams({
      client_id: clientId,
      grant_type: 'authorization_code',
      code: authCode,
      redirect_uri: REDIRECT_URI,
      code_verifier: codeVerifier,
      scope: scopes.join(' '),
    });

    const tokenRes = await fetch(tokenUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body,
      signal: AbortSignal.timeout(15000),
    });

    const tokenData = (await tokenRes.json()) as {
      access_token?: string;
      refresh_token?: string;
      expires_in?: number;
      error_description?: string;
    };

    // Fehlgeschlagenen Token-Austausch mit verständlicher Microsoft-Fehlermeldung abfangen
    if (!tokenRes.ok || !tokenData.access_token) {
      throw new Error(tokenData.error_description || 'Token-Austausch mit Microsoft fehlgeschlagen.');
    }

    return {
      accessToken: tokenData.access_token,
      refreshToken: tokenData.refresh_token,
      expiresIn: tokenData.expires_in ?? 3600,
    };
  },
);

/**
 * IPC-Handler `file:extract-document`:
 * Unsichtbare lokale Dokumentauslese (.pdf, .docx, .odt, .pptx, .msg, .eml, .rtf, .html, Text)
 * im Main-Process über `documentExtractor.ts`, aufgerufen durch `fileProcessor.ts` via `preload.ts`.
 */
ipcMain.handle(
  'file:extract-document',
  async (_event, { fileName, bytes }: { fileName: string; bytes: number[] | Uint8Array }) => {
    const buffer = Buffer.from(bytes);
    return await extractUniversalDocument(fileName, buffer);
  },
);

/**
 * IPC-Handler `file:inspect-accdb`:
 * Lokale Offline-Auslese für Microsoft Access (.accdb / .mdb) Datenbanktabellen über `documentExtractor.ts`,
 * inklusive optionalem Datenbankpasswort (aufgerufen durch `fileProcessor.ts` via `preload.ts`).
 */
ipcMain.handle(
  'file:inspect-accdb',
  async (
    _event,
    {
      fileName,
      bytes,
      password,
    }: { fileName: string; bytes: number[] | Uint8Array; password?: string },
  ) => {
    const buffer = Buffer.from(bytes);
    const sheets = await inspectAccessDatabase(fileName, buffer, password);
    return { sheets };
  },
);

/**
 * IPC-Handler `outlook:local-connect`:
 * Prüft unter Windows die COM-Verbindung zu lokal installiertem klassischem Outlook Desktop
 * (ohne Azure App Registration; aufgerufen von `graphClient.ts` über `preload.ts`).
 */
ipcMain.handle('outlook:local-connect', async () => {
  return await connectLocalOutlook();
});

/**
 * IPC-Handler `outlook:local-list-folders`:
 * Listet Standard- und Unter-Kontaktordner aus lokalem Windows Outlook über `localOutlook.ts`.
 */
ipcMain.handle('outlook:local-list-folders', async () => {
  return await listLocalOutlookFolders();
});

/**
 * IPC-Handler `outlook:local-create-folder`:
 * Legt einen neuen Kontakt-Unterordner im lokalen Windows Outlook an (oder gibt den vorhandenen zurück).
 */
ipcMain.handle('outlook:local-create-folder', async (_event, { displayName }: { displayName: string }) => {
  return await createLocalOutlookFolder(displayName);
});

/**
 * IPC-Handler `outlook:local-list-contacts`:
 * Liest bestehende Kontakte aus dem lokalen Windows Outlook für Dubletten-Abgleich und Smart-Merge.
 */
ipcMain.handle('outlook:local-list-contacts', async () => {
  return await listLocalOutlookContacts();
});

/**
 * IPC-Handler `outlook:local-sync`:
 * Überträgt vorbereitete Neuanlagen und Aktualisierungen an das lokale Windows Outlook (`SaveStep.tsx` -> `graphClient.ts`).
 */
ipcMain.handle(
  'outlook:local-sync',
  async (_event, params: { folderId: string; items: LocalSyncRequestItem[] }) => {
    return await syncLocalOutlookContacts(params);
  },
);

/**
 * IPC-Handler `outlook:local-undo`:
 * Macht einen vorangegangenen lokalen Outlook-Sync per `HistoryModal.tsx` / `SaveStep.tsx` rückgängig.
 */
ipcMain.handle(
  'outlook:local-undo',
  async (
    _event,
    params: {
      deleteIds: string[];
      restoreItems: Array<{ entryId: string; payload: Record<string, unknown> }>;
    },
  ) => {
    return await undoLocalOutlookSync(params);
  },
);

/**
 * IPC-Handler `file:pick-folder` (aufgerufen aus `UploadStep.tsx` / `App.tsx` via `preload.ts`):
 * Rekursiver Ordner-Import für bis zu 100 unterstützte Kontaktdateien.
 * Überspringt einzelne gesperrte, nicht lesbare oder über 50 MB große Dateien fehlertolerant,
 * damit ein einzelner Ausreißer nicht den gesamten Ordner-Import abbricht.
 */
ipcMain.handle('file:pick-folder', async () => {
  const result = await dialog.showOpenDialog({
    properties: ['openDirectory'],
  });
  // Bei Dialogabbruch durch den Benutzer direkt eine leere Dateiliste zurückgeben
  if (result.canceled || result.filePaths.length === 0) {
    return [];
  }

  const rootDir = result.filePaths[0];
  const collected: Array<{ name: string; bytes: number[]; mimeType: string }> = [];

  /**
   * Durchläuft ein Verzeichnis rekursiv bis zum Sicherheitslimit von 100 unterstützten Dateien.
   * @param dir Aktuell untersuchter Verzeichnispfad.
   */
  async function walk(dir: string): Promise<void> {
    // Rekursion sofort beenden, sobald das Sicherheitslimit von 100 Dateien erreicht wurde
    if (collected.length >= 100) return;
    let entries;
    try {
      entries = await fs.readdir(dir, { withFileTypes: true });
    } catch {
      // Unlesbare Unterordner überspringen, statt den gesamten Ordner-Import abzubrechen
      return;
    }
    // Verzeichniseinträge einzeln prüfen, Unterordner rekursiv betreten und gültige Dateien einlesen
    for (const entry of entries) {
      // Schleife abbrechen, sobald 100 Dateien eingesammelt wurden
      if (collected.length >= 100) break;
      const fullPath = path.join(dir, entry.name);
      // Unterordner rekursiv durchlaufen; reguläre Dateien anhand Endung und Größe filtern
      if (entry.isDirectory()) {
        await walk(fullPath);
      } else if (entry.isFile()) {
        const ext = path.extname(entry.name).toLowerCase();
        // Nicht unterstützte Dateiformate (z. B. Systemdateien, Bilder ohne Kontaktbezug) auslassen
        if (!SUPPORTED_FOLDER_EXTS.has(ext)) continue;
        try {
          const stat = await fs.stat(fullPath);
          // Schutz gegen extrem große Dateien (> 50 MB), die RAM oder Electron-IPC sprengen würden
          if (stat.size > MAX_FOLDER_FILE_BYTES) continue;
          const buf = await fs.readFile(fullPath);
          collected.push({
            name: path.relative(rootDir, fullPath) || entry.name,
            bytes: Array.from(buf),
            mimeType: getMimeType(ext),
          });
        } catch {
          // Gesperrte Einzeldatei (z. B. geöffnete Excel-Sperrdatei) sicher überspringen
        }
      }
    }
  }

  await walk(rootDir);
  return collected;
});

/**
 * IPC-Handler `file:save-text`:
 * Speichert reine Textexporte (z. B. VCF, CSV, LDIF, JSON, HTML-Vorlagen) per nativem Speicherdialog.
 * Genutzt von `graphClient.ts`, `UploadStep.tsx` und `HistoryModal.tsx`.
 */
ipcMain.handle(
  'file:save-text',
  async (
    _event,
    {
      defaultName,
      content,
      filterName,
      extension,
    }: { defaultName: string; content: string; filterName: string; extension: string },
  ) => {
    const result = await dialog.showSaveDialog({
      defaultPath: defaultName,
      filters: [{ name: filterName, extensions: [extension] }],
    });

    // Wenn der Benutzer den Speicherdialog abbricht, keinen Schreibvorgang ausführen
    if (result.canceled || !result.filePath) {
      return { saved: false };
    }

    await fs.writeFile(result.filePath, content, 'utf-8');
    return { saved: true, filePath: result.filePath };
  },
);

/**
 * IPC-Handler `file:save-binary`:
 * Speichert binäre Exporte (z. B. XLSX-Arbeitsmappen oder ZIP-vCard-Archive) per System-Speicherdialog.
 * Genutzt von `graphClient.ts` und `UploadStep.tsx`.
 */
ipcMain.handle(
  'file:save-binary',
  async (
    _event,
    {
      defaultName,
      bytes,
      filterName,
      extension,
    }: { defaultName: string; bytes: number[] | Uint8Array; filterName: string; extension: string },
  ) => {
    const result = await dialog.showSaveDialog({
      defaultPath: defaultName,
      filters: [{ name: filterName, extensions: [extension] }],
    });

    // Abbruch im Systemdialog sauber ohne Schreibzugriff zurückmelden
    if (result.canceled || !result.filePath) {
      return { saved: false };
    }

    await fs.writeFile(result.filePath, Buffer.from(bytes));
    return { saved: true, filePath: result.filePath };
  },
);

/**
 * IPC-Handler `file:print-html-to-pdf`:
 * Rendert ein HTML-Kontaktbuch über eine temporäre lokale Datei (umgeht das 2-MB-`data:`-URL-Limit
 * von Chromium und hält JavaScript + Sandbox deaktiviert) als druckfertiges A4-PDF (`graphClient.ts`).
 */
ipcMain.handle(
  'file:print-html-to-pdf',
  async (_event, { defaultName, html }: { defaultName: string; html: string }) => {
    const result = await dialog.showSaveDialog({
      defaultPath: defaultName,
      filters: [{ name: 'PDF Dokument', extensions: ['pdf'] }],
    });

    // Abgebrochenen PDF-Speicherdialog direkt beenden, ohne Temp-Dateien anzulegen
    if (result.canceled || !result.filePath) {
      return { saved: false };
    }

    const tempDir = await fs.mkdtemp(path.join(os.tmpdir(), 'ki-pdf-'));
    const tempHtmlPath = path.join(tempDir, 'print.html');

    // Unsichtbares Druckfenster ohne JavaScript zur sicheren PDF-Erzeugung anlegen
    const printWin = new BrowserWindow({
      show: false,
      webPreferences: {
        contextIsolation: true,
        nodeIntegration: false,
        sandbox: true,
        javascript: false,
      },
    });

    try {
      await fs.writeFile(tempHtmlPath, html, 'utf-8');
      await printWin.loadFile(tempHtmlPath);
      const pdfBuf = await printWin.webContents.printToPDF({
        printBackground: true,
        pageSize: 'A4',
      });
      await fs.writeFile(result.filePath, pdfBuf);
      return { saved: true, filePath: result.filePath };
    } finally {
      // Unsichtbares Druckfenster und temporäre HTML-Datei immer sauber entfernen
      printWin.destroy();
      await fs.rm(tempDir, { recursive: true, force: true }).catch(() => undefined);
    }
  },
);

/**
 * Liefert den Pfad zur lokalen Import-Verlaufsdatei (`import-history.json`) im Electron-Benutzerprofil.
 * @returns Absoluter Dateipfad im `userData`-Verzeichnis.
 */
function getHistoryFilePath(): string {
  return path.join(app.getPath('userData'), 'import-history.json');
}

/**
 * IPC-Handler `history:load`:
 * Lädt das lokale Import- und Undo-Protokoll von der Festplatte für `historyStore.ts`.
 * Gibt bei fehlender oder beschädigter Datei sicher ein leeres Array zurück.
 */
ipcMain.handle('history:load', async () => {
  try {
    const raw = await fs.readFile(getHistoryFilePath(), 'utf-8');
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    // Noch nicht vorhandene oder unlesbare Verlaufsdatei als leeren Verlauf behandeln
    return [];
  }
});

/**
 * IPC-Handler `history:save`:
 * Speichert das aktualisierte Import- und Undo-Protokoll dauerhaft im Electron-Benutzerprofil (`historyStore.ts`).
 */
ipcMain.handle('history:save', async (_event, entries: unknown[]) => {
  const filePath = getHistoryFilePath();
  await fs.mkdir(path.dirname(filePath), { recursive: true });
  await fs.writeFile(filePath, JSON.stringify(entries, null, 2), 'utf-8');
  return { saved: true };
});

/**
 * IPC-Handler `auth:email-verify`:
 * Direkte Anmeldung mit E-Mail & Passwort über `directEmail.ts` (lokale SMTP-Verifizierung;
 * Zugangsdaten verbleiben ausschließlich im RAM und werden nie auf Festplatte gespeichert).
 */
ipcMain.handle(
  'auth:email-verify',
  async (_event, creds: EmailAccountCredentials) => {
    return await verifyEmailPasswordLogin(creds);
  },
);

/**
 * IPC-Handler `mail:send-direct-smtp`:
 * Versendet die exportierte Sammel-vCard über das angemeldete SMTP-Postfach (`directEmail.ts`),
 * ausgelöst durch `SaveStep.tsx` -> `graphClient.ts`.
 */
ipcMain.handle(
  'mail:send-direct-smtp',
  async (
    _event,
    params: {
      creds: EmailAccountCredentials;
      to: string;
      contactCount: number;
      vcardContent: string;
      language?: 'de' | 'en';
    },
  ) => {
    return await sendDirectSmtpVCard(params);
  },
);

/**
 * IPC-Handler `app:get-version`:
 * Liefert die installierte Anwendungsversion über `updater.ts` an das Frontend (`App.tsx` / `Header.tsx`).
 */
ipcMain.handle('app:get-version', () => {
  return getInstalledVersion();
});

/**
 * IPC-Handler `update:check`:
 * Löst eine manuelle Update-Prüfung aus (`Header.tsx` -> `App.tsx`). Garantiert auch im gepackten
 * Modus einen klaren Rückgabe- und Event-Status, damit der Header-Button nie dauerhaft auf „Prüfe…“ stehen bleibt.
 */
ipcMain.handle('update:check', async () => {
  const currentVersion = getInstalledVersion();
  // Gepackte Builds fragen electron-updater direkt ab und senden deterministisch ein Abschlussevent
  if (app.isPackaged) {
    emitUpdateStatus({ status: 'checking', currentVersion });
    try {
      const result = await autoUpdater.checkForUpdates();
      const latestVersion = result?.updateInfo?.version?.trim();
      // Nur bei tatsächlich höherer SemVer-Version ein Update anbieten
      if (latestVersion && compareSemver(latestVersion, currentVersion) > 0) {
        const payload: UpdateStatusPayload = {
          status: 'available',
          currentVersion,
          version: latestVersion,
          canInstallDirect: false,
        };
        emitUpdateStatus(payload);
        return payload;
      }
      const upToDate: UpdateStatusPayload = {
        status: 'up-to-date',
        currentVersion,
        version: latestVersion || currentVersion,
      };
      emitUpdateStatus(upToDate);
      return upToDate;
    } catch (err) {
      const errPayload: UpdateStatusPayload = {
        status: 'error',
        currentVersion,
        message: err instanceof Error ? err.message : String(err),
      };
      emitUpdateStatus(errPayload);
      return errPayload;
    }
  }
  return await checkForGitHubUpdate(emitUpdateStatus);
});

/**
 * IPC-Handler `update:install`:
 * Startet die Installation eines verfügbaren bzw. heruntergeladenen Updates (`App.tsx` -> `Header.tsx`).
 */
ipcMain.handle('update:install', async () => {
  // Gepackte Builds installieren sofort beim Neustart über electron-updater; Source-Builds starten den GitHub-Updater
  if (app.isPackaged) {
    emitUpdateStatus({ status: 'installing', currentVersion: getInstalledVersion(), progress: 90 });
    autoUpdater.quitAndInstall(false, true);
    return { started: true };
  }
  return await installGitHubUpdate(emitUpdateStatus);
});

/**
 * IPC-Handler `auth:microsoft-refresh`:
 * Erneuert ein abgelaufenes Microsoft-Graph-Access-Token still über das gespeicherte `refresh_token`,
 * damit der Nutzer über App-Neustarts hinweg angemeldet bleibt.
 */
ipcMain.handle(
  'auth:microsoft-refresh',
  async (
    _event,
    {
      clientId,
      tenantId = 'common',
      refreshToken,
    }: { clientId: string; tenantId?: string; refreshToken: string },
  ) => {
    // Pflichtparameter für den Refresh-Flow prüfen
    if (!clientId || !refreshToken) {
      throw new Error('Client-ID oder Refresh-Token fehlt.');
    }
    const safeTenantId = (tenantId ?? '').trim() || 'common';
    const tokenUrl = `https://login.microsoftonline.com/${encodeURIComponent(safeTenantId)}/oauth2/v2.0/token`;
    const scopes = ['openid', 'profile', 'email', 'offline_access', 'User.Read', 'Contacts.ReadWrite'];
    const body = new URLSearchParams({
      client_id: clientId,
      grant_type: 'refresh_token',
      refresh_token: refreshToken,
      scope: scopes.join(' '),
    });

    const tokenRes = await fetch(tokenUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body,
      signal: AbortSignal.timeout(15000),
    });

    const tokenData = (await tokenRes.json()) as {
      access_token?: string;
      refresh_token?: string;
      expires_in?: number;
      error_description?: string;
    };

    // Fehlgeschlagene Token-Erneuerung sauber melden, damit der Client ggf. eine Neuanmeldung anbietet
    if (!tokenRes.ok || !tokenData.access_token) {
      throw new Error(tokenData.error_description || 'Token-Erneuerung fehlgeschlagen.');
    }

    return {
      accessToken: tokenData.access_token,
      refreshToken: tokenData.refresh_token || refreshToken,
      expiresIn: tokenData.expires_in ?? 3600,
    };
  },
);

/**
 * IPC-Handler `session:load`:
 * Lädt und entschlüsselt eine dauerhaft gespeicherte Benutzersitzung über `sessionStore.ts`.
 */
ipcMain.handle('session:load', async () => {
  return await loadPersistedDesktopSession();
});

/**
 * IPC-Handler `session:save`:
 * Speichert die aktuelle Benutzersitzung dauerhaft im OS-Tresor (`safeStorage`), bis „Abmelden“ geklickt wird.
 */
ipcMain.handle('session:save', async (_event, session: PersistedDesktopSession) => {
  return await savePersistedDesktopSession(session);
});

/**
 * IPC-Handler `session:clear`:
 * Löscht die gespeicherte Benutzersitzung rückstandslos bei Klick auf „Abmelden“.
 */
ipcMain.handle('session:clear', async () => {
  return await clearPersistedDesktopSession();
});


