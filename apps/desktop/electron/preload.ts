/**
 * @file preload.ts
 * @description Sichere Preload-Brücke zwischen dem sandboxed Electron-Renderer (`apps/desktop/src`)
 * und den IPC-Handlern im Main-Prozess (`main.ts`).
 *
 * Aufgabe & Wichtigkeit:
 * - Da das Hauptfenster mit `contextIsolation: true`, `nodeIntegration: false` und `sandbox: true`
 *   läuft, besitzt das React-Frontend keinen direkten Zugriff auf Node.js, Dateisystem, COM oder Netzwerksockets.
 * - Diese Datei gibt über `contextBridge.exposeInMainWorld` exakt definierte API-Methoden unter
 *   `window.kontaktDesktop` frei und verhindert damit jede unkontrollierte Privilege Escalation.
 *
 * Modul-Zusammenhänge:
 * - Typdefinition im Frontend: `apps/desktop/src/env.d.ts` (`DesktopBridge`).
 * - Aufrufer im Frontend: `App.tsx`, `Header.tsx`, `UploadStep.tsx`, `OutlookConnectModal.tsx`,
 *   `SaveStep.tsx` (über `graphClient.ts`), `HistoryModal.tsx`, `fileProcessor.ts`, `historyStore.ts`.
 * - Gegenseite im Main-Prozess: Alle entsprechenden `ipcMain.handle`-Kanäle in `main.ts`.
 */

import { contextBridge, ipcRenderer } from 'electron';

/**
 * Gemeinsamer Typ für Status-Updates aus dem Auto-/GitHub-Updater (`updater.ts` -> `main.ts` -> `App.tsx` / `Header.tsx`).
 */
interface UpdateEventPayload {
  /** Aktuelle Update-Phase (`checking`, `available`, `up-to-date`, `downloading`, `installing`, `downloaded`, `restarting`, `error`). */
  status: string;
  /** Derzeit installierte Anwendungsversion. */
  currentVersion?: string;
  /** Gefundene oder heruntergeladene Zielversion. */
  version?: string;
  /** Optionale deutsche Status- oder Fehlermeldung für den Tooltip/Hinweis. */
  message?: string;
  /** Fortschritt in Prozent (0–100) für den sichtbaren Update-Balken. */
  progress?: number;
  /** Gibt an, ob ein Klick im Header unmittelbar die Installation/den Neustart anstoßen kann. */
  canInstallDirect?: boolean;
}

/**
 * Veröffentlicht die freigegebene Desktop-API unter `window.kontaktDesktop` im Renderer-Kontext.
 * Jede Methode bildet exakt einen zulässigen IPC-Kanal auf `main.ts` ab.
 */
contextBridge.exposeInMainWorld('kontaktDesktop', {
  /** Kennzeichnet für Frontend-Services (`graphClient.ts`, `fileProcessor.ts`), dass die App in Electron läuft. */
  isElectron: true,
  /** Betriebssystem-Kennung (`win32`, `darwin`, `linux`) z. B. für die Anzeige von Windows-Outlook-COM in `OutlookConnectModal.tsx`. */
  platform: process.platform,

  /** Startet den Microsoft-OAuth-2.0-PKCE-Login im Systembrowser über `main.ts` (`auth:microsoft-login`). */
  loginMicrosoft: (params: {
    clientId: string;
    tenantId?: string;
    loginHint?: string;
  }) => ipcRenderer.invoke('auth:microsoft-login', params),

  /** Erneuert ein abgelaufenes Microsoft-Access-Token still über das gespeicherte Refresh-Token (`auth:microsoft-refresh`). */
  refreshMicrosoftToken: (params: {
    clientId: string;
    tenantId?: string;
    refreshToken: string;
  }) => ipcRenderer.invoke('auth:microsoft-refresh', params),

  /** Lädt die OS-verschlüsselte Benutzersitzung beim App-Start (`session:load`). */
  loadSession: () => ipcRenderer.invoke('session:load'),

  /** Speichert die aktive Benutzersitzung dauerhaft und OS-verschlüsselt (`session:save`). */
  saveSession: (session: Record<string, unknown>) => ipcRenderer.invoke('session:save', session),

  /** Löscht die gespeicherte Benutzersitzung vollständig bei Klick auf „Abmelden“ (`session:clear`). */
  clearSession: () => ipcRenderer.invoke('session:clear'),

  /** Verifiziert E-Mail-Zugangsdaten lokal gegen den passenden SMTP-Server (`main.ts` -> `directEmail.ts`). */
  verifyEmailLogin: (params: {
    email: string;
    password: string;
    smtpHost?: string;
    smtpPort?: number;
  }) => ipcRenderer.invoke('auth:email-verify', params),

  /** Sendet eine Sammel-vCard direkt über das angemeldete SMTP-Postfach (`SaveStep.tsx` -> `graphClient.ts` -> `directEmail.ts`). */
  sendDirectSmtpVCard: (params: {
    creds: { email: string; password: string; smtpHost?: string; smtpPort?: number };
    to: string;
    contactCount: number;
    vcardContent: string;
    language?: 'de' | 'en';
  }) => ipcRenderer.invoke('mail:send-direct-smtp', params),

  /** Extrahiert Dokumentinhalte (.pdf, .docx, .odt, .pptx, .msg, .rtf, .html) lokal im Main-Process (`fileProcessor.ts` -> `documentExtractor.ts`). */
  extractDocument: (params: { fileName: string; bytes: Uint8Array | number[] }) =>
    ipcRenderer.invoke('file:extract-document', params),

  /** Liest Tabellen aus Microsoft Access (.accdb / .mdb) komplett offline im Main-Process aus (`fileProcessor.ts` -> `documentExtractor.ts`). */
  inspectAccdb: (params: { fileName: string; bytes: Uint8Array | number[]; password?: string }) =>
    ipcRenderer.invoke('file:inspect-accdb', params),

  /** Verbindet sich unter Windows via COM-Brücke (`localOutlook.ts`) mit klassischem Outlook Desktop. */
  localOutlookConnect: () => ipcRenderer.invoke('outlook:local-connect'),

  /** Listet vorhandene Kontaktordner im lokalen Windows Outlook auf (`graphClient.ts` -> `localOutlook.ts`). */
  localOutlookListFolders: () => ipcRenderer.invoke('outlook:local-list-folders'),

  /** Erstellt (oder findet) einen benutzerdefinierten Kontakt-Unterordner im lokalen Windows Outlook. */
  localOutlookCreateFolder: (displayName: string) =>
    ipcRenderer.invoke('outlook:local-create-folder', { displayName }),

  /** Lädt bestehende Kontakte aus dem lokalen Outlook für Dublettenprüfung und Smart-Merge (`graphClient.ts`). */
  localOutlookListContacts: () => ipcRenderer.invoke('outlook:local-list-contacts'),

  /** Synchronisiert erstellte/aktualisierte Kontakte in den gewählten lokalen Outlook-Ordner (`SaveStep.tsx` -> `graphClient.ts`). */
  localOutlookSync: (params: {
    folderId: string;
    items: Array<{
      action: 'create' | 'update';
      targetEntryId?: string;
      payload: Record<string, unknown>;
    }>;
  }) => ipcRenderer.invoke('outlook:local-sync', params),

  /** Macht einen lokalen Outlook-Sync per `HistoryModal.tsx` oder `SaveStep.tsx` wieder rückgängig. */
  localOutlookUndo: (params: {
    deleteIds: string[];
    restoreItems: Array<{ entryId: string; payload: Record<string, unknown> }>;
  }) => ipcRenderer.invoke('outlook:local-undo', params),

  /** Öffnet den Ordner-Auswahldialog und liest bis zu 100 unterstützte Kontaktdateien rekursiv ein (`UploadStep.tsx` -> `App.tsx`). */
  pickFolderFiles: () => ipcRenderer.invoke('file:pick-folder'),

  /** Speichert Textexporte (VCF, CSV, LDIF, JSON, Vorlagen) über einen nativen Speicherdialog (`graphClient.ts`, `UploadStep.tsx`, `HistoryModal.tsx`). */
  saveTextFile: (params: {
    defaultName: string;
    content: string;
    filterName: string;
    extension: string;
  }) => ipcRenderer.invoke('file:save-text', params),

  /** Speichert binäre Exporte (XLSX, ZIP-vCard-Archiv) über einen nativen Speicherdialog (`graphClient.ts`, `UploadStep.tsx`). */
  saveBinaryFile: (params: {
    defaultName: string;
    bytes: number[];
    filterName: string;
    extension: string;
  }) => ipcRenderer.invoke('file:save-binary', params),

  /** Erzeugt ein druckfertiges A4-PDF-Kontaktbuch über das versteckte Chromium-Druckfenster in `main.ts` (`graphClient.ts`). */
  printHtmlToPdf: (params: { defaultName: string; html: string }) =>
    ipcRenderer.invoke('file:print-html-to-pdf', params),

  /** Lädt die gespeicherte Import- und Undo-Historie aus dem Electron-Benutzerprofil (`historyStore.ts`). */
  loadHistory: () => ipcRenderer.invoke('history:load'),

  /** Speichert die aktuelle Import- und Undo-Historie dauerhaft im Electron-Benutzerprofil (`historyStore.ts`). */
  saveHistory: (entries: unknown[]) => ipcRenderer.invoke('history:save', entries),

  /** Fragt die installierte Anwendungsversion für die Header-Anzeige ab (`App.tsx` -> `Header.tsx`). */
  getAppVersion: () => ipcRenderer.invoke('app:get-version'),

  /** Löst eine manuelle Update-Prüfung im Main-Process aus (`App.tsx` -> `main.ts`). */
  checkForUpdates: () => ipcRenderer.invoke('update:check'),

  /** Stößt die Installation eines verfügbaren bzw. heruntergeladenen Updates an (`App.tsx` -> `main.ts`). */
  installUpdateNow: () => ipcRenderer.invoke('update:install'),

  /**
   * Abonniert Push-Ereignisse zum Update-Fortschritt (`update:status`) und liefert eine
   * Cleanup-Funktion zurück, damit React-`useEffect`-Hooks den Listener beim Unmount sauber abmelden.
   */
  onUpdateStatus: (callback: (payload: UpdateEventPayload) => void) => {
    // Listener-Wrapper, damit der interne IpcRendererEvent-Parameter verborgen bleibt und exakt diese Referenz entfernt werden kann
    const listener = (_event: Electron.IpcRendererEvent, payload: UpdateEventPayload) =>
      callback(payload);
    ipcRenderer.on('update:status', listener);
    return () => ipcRenderer.removeListener('update:status', listener);
  },
});

