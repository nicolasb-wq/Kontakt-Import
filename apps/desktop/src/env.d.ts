/**
 * @file env.d.ts
 * @description TypeScript-Deklaration der Electron-Preload-Brücke (`window.kontaktDesktop`)
 * für alle React-Komponenten und Frontend-Services in `apps/desktop/src`.
 * Spiegelt exakt die über `contextBridge.exposeInMainWorld` in `electron/preload.ts`
 * freigegebenen IPC-Kanäle wider, die im Electron-Main-Prozess (`electron/main.ts`)
 * ausgeführt werden (Auth, lokale Dokumenten-/Access-Auslese, Outlook-COM, Exporte, Verlauf, Updates).
 */

import type {
  ImportHistoryEntry,
  OutlookExistingContact,
  OutlookFolder,
} from '@kontakt-import/shared';

/**
 * Von `electron/preload.ts` bereitgestellte sichere IPC-Schnittstelle zum Electron-Main-Prozess.
 * Im reinen Webbrowser-/Preview-Modus ist `window.kontaktDesktop` nicht definiert (`undefined`),
 * sodass Services (`fileProcessor.ts`, `graphClient.ts`, `historyStore.ts`) automatisch auf Web-Fallbacks ausweichen.
 */
export interface DesktopBridge {
  /** Kennzeichnet, dass die App innerhalb der Electron-Desktop-Laufzeit ausgeführt wird. */
  isElectron: boolean;
  /** Betriebssystem-Plattformkennung (`win32`, `darwin`, `linux`) zur Steuerung plattformspezifischer UI-Hinweise. */
  platform: string;
  /** Öffnet den nativen Microsoft-OAuth-PKCE-Login im Systembrowser und liefert Access-/Refresh-Token zurück. */
  loginMicrosoft: (params: {
    clientId: string;
    tenantId?: string;
    loginHint?: string;
  }) => Promise<{ accessToken: string; refreshToken?: string; expiresIn: number }>;
  /** Erneuert ein abgelaufenes Microsoft-Access-Token still über das gespeicherte Refresh-Token. */
  refreshMicrosoftToken: (params: {
    clientId: string;
    tenantId?: string;
    refreshToken: string;
  }) => Promise<{ accessToken: string; refreshToken?: string; expiresIn: number }>;
  /** Lädt eine zuvor OS-verschlüsselt gespeicherte Benutzersitzung beim App-Start. */
  loadSession: () => Promise<Record<string, unknown> | null>;
  /** Speichert die aktive Benutzersitzung dauerhaft im OS-Tresor (`safeStorage`). */
  saveSession: (session: Record<string, unknown>) => Promise<{ saved: boolean; encrypted: boolean }>;
  /** Entfernt die gespeicherte Benutzersitzung beim Abmelden vollständig. */
  clearSession: () => Promise<{ cleared: boolean }>;
  /** Überprüft E-Mail-Zugangsdaten gegen den ermittelten oder angegebenen SMTP-Server. */
  verifyEmailLogin: (params: {
    email: string;
    password: string;
    smtpHost?: string;
    smtpPort?: number;
  }) => Promise<{ verified: boolean; host: string; port: number }>;
  /** Verschickt die erzeugten Kontakte als Sammel-vCard-Anhang direkt über den konfigurierten SMTP-Account. */
  sendDirectSmtpVCard: (params: {
    creds: { email: string; password: string; smtpHost?: string; smtpPort?: number };
    to: string;
    contactCount: number;
    vcardContent: string;
    language?: 'de' | 'en';
  }) => Promise<{ sent: boolean; message: string }>;
  /** Extrahiert im Main-Prozess offline Text aus Dokumenten wie PDF, DOCX, PPTX, ODT oder MSG. */
  extractDocument: (params: {
    fileName: string;
    bytes: Uint8Array | number[];
  }) => Promise<{ text: string; format?: string }>;
  /** Liest lokal Tabellen und Zeilen aus Microsoft-Access-Datenbanken (`.accdb` / `.mdb`) aus. */
  inspectAccdb: (params: {
    fileName: string;
    bytes: Uint8Array | number[];
    password?: string;
  }) => Promise<{ sheets: Array<{ name: string; rows: string[][] }> }>;
  /** Stellt unter Windows über COM/PowerShell eine direkte Verbindung zum klassischen Outlook Desktop her. */
  localOutlookConnect: () => Promise<{ userName: string; userEmail: string }>;
  /** Listet alle verfügbaren Kontaktordner des lokal installierten Windows Outlook auf. */
  localOutlookListFolders: () => Promise<OutlookFolder[]>;
  /** Legt einen neuen Kontaktordner im lokalen Windows Outlook an und gibt ihn zurück. */
  localOutlookCreateFolder: (displayName: string) => Promise<OutlookFolder>;
  /** Lädt alle bestehenden Kontakte aus dem lokalen Windows Outlook für die Duplikaterkennung. */
  localOutlookListContacts: () => Promise<OutlookExistingContact[]>;
  /** Schreibt neue und zusammengeführte Kontakte per Batch-COM-Aufruf direkt ins lokale Outlook. */
  localOutlookSync: (params: {
    folderId: string;
    items: Array<{
      action: 'create' | 'update';
      targetEntryId?: string;
      payload: Record<string, unknown>;
    }>;
  }) => Promise<Array<{ index: number; ok: boolean; entryId?: string; error?: string }>>;
  /** Macht zuvor über `localOutlookSync` angelegte oder geänderte Kontakte im lokalen Outlook rückgängig. */
  localOutlookUndo: (params: {
    deleteIds: string[];
    restoreItems: Array<{ entryId: string; payload: Record<string, unknown> }>;
  }) => Promise<{ deleted: number; restored: number; errors: string[] }>;
  /** Öffnet einen nativen Ordner-Auswahldialog und liest alle unterstützten Dateien darin als Byte-Arrays ein. */
  pickFolderFiles: () => Promise<
    Array<{ name: string; bytes: number[]; mimeType: string }>
  >;
  /** Speichert textbasierte Exportdateien (`.vcf`, `.csv`, `.ldif`) über einen nativen Speicherdialog. */
  saveTextFile: (params: {
    defaultName: string;
    content: string;
    filterName: string;
    extension: string;
  }) => Promise<{ saved: boolean; filePath?: string }>;
  /** Speichert binäre Exportdateien (`.xlsx`, `.zip`) über einen nativen Speicherdialog. */
  saveBinaryFile: (params: {
    defaultName: string;
    bytes: number[];
    filterName: string;
    extension: string;
  }) => Promise<{ saved: boolean; filePath?: string }>;
  /** Rendert HTML-Kontaktlisten in Electron unsichtbar und speichert sie direkt als PDF-Datei. */
  printHtmlToPdf: (params: {
    defaultName: string;
    html: string;
  }) => Promise<{ saved: boolean; filePath?: string }>;
  /** Lädt den persistent gespeicherten Import- und Undo-Verlauf aus der lokalen App-Datenablage. */
  loadHistory: () => Promise<ImportHistoryEntry[]>;
  /** Speichert den aktuellen Import- und Undo-Verlauf dauerhaft im Benutzerverzeichnis. */
  saveHistory: (entries: ImportHistoryEntry[]) => Promise<{ saved: boolean }>;
  /** Fragt die aktuelle Versionsnummer der paketierten Desktop-Anwendung aus dem Main-Prozess ab. */
  getAppVersion: () => Promise<string>;
  /** Prüft manuell (per `electron-updater` oder GitHub-Releases), ob eine neuere Version vorliegt. */
  checkForUpdates: () => Promise<{
    status: string;
    currentVersion?: string;
    version?: string;
    message?: string;
    progress?: number;
    canInstallDirect?: boolean;
  }>;
  /** Startet den Download bzw. die sofortige Installation eines gefundenen Updates inklusive App-Neustart. */
  installUpdateNow: () => Promise<{ started: boolean; message?: string }>;
  /**
   * Registriert einen Event-Listener für asynchrone Update-Statusmeldungen vom Main-Prozess
   * und gibt eine Cleanup-Funktion zum Abmelden (`removeListener`) zurück.
   */
  onUpdateStatus: (
    callback: (payload: {
      status: string;
      currentVersion?: string;
      version?: string;
      message?: string;
      progress?: number;
      canInstallDirect?: boolean;
    }) => void,
  ) => () => void;
}

/** Globale Erweiterung des Browser-`Window`-Objekts um die optionale Desktop-Brücke. */
declare global {
  interface Window {
    /** Wird ausschließlich von `electron/preload.ts` injiziert; im reinen Webbrowser `undefined`. */
    kontaktDesktop?: DesktopBridge;
  }
}
