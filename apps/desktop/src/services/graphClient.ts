/**
 * @file graphClient.ts
 * @description Client-seitiger Synchronisations-, Abgleichs-, Undo- und Export-Layer.
 * Verbindet die Anwendung wahlweise mit Microsoft Graph (`live`), lokalem Windows Outlook COM
 * über Electron-IPC (`local-outlook`), direktem SMTP-vCard-Versand (`email-smtp`) oder dem
 * lokalen Demo-Konto (`demo`). Stellt außerdem alle lokalen Datei-Exporte (VCF, ZIP, CSV, XLSX,
 * LDIF, PDF) sowie das 1-Klick-Undo über gespeicherte Snapshots bereit.
 * Verknüpft `App.tsx`, `SaveStep.tsx`, `HistoryModal.tsx`, `OutlookConnectModal.tsx`,
 * `env.d.ts` (`window.kontaktDesktop`) und die Konverter aus `@kontakt-import/shared`.
 */

import {
  contactsToExcelBuffer,
  contactsToGoogleCsv,
  contactsToIndividualVCardZip,
  contactsToLdif,
  contactsToOutlookCsv,
  contactsToPrintableHtml,
  contactsToVCard,
  generateId,
  mergeContactWithOutlook,
  toGraphContactPayload,
  type Contact,
  type ImportHistoryEntry,
  type OutlookExistingContact,
  type OutlookFolder,
  type SyncProgress,
  type SyncReport,
  type SyncUndoRecord,
  type VCardVersion,
} from '@kontakt-import/shared';
import { BACKEND_URL } from './fileProcessor';

/** Zugangsdaten für den direkten SMTP-E-Mail-Versand (werden ausschließlich flüchtig im RAM gehalten). */
export interface EmailPasswordCredentials {
  /** Absender-/Anmelde-E-Mail-Adresse des Nutzers. */
  email: string;
  /** Passwort oder App-Passwort für die SMTP-Authentifizierung. */
  password: string;
  /** Optional manuell angegebener SMTP-Hostname (sonst automatische Erkennung im Main-Prozess). */
  smtpHost?: string;
  /** Optional manuell angegebener SMTP-Port (z. B. 465 oder 587). */
  smtpPort?: number;
}

/** Aktive Benutzersitzung für den Zielspeicher-Schritt (`SaveStep.tsx`) und die Duplikatprüfung (`App.tsx`). */
export interface MicrosoftSession {
  /** Verwendeter Verbindungsmodus zur Zielübertragung. */
  mode: 'live' | 'local-outlook' | 'email-smtp' | 'demo';
  /** OAuth-Bearer-Token für Microsoft Graph (nur im Modus `live`). */
  accessToken?: string;
  /** OAuth-Refresh-Token zur stillen Erneuerung nach App-Neustart (nur Modus `live`). */
  refreshToken?: string;
  /** Ablaufzeitpunkt (Unix ms) des aktuellen Access-Tokens (nur Modus `live`). */
  expiresAt?: number;
  /** Azure-Client-ID für die stille Token-Erneuerung (nur Modus `live`). */
  clientId?: string;
  /** Azure-Tenant-ID für die stille Token-Erneuerung (nur Modus `live`). */
  tenantId?: string;
  /** SMTP-Zugangsdaten für direkten vCard-E-Mail-Versand (nur im Modus `email-smtp`, OS-verschlüsselt gespeichert). */
  emailCredentials?: EmailPasswordCredentials;
  /** Anzeigename des verbundenen Kontos für die Kopfzeile (`Header.tsx`). */
  userName: string;
  /** E-Mail-Adresse oder Profilbezeichnung des verbundenen Kontos. */
  userEmail: string;
}

/** Persistierte Azure-App-Registrierungskonfiguration des Nutzers (Client-ID und Tenant-ID). */
export interface SavedMicrosoftConfig {
  /** Azure AD / Entra ID Application (Client) ID für PKCE-OAuth. */
  clientId: string;
  /** Mandanten-ID oder `'common'` für private & geschäftliche Microsoft-Konten. */
  tenantId: string;
}

/** `localStorage`-Schlüssel zur Speicherung der benutzerdefinierten Azure-App-Konfiguration. */
const MS_CONFIG_KEY = 'kontakt_import_microsoft_config_v1';
/** Basis-URL für alle REST-Aufrufe gegen Microsoft Graph v1.0. */
const GRAPH_BASE = 'https://graph.microsoft.com/v1.0';

/**
 * Prüft, ob ein Fehler durch einen bewussten Abbruch (`AbortController`) entstanden ist.
 * @param err Abgefangenes Fehlerobjekt.
 * @returns `true`, wenn der Vorgang explizit abgebrochen wurde.
 */
function isAbortError(err: unknown): boolean {
  return (
    (err instanceof DOMException && err.name === 'AbortError') ||
    (err instanceof Error && err.name === 'AbortError')
  );
}

/**
 * Wartet asynchron eine definierte Millisekundenzahl und bricht sofort ab, sobald `signal` ausgelöst wird.
 * Wichtig für Rate-Limit-Pausen und die Demo-Simulation, damit Stopp-Klicks verzögerungsfrei greifen.
 * @param ms Wartezeit in Millisekunden.
 * @param signal Optionales Abbruchsignal.
 */
function abortableDelay(ms: number, signal?: AbortSignal): Promise<void> {
  // Bereits abgebrochenes Signal sofort als `AbortError` ablehnen, ohne einen Timer anzulegen
  if (signal?.aborted) {
    return Promise.reject(new DOMException('Aborted', 'AbortError'));
  }
  return new Promise((resolve, reject) => {
    const timer = setTimeout(() => {
      signal?.removeEventListener('abort', onAbort);
      resolve();
    }, ms);
    const onAbort = () => {
      clearTimeout(timer);
      reject(new DOMException('Aborted', 'AbortError'));
    };
    signal?.addEventListener('abort', onAbort, { once: true });
  });
}

/**
 * Lädt gespeicherte Azure-Client-ID und Tenant-ID aus `localStorage` oder Vite-Umgebungsvariablen.
 * @returns Konfigurationsobjekt mit `clientId` und Standard-`tenantId` (`'common'`).
 */
export function getSavedMicrosoftConfig(): SavedMicrosoftConfig {
  const envClient = import.meta.env.VITE_MICROSOFT_CLIENT_ID?.trim() || '';
  const envTenant = import.meta.env.VITE_MICROSOFT_TENANT_ID?.trim() || 'common';
  // Zugriff auf `localStorage` absichern (kann in restriktiven Browser-Kontexten fehlschlagen)
  try {
    const raw = localStorage.getItem(MS_CONFIG_KEY);
    // Wenn der Nutzer bereits eine eigene Client-ID im UI gespeichert hat, bevorzugt diese nutzen
    if (raw) {
      const parsed = JSON.parse(raw) as Partial<SavedMicrosoftConfig>;
      return {
        clientId: (parsed.clientId ?? '').trim() || envClient,
        tenantId: (parsed.tenantId ?? '').trim() || envTenant || 'common',
      };
    }
  } catch {
    // localStorage ist optional; bei Fehler auf Env-Defaults zurückfallen
  }
  return { clientId: envClient, tenantId: envTenant };
}

/**
 * Speichert Azure-Client-ID und Tenant-ID benutzerfreundlich im `localStorage`.
 * @param config Zu persistierende Azure-App-ID und Tenant-ID.
 */
export function saveMicrosoftConfig(config: SavedMicrosoftConfig): void {
  // Schreibfehler bei gesperrtem Speicher still abfangen, da der aktuelle Login trotzdem funktioniert
  try {
    localStorage.setItem(
      MS_CONFIG_KEY,
      JSON.stringify({
        clientId: config.clientId.trim(),
        tenantId: config.tenantId.trim() || 'common',
      }),
    );
  } catch {
    // localStorage optional
  }
}

/**
 * Führt einen authentifizierten Request gegen Microsoft Graph aus.
 * Beachtet HTTP `429` / `503` samt `Retry-After`-Header (max. 2 Wiederholungen)
 * und validiert absolute `@odata.nextLink`-URLs streng gegen `https://graph.microsoft.com/`.
 * @param accessToken Gültiges OAuth-Bearer-Token des Nutzers.
 * @param pathOrNextLink Relativer Graph-Endpunkt oder vollständiger `@odata.nextLink`.
 * @param init Optionale Fetch-Parameter (Methode, Body, `AbortSignal`).
 * @returns Geparstes JSON-Ergebnis oder `{}` bei HTTP `204 No Content`.
 */
async function graphFetch<T>(
  accessToken: string,
  pathOrNextLink: string,
  init?: RequestInit,
): Promise<T> {
  // Relative Pfade mit `GRAPH_BASE` verknüpfen; Paginierungslinks (`@odata.nextLink`) sind bereits absolut
  const url = pathOrNextLink.startsWith('http')
    ? pathOrNextLink
    : `${GRAPH_BASE}${pathOrNextLink}`;

  // Sicherheitsprüfung: Bearer-Token niemals an unerwartete Dritt-Hosts aus einem manipulierten nextLink senden
  if (!url.startsWith('https://graph.microsoft.com/')) {
    throw new Error('Ungültige Microsoft Graph Ziel-URL.');
  }

  // Bis zu 2 automatische Retries bei Microsoft Graph Rate-Limiting (HTTP 429) oder vorübergehender Überlast (503)
  for (let attempt = 0; attempt <= 2; attempt++) {
    const res = await fetch(url, {
      ...init,
      headers: {
        Authorization: `Bearer ${accessToken}`,
        'Content-Type': 'application/json',
        ...(init?.headers ?? {}),
      },
    });

    // Bei Rate-Limit oder Service Unavailable gemäß `Retry-After`-Header pausieren und erneut versuchen
    if ((res.status === 429 || res.status === 503) && attempt < 2) {
      const retryAfterSec = Number.parseFloat(res.headers.get('Retry-After') || '');
      const waitMs = Number.isFinite(retryAfterSec)
        ? Math.min(Math.max(retryAfterSec * 1000, 500), 15000)
        : 1500 * (attempt + 1);
      await abortableDelay(waitMs, init?.signal ?? undefined);
      continue;
    }

    // Alle anderen HTTP-Fehler mit gekürztem Servertext für verständliche Fehlermeldungen werfen
    if (!res.ok) {
      const body = await res.text();
      throw new Error(`Microsoft Graph Fehler (${res.status}): ${body.slice(0, 200)}`);
    }

    // DELETE- oder leere Antworten (HTTP 204) enthalten keinen JSON-Body
    if (res.status === 204) return {} as T;
    return (await res.json()) as T;
  }

  throw new Error('Microsoft Graph Limit überschritten (429). Bitte kurz warten und erneut versuchen.');
}

/**
 * Authentifiziert den Nutzer per Microsoft OAuth PKCE über Electron und lädt Basis-Profildaten.
 * @param overrideClientId Optionale benutzerdefinierte Azure-Client-ID aus dem Anmelde-Dialog.
 * @param overrideTenantId Optionale Tenant-ID (Standard: `'common'`).
 * @param loginHint Optionale vorausgefüllte E-Mail-Adresse für die Microsoft-Anmeldung.
 * @returns Aktive `live`-Sitzung mit Access-Token und Benutzerprofil.
 */
export async function loginWithMicrosoft(
  overrideClientId?: string,
  overrideTenantId?: string,
  loginHint?: string,
): Promise<MicrosoftSession> {
  const saved = getSavedMicrosoftConfig();
  const clientId = overrideClientId?.trim() || saved.clientId;
  const tenantId = overrideTenantId?.trim() || saved.tenantId || 'common';

  // Ohne konfigurierte Azure-App-ID ist kein OAuth-PKCE-Flow möglich
  if (!clientId) {
    throw new Error(
      'Keine Microsoft Client-ID hinterlegt. Bitte trage deine Azure App Client-ID im Anmelde-Dialog ein oder verbinde direkt dein lokales Windows Outlook.',
    );
  }

  // OAuth-Loopback-Server läuft ausschließlich im Electron-Main-Prozess
  if (!window.kontaktDesktop?.loginMicrosoft) {
    throw new Error(
      'Der native Microsoft-OAuth-Login läuft in der Desktop-App (Electron). Im Browser-Preview nutze bitte den Demo-Modus.',
    );
  }

  saveMicrosoftConfig({ clientId, tenantId });

  const { accessToken, refreshToken, expiresIn } = await window.kontaktDesktop.loginMicrosoft({
    clientId,
    tenantId,
    loginHint: loginHint?.trim() || undefined,
  });
  const me = await graphFetch<{ displayName?: string; mail?: string; userPrincipalName?: string }>(
    accessToken,
    '/me?$select=displayName,mail,userPrincipalName',
  );

  return {
    mode: 'live',
    accessToken,
    refreshToken,
    expiresAt: Date.now() + Math.max(300, (expiresIn ?? 3600) - 120) * 1000,
    clientId,
    tenantId,
    userName: me.displayName || 'Microsoft Nutzer',
    userEmail: me.mail || me.userPrincipalName || '',
  };
}

/**
 * Verifiziert klassische E-Mail-Zugangsdaten über den Electron-SMTP-Client und legt
 * eine `email-smtp`-Sitzung an (wird über Electron `safeStorage` OS-verschlüsselt gemerkt).
 * @param creds E-Mail, Passwort und optionale manuelle SMTP-Host/Port-Angaben.
 * @returns Sitzungsobjekt für den direkten vCard-E-Mail-Versand in `SaveStep.tsx`.
 */
export async function loginWithEmailPassword(
  creds: EmailPasswordCredentials,
): Promise<MicrosoftSession> {
  // Direkte SMTP-Verbindungen über Sockets funktionieren nur über Electron-IPC, nicht im Browser
  if (!window.kontaktDesktop?.verifyEmailLogin) {
    throw new Error(
      'Die direkte E-Mail-Anmeldung läuft in der Desktop-App (Electron).',
    );
  }
  const cleanEmail = creds.email.trim();
  const verified = await window.kontaktDesktop.verifyEmailLogin({
    email: cleanEmail,
    password: creds.password,
    smtpHost: creds.smtpHost?.trim() || undefined,
    smtpPort: creds.smtpPort,
  });
  return {
    mode: 'email-smtp',
    emailCredentials: {
      email: cleanEmail,
      password: creds.password,
      smtpHost: verified.host,
      smtpPort: verified.port,
    },
    userName: cleanEmail,
    userEmail: cleanEmail,
  };
}

/**
 * Stellt unter Windows eine direkte Verbindung zum lokal installierten klassischen Outlook Desktop her.
 * @returns Sitzung im Modus `'local-outlook'` mit ausgelesenem Profilnamen und Kontonamen.
 */
export async function connectLocalWindowsOutlook(): Promise<MicrosoftSession> {
  // Lokale Outlook-COM-Brücke steht ausschließlich unter Windows in Electron bereit
  if (!window.kontaktDesktop?.localOutlookConnect) {
    throw new Error(
      'Die lokale Outlook-Direktverbindung funktioniert nur in der Windows Desktop-App.',
    );
  }
  const info = await window.kontaktDesktop.localOutlookConnect();
  return {
    mode: 'local-outlook',
    userName: info.userName || 'Lokales Outlook',
    userEmail: info.userEmail || 'Windows Outlook Desktop',
  };
}

/**
 * Erzeugt eine lokale Demo-Sitzung, mit der der gesamte Ablauf ohne echtes Outlook-Konto getestet werden kann.
 * @returns Demo-Sitzungsobjekt mit Beispiel-Benutzerdaten.
 */
export function createDemoSession(): MicrosoftSession {
  return {
    mode: 'demo',
    userName: 'Max Demo (Outlook 365)',
    userEmail: 'max.demo@outlook.de',
  };
}

/**
 * Speichert eine aktive Sitzung dauerhaft im OS-Tresor (`safeStorage`), damit der Nutzer
 * auch nach dem Schließen und Neustarten der App angemeldet bleibt.
 * @param session Zu speichernde Sitzung.
 */
export async function savePersistedSession(session: MicrosoftSession): Promise<void> {
  // Nur in der Electron-Desktop-App steht der OS-Tresor zur Verfügung
  if (!window.kontaktDesktop?.saveSession) return;
  try {
    await window.kontaktDesktop.saveSession(session as unknown as Record<string, unknown>);
  } catch {
    // Speicherfehler sollen den laufenden Login niemals blockieren
  }
}

/**
 * Löscht eine dauerhaft gespeicherte Sitzung vollständig (bei aktivem Klick auf „Abmelden“).
 */
export async function clearPersistedSession(): Promise<void> {
  if (!window.kontaktDesktop?.clearSession) return;
  try {
    await window.kontaktDesktop.clearSession();
  } catch {
    // Löschfehler still abfangen
  }
}

/**
 * Stellt beim App-Start eine zuvor gespeicherte Benutzersitzung automatisch wieder her.
 * Erneuert abgelaufene Microsoft-OAuth-Tokens still über `refreshToken` und prüft bei
 * lokalem Windows Outlook die COM-Verbindung im Hintergrund.
 * @returns Wiederhergestellte, sofort einsatzbereite `MicrosoftSession` oder `null`.
 */
export async function restorePersistedSession(): Promise<MicrosoftSession | null> {
  if (!window.kontaktDesktop?.loadSession) return null;
  try {
    const raw = await window.kontaktDesktop.loadSession();
    if (!raw || typeof raw !== 'object') return null;
    const saved = raw as unknown as MicrosoftSession;
    // Ungültige Einträge ohne Modus oder Kontonamen ignorieren
    if (!saved.mode || !saved.userName) return null;

    // Microsoft-Graph-Sitzung: abgelaufenes Access-Token still über Refresh-Token erneuern
    if (saved.mode === 'live') {
      const needsRefresh = !saved.accessToken || !saved.expiresAt || Date.now() >= saved.expiresAt;
      if (needsRefresh) {
        if (!saved.refreshToken || !saved.clientId || !window.kontaktDesktop.refreshMicrosoftToken) {
          return null;
        }
        const refreshed = await window.kontaktDesktop.refreshMicrosoftToken({
          clientId: saved.clientId,
          tenantId: saved.tenantId || 'common',
          refreshToken: saved.refreshToken,
        });
        const updated: MicrosoftSession = {
          ...saved,
          accessToken: refreshed.accessToken,
          refreshToken: refreshed.refreshToken || saved.refreshToken,
          expiresAt: Date.now() + Math.max(300, (refreshed.expiresIn ?? 3600) - 120) * 1000,
        };
        await savePersistedSession(updated);
        return updated;
      }
      return saved;
    }

    // Lokales Windows Outlook: still prüfen, ob Outlook weiter erreichbar ist
    if (saved.mode === 'local-outlook') {
      if (!window.kontaktDesktop.localOutlookConnect) return null;
      try {
        const info = await window.kontaktDesktop.localOutlookConnect();
        return {
          mode: 'local-outlook',
          userName: info.userName || saved.userName,
          userEmail: info.userEmail || saved.userEmail,
        };
      } catch {
        // Auch wenn Outlook gerade noch startet, gespeicherte Verbindung erhalten (beim Sync wird erneut verbunden)
        return saved;
      }
    }

    // E-Mail-/Passwort-Sitzung (OS-verschlüsselt aus safeStorage entschlüsselt) oder Demo-Modus direkt zurückgeben
    if (saved.mode === 'email-smtp' && !saved.emailCredentials?.password) {
      return null;
    }
    return saved;
  } catch {
    return null;
  }
}

/**
 * Lädt verfügbare Kontaktordner passend zum jeweiligen Sitzungsmodus.
 * @param session Aktive Benutzersitzung.
 * @returns Liste von Zielordnern inklusive Standard-Kontakteordner.
 */
export async function fetchOutlookFolders(session: MicrosoftSession): Promise<OutlookFolder[]> {
  // Bei reinem E-Mail-Versand gibt es nur einen virtuellen Standardeintrag
  if (session.mode === 'email-smtp') {
    return [{ id: 'default', displayName: 'E-Mail-Versand (.vcf)', isDefault: true }];
  }

  // Bei lokalem Windows Outlook die echten MAPI-Kontaktordner über PowerShell/COM abrufen
  if (session.mode === 'local-outlook') {
    if (!window.kontaktDesktop?.localOutlookListFolders) {
      throw new Error('Lokale Outlook-Brücke nicht verfügbar.');
    }
    return await window.kontaktDesktop.localOutlookListFolders();
  }

  // Im Demo-Modus oder ohne Token statische Beispielordner zurückliefern
  if (session.mode === 'demo' || !session.accessToken) {
    return [
      { id: 'default', displayName: 'Kontakte (Standardordner)', isDefault: true },
      { id: 'demo-clients', displayName: 'Kunden & Partner' },
      { id: 'demo-events', displayName: 'Messekontakte' },
    ];
  }

  const data = await graphFetch<{ value?: Array<{ id: string; displayName: string }> }>(
    session.accessToken,
    '/me/contactFolders?$top=50',
  );

  // Den Hauptordner (`default`) immer vorangestellt lassen und weitere Unterordner aus Graph mappen
  return [
    { id: 'default', displayName: 'Kontakte (Standardordner)', isDefault: true },
    ...(data.value ?? []).map((f) => ({ id: f.id, displayName: f.displayName })),
  ];
}

/**
 * Legt einen neuen Kontaktordner in Outlook (lokal, Demo oder Microsoft Graph) an.
 * @param session Aktive Benutzersitzung.
 * @param displayName Gewünschter Anzeigename des neuen Ordners.
 * @returns Der neu angelegte Ordner inklusive ID.
 */
export async function createOutlookFolder(
  session: MicrosoftSession,
  displayName: string,
): Promise<OutlookFolder> {
  const cleanName = displayName.trim();
  // Leere Ordnernamen sofort ablehnen, um Graph-/COM-Fehler zu vermeiden
  if (!cleanName) throw new Error('Ordnername darf nicht leer sein.');

  // Ordneranlage im lokal installierten Windows Outlook ausführen
  if (session.mode === 'local-outlook') {
    if (!window.kontaktDesktop?.localOutlookCreateFolder) {
      throw new Error('Lokale Outlook-Brücke nicht verfügbar.');
    }
    return await window.kontaktDesktop.localOutlookCreateFolder(cleanName);
  }

  // Im Demo-Modus einen temporären virtuellen Ordner zurückgeben
  if (session.mode === 'demo' || !session.accessToken) {
    return {
      id: `demo-folder-${Date.now()}`,
      displayName: cleanName,
    };
  }

  const created = await graphFetch<{ id: string; displayName: string }>(
    session.accessToken,
    '/me/contactFolders',
    {
      method: 'POST',
      body: JSON.stringify({ displayName: cleanName }),
    },
  );
  return { id: created.id, displayName: created.displayName };
}

/**
 * Lädt alle vorhandenen Kontakte aus Outlook für den Duplikat- und Smart-Merge-Abgleich.
 * @param session Aktive Benutzersitzung.
 * @returns Liste bereits gespeicherter Outlook-Kontakte.
 */
export async function fetchExistingOutlookContacts(
  session: MicrosoftSession,
): Promise<OutlookExistingContact[]> {
  // Im reinen SMTP-Versandmodus gibt es keinen Zugriff auf ein Outlook-Adressbuch
  if (session.mode === 'email-smtp') {
    return [];
  }

  // Kontakte direkt aus dem lokalen Windows Outlook per COM abfragen
  if (session.mode === 'local-outlook') {
    if (!window.kontaktDesktop?.localOutlookListContacts) {
      return [];
    }
    return await window.kontaktDesktop.localOutlookListContacts();
  }

  // Im Demo-Modus einen repräsentativen Bestandskontakt für Merge-Tests bereitstellen
  if (session.mode === 'demo' || !session.accessToken) {
    return [
      {
        id: 'outlook-demo-anna',
        title: 'Dr.',
        displayName: 'Dr. Anna Weber',
        givenName: 'Anna',
        surname: 'Weber',
        companyName: 'Nordwind Solutions GmbH',
        department: 'Geschäftsführung',
        emailAddresses: [{ address: 'anna.weber@nordwind.de' }],
        mobilePhone: '+49 170 4455661',
        businessAddress: {
          street: 'Elbchaussee 42',
          postalCode: '22765',
          city: 'Hamburg',
          countryOrRegion: 'Deutschland',
        },
        personalNotes: 'Bestandskontakt im Demo-Outlook-Konto',
        categories: ['Bestand'],
      },
    ];
  }

  const all: OutlookExistingContact[] = [];
  let nextPath: string | null =
    '/me/contacts?$top=200&$select=id,title,displayName,givenName,middleName,surname,nickName,companyName,department,jobTitle,profession,officeLocation,spouseName,emailAddresses,mobilePhone,businessPhones,homePhones,businessAddress,homeAddress,otherAddress,businessHomePage,birthday,personalNotes,categories';

  /** Erwartetes Antwortformat einer paginierten Microsoft-Graph-Kontaktabfrage. */
  interface GraphContactsPage {
    value?: OutlookExistingContact[];
    '@odata.nextLink'?: string;
  }

  // Bis zu 50 Seiten (10.000 Kontakte) vollständig laden und bei API-Fehlern explizit abbrechen
  for (let page = 0; page < 50 && nextPath; page++) {
    const data: GraphContactsPage = await graphFetch<GraphContactsPage>(
      session.accessToken,
      nextPath,
    );
    // Empfangene Seitenergebnisse anhängen und zum nächsten Paginierungs-Link weitergehen
    if (data.value) all.push(...data.value);
    nextPath = data['@odata.nextLink'] ?? null;
  }

  return all;
}

/**
 * Synchronisiert alle ausgewählten Kontakte in den gewünschten Outlook-Zielordner
 * (per Smart-Merge bei bekannten Outlook-Duplikaten, Neuanlage oder Überspringen)
 * und erstellt parallel einen vollständigen Verlaufseintrag inklusive Undo-Snapshots und vCard-Backup.
 * @param params Sitzung, Kontakte, Bestandskontakte, Zielordner, Zusatzkategorien, Abbruchsignal & Fortschritt.
 * @returns Zusammenfassender Sync-Bericht (`report`) und persistierbarer Verlaufseintrag (`historyEntry`).
 */
export async function syncContactsToOutlook(params: {
  session: MicrosoftSession;
  contacts: Contact[];
  outlookContacts: OutlookExistingContact[];
  folderId: string;
  folderName: string;
  extraCategories: string[];
  signal?: AbortSignal;
  onProgress?: (progress: SyncProgress) => void;
}): Promise<{ report: SyncReport; historyEntry: ImportHistoryEntry }> {
  const {
    session,
    contacts,
    outlookContacts,
    folderId,
    folderName,
    extraCategories,
    signal,
    onProgress,
  } = params;

  // Im E-Mail-SMTP-Modus gibt es keine direkte Ordner-Sync; der Nutzer soll per E-Mail versenden
  if (session.mode === 'email-smtp') {
    throw new Error(
      'Für die direkte Outlook-Ordner-Synchronisierung melde dich bitte per Microsoft-Button oder lokalem Windows Outlook an. Mit E-Mail & Passwort kannst du die Kontakte direkt als Sammel-vCard per E-Mail senden.',
    );
  }

  // Nur aktiv angehakte Kontakte in den Sync aufnehmen
  const selected = contacts.filter((c) => c.selected);
  // Lookup-Map für schnellen O(1)-Zugriff auf bestehende Outlook-Kontakte beim Smart-Merge aufbauen
  const outlookById = new Map(outlookContacts.map((oc) => [oc.id, oc]));

  const report: SyncReport = {
    created: 0,
    updated: 0,
    skipped: 0,
    errors: [],
    aborted: false,
  };
  const createdOutlookIds: string[] = [];
  const updatedSnapshots: SyncUndoRecord[] = [];

  // Pfad A: Lokales Windows Outlook COM — gebündelt in 10er-Chunks, um PowerShell-Prozessstarts zu minimieren
  if (session.mode === 'local-outlook') {
    if (!window.kontaktDesktop?.localOutlookSync) {
      throw new Error('Lokale Outlook-Synchronisierung nicht verfügbar.');
    }

    const queue: Array<{
      contact: Contact;
      action: 'create' | 'update';
      targetEntryId?: string;
      payload: Record<string, unknown>;
      previousPayload?: Record<string, unknown>;
    }> = [];

    // Zunächst alle ausgewählten Kontakte für die COM-Warteschlange klassifizieren (skip / update / create)
    for (let i = 0; i < selected.length; i++) {
      const contact = selected[i];
      // Als "skip" markierte Duplikate sofort zählen und nicht an Outlook senden
      if (contact.duplicate && contact.duplicateAction === 'skip') {
        report.skipped++;
        continue;
      }
      const existingOutlook =
        contact.duplicate?.source === 'outlook'
          ? outlookById.get(contact.duplicate.matchedId)
          : undefined;

      // Bei gewünschtem Smart-Merge alten Zustand als Undo-Snapshot sichern und zusammengeführtes Payload erzeugen
      if (existingOutlook && contact.duplicateAction === 'update') {
        const merged = mergeContactWithOutlook(contact, existingOutlook, extraCategories);
        queue.push({
          contact,
          action: 'update',
          targetEntryId: existingOutlook.id,
          payload: merged.mergedPayload,
          previousPayload: merged.previousPayload,
        });
      } else {
        queue.push({
          contact,
          action: 'create',
          payload: toGraphContactPayload(contact, extraCategories),
        });
      }
    }

    // Queue in 10er-Paketen ans lokale Outlook übergeben, damit Abbrüche und Fortschritt fein steuerbar bleiben
    const CHUNK = 10;
    for (let offset = 0; offset < queue.length; offset += CHUNK) {
      // Vor jedem Paket prüfen, ob der Nutzer den Vorgang gestoppt hat
      if (signal?.aborted) {
        report.aborted = true;
        break;
      }

      const slice = queue.slice(offset, offset + CHUNK);
      const lastInSlice = slice[slice.length - 1];
      onProgress?.({
        current: Math.min(selected.length, offset + slice.length + report.skipped),
        total: selected.length,
        currentName: lastInSlice.contact.displayName,
      });

      // Nur die für den IPC-Transfer benötigten seriellen Felder aus dem Slice projizieren
      const results = await window.kontaktDesktop.localOutlookSync({
        folderId,
        items: slice.map((q) => ({
          action: q.action,
          targetEntryId: q.targetEntryId,
          payload: q.payload,
        })),
      });

      // Rückmeldungen des lokalen COM-Skripts elementweise für Zähler, Undo-IDs und Fehler auswerten
      for (const r of results) {
        const q = slice[r.index];
        // Unerwartete Index-Antworten defensiv überspringen
        if (!q) continue;
        // Erfolgreiche Einträge getrennt nach Update-Snapshot und neu angelegter EntryID verbuchen
        if (r.ok) {
          if (q.action === 'update' && q.targetEntryId && q.previousPayload) {
            updatedSnapshots.push({
              outlookId: q.targetEntryId,
              displayName: q.contact.displayName,
              previousPayload: q.previousPayload,
            });
            report.updated++;
          } else {
            if (r.entryId) createdOutlookIds.push(r.entryId);
            report.created++;
          }
        } else {
          report.errors.push({
            contactId: q.contact.id,
            displayName: q.contact.displayName,
            message: r.error || 'Fehler beim Speichern in lokalem Outlook.',
          });
        }
      }
    }
  } else {
    // Pfad B: Demo-Simulation oder direkte Microsoft Graph REST-API einzeln pro Kontakt durchlaufen
    for (let i = 0; i < selected.length; i++) {
      // Vor jedem Kontakt prüfen, ob der Nutzer abgebrochen hat
      if (signal?.aborted) {
        report.aborted = true;
        break;
      }

      const contact = selected[i];
      onProgress?.({
        current: i + 1,
        total: selected.length,
        currentName: contact.displayName,
      });

      // Übersprungene Duplikate nicht an Outlook senden, sondern nur im Bericht zählen
      if (contact.duplicate && contact.duplicateAction === 'skip') {
        report.skipped++;
        continue;
      }

      const existingOutlook =
        contact.duplicate?.source === 'outlook'
          ? outlookById.get(contact.duplicate.matchedId)
          : undefined;

      // Im Demo-Modus oder ohne Token nur eine abbrechbare Wartezeit simulieren und Fake-Undo-Daten erzeugen
      if (session.mode === 'demo' || !session.accessToken) {
        // Wartezeit gegen Stopp-Klicks absichern
        try {
          await abortableDelay(140, signal);
        } catch (err) {
          if (isAbortError(err)) {
            report.aborted = true;
            break;
          }
          throw err;
        }
        // Smart-Merge oder Neuanlage im Demo-Bericht realitätsnah nachbilden
        if (existingOutlook && contact.duplicateAction === 'update') {
          const merged = mergeContactWithOutlook(contact, existingOutlook, extraCategories);
          updatedSnapshots.push({
            outlookId: existingOutlook.id,
            displayName: contact.displayName,
            previousPayload: merged.previousPayload,
          });
          report.updated++;
        } else {
          createdOutlookIds.push(`demo-created-${contact.id}`);
          report.created++;
        }
        continue;
      }

      // Live-API-Aufruf pro Kontakt absichern, damit ein einzelner Datensatzfehler nicht alles stoppt
      try {
        // Bestehenden Outlook-Kontakt per Smart-Merge aktualisieren
        if (existingOutlook && contact.duplicateAction === 'update') {
          const merged = mergeContactWithOutlook(contact, existingOutlook, extraCategories);
          await graphFetch(
            session.accessToken,
            `/me/contacts/${encodeURIComponent(existingOutlook.id)}`,
            {
              method: 'PATCH',
              body: JSON.stringify(merged.mergedPayload),
              signal,
            },
          );
          updatedSnapshots.push({
            outlookId: existingOutlook.id,
            displayName: contact.displayName,
            previousPayload: merged.previousPayload,
          });
          report.updated++;
        } else {
          // Neuen Kontakt im gewünschten Zielordner anlegen
          const payload = toGraphContactPayload(contact, extraCategories);
          const endpoint =
            folderId && folderId !== 'default'
              ? `/me/contactFolders/${encodeURIComponent(folderId)}/contacts`
              : '/me/contacts';
          const created = await graphFetch<{ id?: string }>(session.accessToken, endpoint, {
            method: 'POST',
            body: JSON.stringify(payload),
            signal,
          });
          // Neue Outlook-ID für mögliches 1-Klick-Undo vormerken
          if (created.id) {
            createdOutlookIds.push(created.id);
          }
          report.created++;
        }
      } catch (err) {
        // Bewussten Abbruch sofort beenden, damit bisherige Teil-Ergebnisse gesichert werden
        if (isAbortError(err)) {
          report.aborted = true;
          break;
        }
        report.errors.push({
          contactId: contact.id,
          displayName: contact.displayName,
          message: err instanceof Error ? err.message : String(err),
        });
      }
    }
  }

  // Verlaufseintrag inklusive deduplizierter Quelldateinamen, Undo-IDs und vCard-3.0-Backup erstellen
  const historyEntry: ImportHistoryEntry = {
    id: generateId(),
    timestamp: new Date().toISOString(),
    sourceFiles: Array.from(new Set(selected.map((c) => c.sourceFile))),
    folderName,
    mode: session.mode,
    report,
    createdOutlookIds,
    updatedSnapshots,
    backupVCard: contactsToVCard(selected, '3.0'),
    undone: false,
  };

  return { report, historyEntry };
}

/**
 * Macht einen früheren Synchronisationslauf anhand des gespeicherten Verlaufseintrags rückgängig:
 * neu angelegte Kontakte werden gelöscht und per Smart-Merge veränderte Kontakte auf den
 * vorherigen Zustand (`previousPayload`) zurückgesetzt.
 * @param session Aktive Benutzersitzung (muss zum Modus des Verlaufseintrags passen).
 * @param entry Verlaufseintrag mit gespeicherten IDs und Snapshots.
 * @returns Zähler der gelöschten und wiederhergestellten Kontakte sowie eventuelle Teilfehler.
 */
export async function undoOutlookSync(
  session: MicrosoftSession,
  entry: ImportHistoryEntry,
): Promise<{ deleted: number; restored: number; errors: string[] }> {
  let deleted = 0;
  let restored = 0;
  const errors: string[] = [];

  // Per SMTP versendete E-Mails lassen sich nachträglich nicht aus dem Postfach zurückrufen
  if (session.mode === 'email-smtp') {
    return { deleted: 0, restored: 0, errors: [] };
  }

  // Undo für lokales Windows Outlook über das COM-PowerShell-Skript im Main-Prozess anstoßen
  if (session.mode === 'local-outlook') {
    if (!window.kontaktDesktop?.localOutlookUndo) {
      return { deleted: 0, restored: 0, errors: ['Lokales Outlook Undo nicht verfügbar.'] };
    }
    return await window.kontaktDesktop.localOutlookUndo({
      deleteIds: entry.createdOutlookIds,
      // Undo-Snapshots in das vom COM-Handler erwartete `{ entryId, payload }`-Format überführen
      restoreItems: entry.updatedSnapshots.map((s) => ({
        entryId: s.outlookId,
        payload: s.previousPayload,
      })),
    });
  }

  // Im Demo-Modus oder ohne Token Undo-Zähler nach kurzer Simulation zurückliefern
  if (session.mode === 'demo' || !session.accessToken) {
    await new Promise((r) => setTimeout(r, 350));
    return {
      deleted: entry.createdOutlookIds.length,
      restored: entry.updatedSnapshots.length,
      errors: [],
    };
  }

  // Neu erzeugte Outlook-Kontakte anhand ihrer ID rückstandslos löschen
  for (const id of entry.createdOutlookIds) {
    // Fehler bei einzelnen bereits manuell gelöschten Kontakten sammeln statt gesamten Undo-Lauf abzubrechen
    try {
      await graphFetch(session.accessToken, `/me/contacts/${encodeURIComponent(id)}`, {
        method: 'DELETE',
      });
      deleted++;
    } catch (err) {
      errors.push(err instanceof Error ? err.message : String(err));
    }
  }

  // Geänderte Kontakte anhand ihres gespeicherten Snapshots wiederherstellen
  for (const snap of entry.updatedSnapshots) {
    // Einzelne Wiederherstellungsfehler protokollieren, damit restliche Kontakte dennoch restauriert werden
    try {
      await graphFetch(session.accessToken, `/me/contacts/${encodeURIComponent(snap.outlookId)}`, {
        method: 'PATCH',
        body: JSON.stringify(snap.previousPayload),
      });
      restored++;
    } catch (err) {
      errors.push(err instanceof Error ? err.message : String(err));
    }
  }

  return { deleted, restored, errors };
}

/**
 * Sendet die exportierte Sammel-vCard entweder direkt per SMTP (Desktop) oder über das Backend.
 * @param params Zieladresse, zu exportierende Kontakte, UI-Sprache und optionale aktive Sitzung.
 * @returns Erfolgsstatus und Hinweistext für die Rückmeldung in `SaveStep.tsx`.
 */
export async function sendFallbackEmail(params: {
  to: string;
  contacts: Contact[];
  language: 'de' | 'en';
  session?: MicrosoftSession | null;
}): Promise<{ sent: boolean; message: string }> {
  // Direkter SMTP-Versand hat Vorrang, wenn ein E-Mail-Konto in der Desktop-App verknüpft ist
  if (
    params.session?.mode === 'email-smtp' &&
    params.session.emailCredentials &&
    window.kontaktDesktop?.sendDirectSmtpVCard
  ) {
    const vcardContent = contactsToVCard(params.contacts, '3.0');
    return await window.kontaktDesktop.sendDirectSmtpVCard({
      creds: params.session.emailCredentials,
      to: params.to,
      vcardContent,
      contactCount: params.contacts.length,
      language: params.language,
    });
  }

  // Alternativer E-Mail-Versand über das optionale Web-Backend (falls kein SMTP-Login aktiv)
  const res = await fetch(`${BACKEND_URL}/api/send-email`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      to: params.to,
      contacts: params.contacts,
      language: params.language,
    }),
  });
  const data = (await res.json().catch(() => ({}))) as {
    sent?: boolean;
    message?: string;
    error?: string;
  };
  // HTTP-Fehler des Mail-Endpunkts mit Servermeldung weitergeben
  if (!res.ok) {
    throw new Error(data.error || `HTTP ${res.status}`);
  }
  return {
    sent: Boolean(data.sent),
    message: data.message || 'Anfrage verarbeitet.',
  };
}

/**
 * Löst im Browser einen Datei-Download aus und gibt die Blob-URL verzögert frei,
 * damit Electron/Browser den Stream vollständig übernehmen kann.
 * @param blob Erzeugter Datei-Blob im Speicher.
 * @param fileName Vorgeschlagener Dateiname für den Download.
 */
function triggerBrowserDownload(blob: Blob, fileName: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  a.click();
  // Kurze Verzögerung verhindert abgeschnittene Downloads in Chromium/Electron
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

/** Alle vom Export-Layer in `SaveStep.tsx` und `HistoryModal.tsx` unterstützten Zielformate. */
export type ExportFormat =
  | 'vcf'
  | 'vcf-zip'
  | 'csv'
  | 'google-csv'
  | 'xlsx'
  | 'ldif'
  | 'pdf';

/**
 * Exportiert eine Kontaktliste wahlweise über native Electron-Speicherdialoge oder per
 * Browser-Download in eines der sieben unterstützten Ausgabeformate.
 * @param contacts Zu exportierende Kontakte.
 * @param format Gewünschtes Ausgabeformat (`vcf`, `vcf-zip`, `csv`, `google-csv`, `xlsx`, `ldif`, `pdf`).
 * @param options Optionale Formatierungsparameter (vCard-Version, ZIP-Dateinamenschema, Basisname).
 * @returns `true`, wenn die Datei gespeichert/heruntergeladen wurde; `false` bei Abbruch im Dialog.
 */
export async function saveLocalExport(
  contacts: Contact[],
  format: ExportFormat,
  options?: {
    vCardVersion?: VCardVersion;
    zipNaming?: 'fullname' | 'lastname_first' | 'company_name';
    defaultBaseName?: string;
  },
): Promise<boolean> {
  const version = options?.vCardVersion ?? '3.0';
  const base = options?.defaultBaseName || 'kontakte';

  // Einzel-vCards als ZIP-Archiv erzeugen (ideal für klassisches Windows Outlook per Doppelklick)
  if (format === 'vcf-zip') {
    const zipBytes = await contactsToIndividualVCardZip(
      contacts,
      version,
      options?.zipNaming ?? 'fullname',
    );
    const fileName = `${base}-einzel-vcards.zip`;
    // In Electron den nativen Datei-Speichern-Dialog verwenden, sonst Browser-Download auslösen
    if (window.kontaktDesktop?.saveBinaryFile) {
      const res = await window.kontaktDesktop.saveBinaryFile({
        defaultName: fileName,
        bytes: Array.from(zipBytes),
        filterName: 'ZIP Archiv',
        extension: 'zip',
      });
      return res.saved;
    }
    triggerBrowserDownload(new Blob([zipBytes.slice()], { type: 'application/zip' }), fileName);
    return true;
  }

  // Excel-Arbeitsmappe (`.xlsx`) mit vollständigen Spalten generieren
  if (format === 'xlsx') {
    const xlsxBytes = contactsToExcelBuffer(contacts);
    const fileName = `${base}.xlsx`;
    // Binärdatei bevorzugt nativ über Electron speichern
    if (window.kontaktDesktop?.saveBinaryFile) {
      const res = await window.kontaktDesktop.saveBinaryFile({
        defaultName: fileName,
        bytes: Array.from(xlsxBytes),
        filterName: 'Excel Arbeitsmappe',
        extension: 'xlsx',
      });
      return res.saved;
    }
    triggerBrowserDownload(
      new Blob([xlsxBytes.slice()], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      }),
      fileName,
    );
    return true;
  }

  // Druckbare Kontaktliste als PDF über Electron (`printToPDF`) oder Browser-Druckvorschau erzeugen
  if (format === 'pdf') {
    const html = contactsToPrintableHtml(contacts);
    const fileName = `${base}.pdf`;
    // In Electron unsichtbar als echtes PDF rendern und im gewählten Zielpfad speichern
    if (window.kontaktDesktop?.printHtmlToPdf) {
      const res = await window.kontaktDesktop.printHtmlToPdf({
        defaultName: fileName,
        html,
      });
      return res.saved;
    }
    const win = window.open('', '_blank');
    // Falls kein Popup-Blocker greift, HTML in ein neues Fenster schreiben und den Druckdialog öffnen
    if (win) {
      win.document.write(html);
      win.document.close();
      win.focus();
      win.print();
    }
    return true;
  }

  // Textbasierte Exportformate vorbereiten (Standard: Sammel-vCard)
  let content = '';
  let defaultName = `${base}.vcf`;
  let filterName = 'vCard Datei';
  let extension = 'vcf';
  let mime = 'text/vcard;charset=utf-8';

  // Je nach gewähltem Textformat den passenden Konverter aus `@kontakt-import/shared` und Dateiendung wählen
  if (format === 'vcf') {
    content = contactsToVCard(contacts, version);
  } else if (format === 'csv') {
    content = contactsToOutlookCsv(contacts);
    defaultName = `outlook-${base}.csv`;
    filterName = 'Outlook CSV Datei';
    extension = 'csv';
    mime = 'text/csv;charset=utf-8';
  } else if (format === 'google-csv') {
    content = contactsToGoogleCsv(contacts);
    defaultName = `google-${base}.csv`;
    filterName = 'Google CSV Datei';
    extension = 'csv';
    mime = 'text/csv;charset=utf-8';
  } else if (format === 'ldif') {
    content = contactsToLdif(contacts);
    defaultName = `thunderbird-${base}.ldif`;
    filterName = 'Thunderbird LDIF';
    extension = 'ldif';
    mime = 'text/plain;charset=utf-8';
  }

  // Textdatei in Electron über nativen Speicherdialog ablegen
  if (window.kontaktDesktop?.saveTextFile) {
    const res = await window.kontaktDesktop.saveTextFile({
      defaultName,
      content,
      filterName,
      extension,
    });
    return res.saved;
  }

  // Webbrowser-Fallback per Blob-Download
  triggerBrowserDownload(new Blob([content], { type: mime }), defaultName);
  return true;
}
