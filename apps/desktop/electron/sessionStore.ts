/**
 * @file sessionStore.ts
 * @description Sichere, dauerhafte Sitzungsspeicherung im Electron-Main-Prozess über den
 * Betriebssystem-Tresor (`electron.safeStorage`: Windows DPAPI, macOS Keychain, Linux Secret Service).
 *
 * Aufgabe & Wichtigkeit:
 * - Hält den Nutzer über App-Neustarts hinweg angemeldet (Lokales Outlook, Microsoft-Konto inkl.
 *   OAuth-Refresh-Token oder E-Mail-Konto), bis er aktiv auf „Abmelden“ klickt.
 * - Verschlüsselt sensible Zugangsdaten und Tokens auf Betriebssystem-Ebene statt im Klartext
 *   oder im Browser-`localStorage` abzulegen.
 *
 * Modul-Zusammenhänge:
 * - Wird von `main.ts` über die IPC-Kanäle `session:load`, `session:save` und `session:clear` genutzt.
 * - Wird über `preload.ts` (`window.kontaktDesktop.loadSession` / `saveSession` / `clearSession`)
 *   durch `graphClient.ts` und `App.tsx` angesprochen.
 */

import { app, safeStorage } from 'electron';
import fs from 'node:fs/promises';
import path from 'node:path';

/** Dauerhaft gespeicherte Benutzersitzung (entspricht `MicrosoftSession` plus OAuth-Refresh-Metadaten). */
export interface PersistedDesktopSession {
  /** Verbindungsmodus (`live`, `local-outlook`, `email-smtp`, `demo`). */
  mode: 'live' | 'local-outlook' | 'email-smtp' | 'demo';
  /** Anzeigename des angemeldeten Kontos. */
  userName: string;
  /** E-Mail-Adresse oder Profilname des Kontos. */
  userEmail: string;
  /** Aktuelles Microsoft-Graph-Zugriffstoken (nur Modus `live`). */
  accessToken?: string;
  /** Langlebiges Microsoft-OAuth-Refresh-Token zur stillen Erneuerung nach App-Neustart. */
  refreshToken?: string;
  /** Unix-Zeitstempel (ms), ab dem `accessToken` erneuert werden sollte. */
  expiresAt?: number;
  /** Verwendete Azure-Client-ID für die stille Token-Erneuerung. */
  clientId?: string;
  /** Verwendete Azure-Tenant-ID (`common` oder Unternehmens-Tenant). */
  tenantId?: string;
  /** Verschlüsselt abgelegte SMTP-Zugangsdaten (nur Modus `email-smtp`). */
  emailCredentials?: {
    email: string;
    password: string;
    smtpHost?: string;
    smtpPort?: number;
  };
}

/** Dateiformat der verschlüsselten Sitzungsdatei auf der Festplatte. */
interface SessionEnvelope {
  /** Kennzeichnet, ob `payload` über `safeStorage` OS-verschlüsselt wurde. */
  encrypted: boolean;
  /** Base64-Chiffretext (bei `encrypted: true`) oder JSON-String (nur für nicht-geheime Modi). */
  payload: string;
}

/**
 * Liefert den absoluten Speicherpfad für die Sitzungsdatei im Electron-Benutzerverzeichnis.
 * @returns Pfad zu `<userData>/session.enc`.
 */
function getSessionFilePath(): string {
  return path.join(app.getPath('userData'), 'session.enc');
}

/**
 * Speichert die aktuelle Sitzung dauerhaft und OS-verschlüsselt im Benutzerprofil.
 * Falls kein OS-Tresor verfügbar ist, werden sensible Felder (Passwörter/Tokens) niemals im Klartext abgelegt.
 * @param session Zu speichernde Sitzungsdaten.
 * @returns `{ saved: true }` bei Erfolg.
 */
export async function savePersistedDesktopSession(
  session: PersistedDesktopSession,
): Promise<{ saved: boolean; encrypted: boolean }> {
  const filePath = getSessionFilePath();
  const canEncrypt = safeStorage.isEncryptionAvailable();

  // Wenn der OS-Tresor verfügbar ist (Windows DPAPI / macOS Keychain), kompletten Datensatz verschlüsseln
  if (canEncrypt) {
    const encryptedBuf = safeStorage.encryptString(JSON.stringify(session));
    const envelope: SessionEnvelope = {
      encrypted: true,
      payload: encryptedBuf.toString('base64'),
    };
    await fs.writeFile(filePath, JSON.stringify(envelope), { encoding: 'utf8', mode: 0o600 });
    return { saved: true, encrypted: true };
  }

  // Fallback ohne OS-Tresor: niemals Passwörter oder OAuth-Tokens im Klartext auf die Festplatte schreiben
  const stripped: PersistedDesktopSession = {
    mode: session.mode,
    userName: session.userName,
    userEmail: session.userEmail,
  };
  // Bei geheimnispflichtigen Modi ohne Verschlüsselung keine unvollständige Klartext-Sitzung anlegen
  if (session.mode === 'email-smtp' || session.mode === 'live') {
    return { saved: false, encrypted: false };
  }
  const envelope: SessionEnvelope = {
    encrypted: false,
    payload: JSON.stringify(stripped),
  };
  await fs.writeFile(filePath, JSON.stringify(envelope), { encoding: 'utf8', mode: 0o600 });
  return { saved: true, encrypted: false };
}

/**
 * Lädt und entschlüsselt eine zuvor gespeicherte Benutzersitzung aus dem Benutzerprofil.
 * @returns Wiederhergestellte Sitzung oder `null`, falls keine gültige Datei vorhanden ist.
 */
export async function loadPersistedDesktopSession(): Promise<PersistedDesktopSession | null> {
  const filePath = getSessionFilePath();
  // Fehlende oder beschädigte Sitzungsdatei sauber als `null` behandeln
  try {
    const raw = await fs.readFile(filePath, 'utf8');
    const envelope = JSON.parse(raw) as Partial<SessionEnvelope>;
    if (typeof envelope.payload !== 'string') return null;

    let jsonText = envelope.payload;
    // Verschlüsselte Dateien über den Betriebssystem-Tresor entschlüsseln
    if (envelope.encrypted) {
      if (!safeStorage.isEncryptionAvailable()) return null;
      jsonText = safeStorage.decryptString(Buffer.from(envelope.payload, 'base64'));
    }

    const parsed = JSON.parse(jsonText) as Partial<PersistedDesktopSession>;
    // Grundlegende Plausibilitätsprüfung der Pflichtfelder
    if (!parsed.mode || !parsed.userName || !parsed.userEmail) {
      return null;
    }
    return parsed as PersistedDesktopSession;
  } catch {
    return null;
  }
}

/**
 * Löscht die gespeicherte Sitzungsdatei rückstandslos von der Festplatte (bei „Abmelden“).
 * @returns `{ cleared: true }`.
 */
export async function clearPersistedDesktopSession(): Promise<{ cleared: boolean }> {
  const filePath = getSessionFilePath();
  // Fehlende Datei beim Abmelden stillschweigend tolerieren
  try {
    await fs.unlink(filePath);
  } catch {
    // Datei existierte bereits nicht mehr
  }
  return { cleared: true };
}
