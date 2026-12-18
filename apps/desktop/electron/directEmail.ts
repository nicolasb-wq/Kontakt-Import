/**
 * @file directEmail.ts
 * @description Direkter SMTP-Versand von Sammel-vCards aus dem Electron-Main-Prozess.
 *
 * Aufgabe & Wichtigkeit:
 * - Ermöglicht Benutzern ohne Microsoft-OAuth oder eigenes Backend-Relay den direkten Versand
 *   vorbereiteter Kontakt-vCards über bekannte Postfachanbieter (GMX, WEB.DE, T-Online,
 *   Gmail, iCloud, Strato, IONOS, Yahoo) oder benutzerdefinierte SMTP-Server.
 * - Hält Zugangsdaten ausschließlich flüchtig im Arbeitsspeicher (kein Persistieren auf Datenträger).
 * - Verhindert SMTP-Header-Injection und Multi-Recipient-Missbrauch durch strenge Einzeladress-Prüfung.
 *
 * Modul-Zusammenhänge:
 * - Wird über die IPC-Handler `auth:email-verify` und `mail:send-direct-smtp` in `main.ts` aufgerufen.
 * - Die Preload-Brücke `preload.ts` stellt die Funktionen für `graphClient.ts`,
 *   `OutlookConnectModal.tsx` (Verifizierung) und `SaveStep.tsx` (vCard-Versand) bereit.
 */

import nodemailer from 'nodemailer';

/**
 * Anmeldedaten und optionale manuelle Server-Überschreibung für den direkten SMTP-Versand.
 */
export interface EmailAccountCredentials {
  /** Absender-E-Mail-Adresse (gleichzeitig SMTP-Benutzername). */
  email: string;
  /** Klartext- oder App-Passwort (verbleibt nur im RAM). */
  password: string;
  /** Optionaler benutzerdefinierter SMTP-Hostname (überschreibt `DOMAIN_PRESETS`). */
  smtpHost?: string;
  /** Optionaler benutzerdefinierter SMTP-Port (Standard 587 bzw. 465 für implizites TLS). */
  smtpPort?: number;
}

/**
 * Aufgelöste SMTP-Verbindungseinstellungen für einen E-Mail-Provider.
 */
interface SmtpPreset {
  /** Ziel-Hostname des SMTP-Servers. */
  host: string;
  /** TCP-Port (typisch `587` für STARTTLS oder `465` für SMTPS). */
  port: number;
  /** `true` bei implizitem TLS (Port 465), `false` bei STARTTLS (Port 587). */
  secure: boolean;
}

/** Bekannte SMTP-Server-Presets für gängige deutsche und internationale Postfachanbieter. */
const DOMAIN_PRESETS: Record<string, SmtpPreset> = {
  'gmx.de': { host: 'mail.gmx.net', port: 587, secure: false },
  'gmx.net': { host: 'mail.gmx.net', port: 587, secure: false },
  'gmx.at': { host: 'mail.gmx.net', port: 587, secure: false },
  'gmx.ch': { host: 'mail.gmx.net', port: 587, secure: false },
  'web.de': { host: 'smtp.web.de', port: 587, secure: false },
  't-online.de': { host: 'securesmtp.t-online.de', port: 465, secure: true },
  'magenta.de': { host: 'securesmtp.t-online.de', port: 465, secure: true },
  'ionos.de': { host: 'smtp.ionos.de', port: 587, secure: false },
  '1und1.de': { host: 'smtp.ionos.de', port: 587, secure: false },
  'strato.de': { host: 'smtp.strato.de', port: 465, secure: true },
  'gmail.com': { host: 'smtp.gmail.com', port: 587, secure: false },
  'googlemail.com': { host: 'smtp.gmail.com', port: 587, secure: false },
  'icloud.com': { host: 'smtp.mail.me.com', port: 587, secure: false },
  'me.com': { host: 'smtp.mail.me.com', port: 587, secure: false },
  'yahoo.com': { host: 'smtp.mail.yahoo.com', port: 465, secure: true },
  'yahoo.de': { host: 'smtp.mail.yahoo.com', port: 465, secure: true },
  'outlook.de': { host: 'smtp-mail.outlook.com', port: 587, secure: false },
  'outlook.com': { host: 'smtp-mail.outlook.com', port: 587, secure: false },
  'hotmail.de': { host: 'smtp-mail.outlook.com', port: 587, secure: false },
  'hotmail.com': { host: 'smtp-mail.outlook.com', port: 587, secure: false },
  'live.de': { host: 'smtp-mail.outlook.com', port: 587, secure: false },
  'live.com': { host: 'smtp-mail.outlook.com', port: 587, secure: false },
};

/**
 * Prüft streng auf genau eine gültige E-Mail-Adresse ohne Header- oder Multi-Recipient-Zeichen.
 * Verhindert SMTP-Header-Injection über `\r`/`\n`, `,`, `;`, `<` oder `>`.
 * @param email Zu prüfende E-Mail-Adresse.
 * @returns `true`, wenn es sich um genau eine saubere E-Mail-Adresse handelt.
 */
function isStrictSingleEmail(email: string): boolean {
  const trimmed = email.trim();
  // Steuerzeichen, Nullbytes und Trennzeichen für Mehrfachempfänger strikt verbieten
  if (!trimmed || /[\r\n\0,;<>]/.test(trimmed)) return false;
  return /^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]{2,}$/.test(trimmed);
}

/**
 * Formatiert einen verständlichen SMTP-Fehlerhinweis – insbesondere bei der von Microsoft
 * für Outlook.com / Hotmail / Live abgeschalteten Basic-Auth-Passwortanmeldung.
 * @param host Angesprochener SMTP-Host.
 * @param port Verwendeter SMTP-Port.
 * @param err Ursprünglicher Nodemailer-/Socket-Fehler.
 * @returns Aussagekräftige Fehlermeldung für die UI (`OutlookConnectModal.tsx` / `SaveStep.tsx`).
 */
function formatSmtpAuthError(host: string, port: number, err: unknown): Error {
  const msg = err instanceof Error ? err.message : String(err);
  const isOutlookSmtp = /outlook\.com$/i.test(host);
  const looksLikeBasicAuthBlock =
    /basic\s*auth|5\.7\.139|5\.7\.3|authentication unsuccessful/i.test(msg);

  // Microsoft hat Basic Auth per Passwort auf smtp-mail.outlook.com deaktiviert -> Nutzer direkt auf OAuth hinweisen
  if (isOutlookSmtp && (looksLikeBasicAuthBlock || /535/i.test(msg))) {
    return new Error(
      `Anmeldung bei ${host}:${port} abgelehnt (${msg}). Microsoft hat die Passwort-Anmeldung (SMTP Basic Auth) für outlook.de/outlook.com/hotmail/live deaktiviert – bitte nutze stattdessen „Mit Microsoft-Konto anmelden“ (OAuth) oder direkt klassisches Outlook Desktop.`,
    );
  }

  return new Error(
    `Anmeldung bei ${host}:${port} fehlgeschlagen (${msg}). Tipp: Bei aktivierter 2-Faktor-Authentifizierung nutze ein App-Passwort oder melde dich per Outlook-Button an.`,
  );
}

/**
 * Ermittelt Host, Port und TLS-Modus anhand expliziter Serverangaben oder bekannter Domain-Presets.
 * Fällt bei unbekannten Unternehmens-Domains automatisch auf `smtp.<domain>:587` zurück.
 * @param creds E-Mail-Zugangsdaten des Benutzers.
 * @returns Aufgelöste SMTP-Server-Konfiguration.
 */
export function resolveSmtpSettings(creds: EmailAccountCredentials): SmtpPreset {
  // Benutzerdefinierter SMTP-Server hat stets Vorrang vor Domain-Automatik
  if (creds.smtpHost?.trim()) {
    const rawPort = creds.smtpPort;
    // Nur gültige TCP-Ports (1..65535) übernehmen, sonst Standard-Submission-Port 587 nutzen
    const port =
      typeof rawPort === 'number' && Number.isInteger(rawPort) && rawPort >= 1 && rawPort <= 65535
        ? rawPort
        : 587;
    return {
      host: creds.smtpHost.trim(),
      port,
      secure: port === 465,
    };
  }

  const domain = creds.email.trim().toLowerCase().split('@')[1] || '';
  // Bekannten Provider direkt über die Preset-Tabelle auflösen
  if (DOMAIN_PRESETS[domain]) {
    return DOMAIN_PRESETS[domain];
  }

  return {
    host: `smtp.${domain}`,
    port: 587,
    secure: false,
  };
}

/**
 * Erzeugt einen konfigurierten Nodemailer-Transporter inklusive Verbindungs- und Socket-Timeouts.
 * Validiert vorab die Absenderadresse gegen unerlaubte Zeichen.
 * @param creds Zugangsdaten für den SMTP-Login.
 * @returns Aufgelöstes Preset samt konfiguriertem Nodemailer-Transporter.
 */
function createTransporter(creds: EmailAccountCredentials) {
  // Absenderadresse vor dem Verbindungsaufbau gegen ungültige Zeichen und Injection absichern
  if (!isStrictSingleEmail(creds.email)) {
    throw new Error('Ungültige Absender-E-Mail-Adresse.');
  }

  const preset = resolveSmtpSettings(creds);
  return {
    preset,
    transporter: nodemailer.createTransport({
      host: preset.host,
      port: preset.port,
      secure: preset.secure,
      auth: {
        user: creds.email.trim(),
        pass: creds.password,
      },
      connectionTimeout: 12000,
      greetingTimeout: 10000,
      socketTimeout: 20000,
    }),
  };
}

/**
 * Prüft die E-Mail + Passwort Anmeldung über den zugehörigen SMTP-Server (ohne eine Mail zu senden).
 * Schließt den SMTP-Socket in jedem Fall sauber im `finally`-Block.
 * @param creds E-Mail-Adresse, Passwort und optionale SMTP-Serverdaten.
 * @returns Verifizierungsstatus mit verwendetem Host und Port.
 */
export async function verifyEmailPasswordLogin(
  creds: EmailAccountCredentials,
): Promise<{ verified: boolean; host: string; port: number }> {
  const { preset, transporter } = createTransporter(creds);
  // Verbindung testen und Authentifizierungsfehler benutzerfreundlich aufbereiten
  try {
    await transporter.verify();
    return { verified: true, host: preset.host, port: preset.port };
  } catch (err) {
    throw formatSmtpAuthError(preset.host, preset.port, err);
  } finally {
    // SMTP-Verbindung nach der Prüfung sauber schließen, damit keine offenen Handles verbleiben
    transporter.close();
  }
}

/**
 * Sendet eine Sammel-vCard direkt vom angemeldeten E-Mail-Konto an die Zieladresse.
 * Prüft zuvor streng auf Einzeladress-Validität, um Multi-Recipient- und Header-Injection zu verhindern.
 * @param params Versandparameter inklusive Zugangsdaten, Empfänger, vCard-Inhalt und Ausgabesprache.
 * @returns Versandbestätigung mit deutsch-/englischsprachigem Hinweistext.
 */
export async function sendDirectSmtpVCard(params: {
  creds: EmailAccountCredentials;
  to: string;
  contactCount: number;
  vcardContent: string;
  language?: 'de' | 'en';
}): Promise<{ sent: boolean; message: string }> {
  const { creds, to, contactCount, vcardContent, language = 'de' } = params;
  const cleanTo = typeof to === 'string' ? to.trim() : '';

  // Empfänger strikt auf eine einzelne gültige Adresse ohne Header-Trennzeichen prüfen
  if (!isStrictSingleEmail(cleanTo)) {
    throw new Error(
      language === 'en'
        ? 'Invalid recipient email address. Only a single clean email address is allowed.'
        : 'Ungültige Empfänger-E-Mail-Adresse. Es ist genau eine saubere E-Mail-Adresse zulässig.',
    );
  }

  const { preset, transporter } = createTransporter(creds);

  const subject =
    language === 'en'
      ? `Your ${contactCount} Contacts (${contactCount === 1 ? '1 vCard' : `${contactCount} vCards`})`
      : `Deine ${contactCount} Kontakte (Sammel-vCard für Outlook)`;

  const text =
    language === 'en'
      ? `Attached is your vCard file (.vcf) with ${contactCount} contacts. Open the attachment to save them into Outlook or your address book.`
      : `Im Anhang findest du deine Sammel-vCard (.vcf) mit ${contactCount} Kontakten. Öffne den Anhang per Doppelklick, um alle Kontakte in Outlook oder deinem Adressbuch zu speichern.`;

  // Sammel-vCard als Anhang versenden und Fehler über formatSmtpAuthError einheitlich übersetzen
  try {
    await transporter.sendMail({
      from: creds.email.trim(),
      to: cleanTo,
      subject,
      text,
      attachments: [
        {
          filename: 'kontakte-import.vcf',
          content: vcardContent,
          contentType: 'text/vcard; charset=utf-8',
        },
      ],
    });
    return {
      sent: true,
      message:
        language === 'en'
          ? `vCard with ${contactCount} contacts sent to ${cleanTo}.`
          : `Sammel-vCard mit ${contactCount} Kontakten wurde an ${cleanTo} gesendet.`,
    };
  } catch (err) {
    throw formatSmtpAuthError(preset.host, preset.port, err);
  } finally {
    // SMTP-Socket nach dem Versand immer deterministisch freigeben
    transporter.close();
  }
}

