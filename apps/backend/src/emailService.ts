/**
 * @file emailService.ts
 * @description E-Mail-Versandservice für den Backend-Fallback (`POST /api/send-email`).
 *
 * Aufgabe & Wichtigkeit:
 * - Ermöglicht den Versand der erzeugten Sammel-vCard (`kontakte.vcf`) über einen zentral
 *   konfigurierten Backend-Mailprovider (Resend HTTPS API oder klassisches SMTP per Nodemailer).
 * - Kommt insbesondere im Web-/Dev-Modus zum Einsatz oder wenn der Nutzer im Desktop-Client
 *   nicht direkt über seinen eigenen E-Mail-Login (`directEmail.ts`) versendet.
 * - Schützt vor Header-/Multi-Recipient-Injection, prüft SMTP-Ports streng auf `1..65535`
 *   und gibt SMTP-Sockets im `finally`-Block immer frei.
 *
 * Modul-Zusammenhänge:
 * - Aufgerufen von `app.ts` im Endpoint `POST /api/send-email` (nach Eingabevalidierung und `contactsToVCard`).
 * - Frontend-Aufrufer: `apps/desktop/src/services/graphClient.ts` (`sendFallbackEmail`) -> `SaveStep.tsx`.
 * - Getestet durch `app.test.ts` (inklusive `unconfigured`-Status ohne Provider-Secrets).
 */

import nodemailer from 'nodemailer';

/** Parameter für den Versand einer Sammel-vCard per E-Mail (`sendVCardEmail`). */
export interface SendVCardEmailParams {
  /** Bereinigte Ziel-E-Mail-Adresse genau eines Empfängers. */
  to: string;
  /** Anzahl der in der Sammel-vCard enthaltenen Kontakte für Betreff und Mailtext. */
  contactCount: number;
  /** Fertig serialisierter vCard-Inhalt (UTF-8), der als `kontakte.vcf` angehängt wird. */
  vcardContent: string;
  /** Gewünschte Sprache von Betreff, Mailtext und Rückmeldung (`'de'` oder `'en'`). */
  language?: 'de' | 'en';
}

/** Rückgabeformat eines Versandversuchs an `app.ts` und weiter an `SaveStep.tsx`. */
export interface SendEmailResult {
  /** `true`, falls ein Provider konfiguriert war und die Mail erfolgreich übergeben wurde. */
  sent: boolean;
  /** Verwendeter Versandweg oder `'unconfigured'`, falls keine Mail-Credentials hinterlegt sind. */
  provider: 'resend' | 'smtp' | 'unconfigured';
  /** Lokalisierte Status- oder Hinweismeldung für die Benutzeroberfläche. */
  message: string;
}

/**
 * Parst und validiert den SMTP-Port aus der Umgebungsvariable `SMTP_PORT`.
 * Fällt bei ungültigen, nicht-ganzzahligen oder fehlenden Werten sicher auf Port `587` zurück.
 * @param rawPort Rohwert aus `process.env.SMTP_PORT`.
 * @returns Gültiger TCP-Port zwischen 1 und 65535.
 */
function resolveValidSmtpPort(rawPort?: string): number {
  const parsed = Number(rawPort);
  // Nur gültige ganzzahlige TCP-Ports akzeptieren, um NaN oder Port-0-Fehler bei Nodemailer zu vermeiden
  if (Number.isInteger(parsed) && parsed >= 1 && parsed <= 65535) {
    return parsed;
  }
  return 587;
}

/**
 * Versendet eine generierte Sammel-vCard (`kontakte.vcf`) wahlweise über Resend (bevorzugt) oder SMTP.
 * Schließt SMTP-Verbindungen im `finally`-Block zuverlässig und schützt gegen Header-Injection.
 * @param params Empfänger, Kontaktanzahl, vCard-Inhalt und Ausgabesprache.
 * @returns Statusobjekt mit verwendetem Provider (`resend`, `smtp` oder `unconfigured`).
 */
export async function sendVCardEmail(params: SendVCardEmailParams): Promise<SendEmailResult> {
  // Zusätzliche Schutzprüfung gegen E-Mail-Header-/Multi-Recipient-Injection (Defense-in-Depth zu app.ts)
  if (!params.to || /[\r\n,;<>]/.test(params.to)) {
    throw new Error('Ungültige Ziel-E-Mail-Adresse.');
  }

  const cleanTo = params.to.trim();
  const from = process.env.EMAIL_FROM?.trim() || 'Kontakt-Import <noreply@example.com>';
  const isEn = params.language === 'en';
  const subject = isEn
    ? `Your ${params.contactCount} contacts from Kontakt-Import (.vcf)`
    : `Deine ${params.contactCount} Kontakte aus Kontakt-Import (.vcf)`;

  const html = isEn
    ? `<p>Attached you will find your <strong>${params.contactCount}</strong> prepared contacts as a vCard file (<code>kontakte.vcf</code>).</p>
       <p><strong>Tip:</strong> On iPhone, Android, Mac, and Google Contacts, opening the file imports all contacts at once. For Microsoft Outlook, we recommend using the 1-click Microsoft sign-in directly inside Kontakt-Import.</p>`
    : `<p>Im Anhang findest du deine <strong>${params.contactCount}</strong> aufbereiteten Kontakte als Sammel-vCard (<code>kontakte.vcf</code>).</p>
       <p><strong>Hinweis:</strong> Auf iPhone, Android, Mac und in Google Kontakte importiert ein Klick alle Kontakte auf einmal. Für Microsoft Outlook empfehlen wir das direkte 1-Klick-Speichern per Microsoft-Konto in der App.</p>`;

  const resendKey = process.env.RESEND_API_KEY?.trim();
  // Falls ein Resend-API-Key konfiguriert ist, bevorzugt per HTTPS-API (mit 15-s-Timeout) versenden
  if (resendKey) {
    const res = await fetch('https://api.resend.com/emails', {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        Authorization: `Bearer ${resendKey}`,
      },
      body: JSON.stringify({
        from,
        to: [cleanTo],
        subject,
        html,
        attachments: [
          {
            filename: 'kontakte.vcf',
            content: Buffer.from(params.vcardContent, 'utf-8').toString('base64'),
          },
        ],
      }),
      signal: AbortSignal.timeout(15000),
    });

    // HTTP-Fehler der Resend-API mit Statuscode und gekürzter Detailmeldung werfen
    if (!res.ok) {
      const text = await res.text();
      throw new Error(`Resend API Fehler (${res.status}): ${text.slice(0, 200)}`);
    }

    return {
      sent: true,
      provider: 'resend',
      message: isEn ? 'Email sent via Resend.' : 'E-Mail erfolgreich über Resend versendet.',
    };
  }

  const smtpHost = process.env.SMTP_HOST?.trim();
  // Alternativ klassisches SMTP mit validiertem Port, Timeouts und sauberem close() nutzen
  if (smtpHost) {
    const smtpPort = resolveValidSmtpPort(process.env.SMTP_PORT);
    const transporter = nodemailer.createTransport({
      host: smtpHost,
      port: smtpPort,
      secure: smtpPort === 465,
      connectionTimeout: 12000,
      greetingTimeout: 10000,
      socketTimeout: 20000,
      auth: process.env.SMTP_USER
        ? {
            user: process.env.SMTP_USER,
            pass: process.env.SMTP_PASS,
          }
        : undefined,
    });

    // E-Mail über SMTP absenden und Socket im finally-Block garantiert freigeben
    try {
      await transporter.sendMail({
        from,
        to: cleanTo,
        subject,
        html,
        attachments: [
          {
            filename: 'kontakte.vcf',
            content: params.vcardContent,
            contentType: 'text/vcard; charset=utf-8',
          },
        ],
      });
    } finally {
      // Socket-Verbindung immer schließen, damit bei Fehlern keine offenen Handles bleiben
      transporter.close();
    }

    return {
      sent: true,
      provider: 'smtp',
      message: isEn ? 'Email sent via SMTP.' : 'E-Mail erfolgreich per SMTP versendet.',
    };
  }

  // Ohne konfigurierten E-Mail-Provider geordnet den Zustand 'unconfigured' statt eines Absturzes melden
  return {
    sent: false,
    provider: 'unconfigured',
    message: isEn
      ? 'No email provider configured (set RESEND_API_KEY or SMTP_HOST in backend .env). You can still download the .vcf file locally.'
      : 'Kein E-Mail-Provider im Backend konfiguriert (RESEND_API_KEY oder SMTP_HOST in .env setzen). Du kannst die .vcf-Datei jederzeit lokal speichern.',
  };
}

