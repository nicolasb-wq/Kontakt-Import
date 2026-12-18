import nodemailer from 'nodemailer';

export interface EmailAccountCredentials {
  email: string;
  password: string;
  smtpHost?: string;
  smtpPort?: number;
}

interface SmtpPreset {
  host: string;
  port: number;
  secure: boolean;
}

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

export function resolveSmtpSettings(creds: EmailAccountCredentials): SmtpPreset {
  if (creds.smtpHost?.trim()) {
    const port = creds.smtpPort || 587;
    return {
      host: creds.smtpHost.trim(),
      port,
      secure: port === 465,
    };
  }

  const domain = creds.email.trim().toLowerCase().split('@')[1] || '';
  if (DOMAIN_PRESETS[domain]) {
    return DOMAIN_PRESETS[domain];
  }

  return {
    host: `smtp.${domain}`,
    port: 587,
    secure: false,
  };
}

function createTransporter(creds: EmailAccountCredentials) {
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
    }),
  };
}

/**
 * Prüft die E-Mail + Passwort Anmeldung über den zugehörigen SMTP-Server.
 */
export async function verifyEmailPasswordLogin(
  creds: EmailAccountCredentials,
): Promise<{ verified: boolean; host: string; port: number }> {
  const { preset, transporter } = createTransporter(creds);
  try {
    await transporter.verify();
    return { verified: true, host: preset.host, port: preset.port };
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    throw new Error(
      `Anmeldung bei ${preset.host}:${preset.port} fehlgeschlagen (${msg}). Tipp: Bei aktivierter 2-Faktor-Authentifizierung nutze ein App-Passwort oder melde dich per Outlook-Button an.`,
    );
  } finally {
    transporter.close();
  }
}

/**
 * Sendet eine Sammel-vCard direkt vom angemeldeten E-Mail-Konto an die Zieladresse.
 */
export async function sendDirectSmtpVCard(params: {
  creds: EmailAccountCredentials;
  to: string;
  contactCount: number;
  vcardContent: string;
  language?: 'de' | 'en';
}): Promise<{ sent: boolean; message: string }> {
  const { creds, to, contactCount, vcardContent, language = 'de' } = params;
  const { transporter } = createTransporter(creds);

  const subject =
    language === 'en'
      ? `Your ${contactCount} Contacts (${contactCount === 1 ? '1 vCard' : `${contactCount} vCards`})`
      : `Deine ${contactCount} Kontakte (Sammel-vCard für Outlook)`;

  const text =
    language === 'en'
      ? `Attached is your vCard file (.vcf) with ${contactCount} contacts. Open the attachment to save them into Outlook or your address book.`
      : `Im Anhang findest du deine Sammel-vCard (.vcf) mit ${contactCount} Kontakten. Öffne den Anhang per Doppelklick, um alle Kontakte in Outlook oder deinem Adressbuch zu speichern.`;

  try {
    await transporter.sendMail({
      from: creds.email.trim(),
      to: to.trim(),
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
          ? `vCard with ${contactCount} contacts sent to ${to.trim()}.`
          : `Sammel-vCard mit ${contactCount} Kontakten wurde an ${to.trim()} gesendet.`,
    };
  } finally {
    transporter.close();
  }
}
