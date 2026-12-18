import nodemailer from 'nodemailer';

export interface SendVCardEmailParams {
  to: string;
  contactCount: number;
  vcardContent: string;
  language?: 'de' | 'en';
}

export interface SendEmailResult {
  sent: boolean;
  provider: 'resend' | 'smtp' | 'unconfigured';
  message: string;
}

export async function sendVCardEmail(params: SendVCardEmailParams): Promise<SendEmailResult> {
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
  if (resendKey) {
    const res = await fetch('https://api.resend.com/emails', {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        Authorization: `Bearer ${resendKey}`,
      },
      body: JSON.stringify({
        from,
        to: [params.to],
        subject,
        html,
        attachments: [
          {
            filename: 'kontakte.vcf',
            content: Buffer.from(params.vcardContent, 'utf-8').toString('base64'),
          },
        ],
      }),
    });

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
  if (smtpHost) {
    const transporter = nodemailer.createTransport({
      host: smtpHost,
      port: Number(process.env.SMTP_PORT || 587),
      secure: Number(process.env.SMTP_PORT || 587) === 465,
      auth: process.env.SMTP_USER
        ? {
            user: process.env.SMTP_USER,
            pass: process.env.SMTP_PASS,
          }
        : undefined,
    });

    await transporter.sendMail({
      from,
      to: params.to,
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

    return {
      sent: true,
      provider: 'smtp',
      message: isEn ? 'Email sent via SMTP.' : 'E-Mail erfolgreich per SMTP versendet.',
    };
  }

  return {
    sent: false,
    provider: 'unconfigured',
    message: isEn
      ? 'No email provider configured (set RESEND_API_KEY or SMTP_HOST in backend .env). You can still download the .vcf file locally.'
      : 'Kein E-Mail-Provider im Backend konfiguriert (RESEND_API_KEY oder SMTP_HOST in .env setzen). Du kannst die .vcf-Datei jederzeit lokal speichern.',
  };
}
