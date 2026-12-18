import JSZip from 'jszip';
import * as XLSX from 'xlsx';
import type { Contact, VCardVersion } from './types.js';

function escapeVCard(val: string): string {
  return val
    .replace(/\\/g, '\\\\')
    .replace(/\n/g, '\\n')
    .replace(/,/g, '\\,')
    .replace(/;/g, '\\;');
}

function buildSingleVCard(c: Contact, version: VCardVersion = '3.0'): string {
  const lines: string[] = ['BEGIN:VCARD', `VERSION:${version}`];

  if (version === '2.1') {
    lines.push(
      `N;CHARSET=UTF-8:${escapeVCard(c.lastName)};${escapeVCard(c.firstName)};${escapeVCard(c.middleName ?? '')};${escapeVCard(c.title ?? '')};`,
      `FN;CHARSET=UTF-8:${escapeVCard(c.displayName)}`,
    );
  } else {
    lines.push(
      `N:${escapeVCard(c.lastName)};${escapeVCard(c.firstName)};${escapeVCard(c.middleName ?? '')};${escapeVCard(c.title ?? '')};`,
      `FN:${escapeVCard(c.displayName)}`,
    );
  }

  if (c.company || c.department) {
    lines.push(`ORG:${escapeVCard(c.company ?? '')};${escapeVCard(c.department ?? '')}`);
  }
  if (c.jobTitle) {
    lines.push(`TITLE:${escapeVCard(c.jobTitle)}`);
  }

  for (const e of c.emails) {
    if (version === '2.1') {
      lines.push(`EMAIL;INTERNET:${escapeVCard(e.address)}`);
    } else {
      lines.push(`EMAIL;TYPE=INTERNET:${escapeVCard(e.address)}`);
    }
  }

  for (const p of c.phones) {
    if (version === '2.1') {
      const tag = p.type === 'mobile' ? 'CELL' : p.type === 'home' ? 'HOME;VOICE' : 'WORK;VOICE';
      lines.push(`TEL;${tag}:${escapeVCard(p.number)}`);
    } else if (version === '4.0') {
      const tag = p.type === 'mobile' ? 'cell' : p.type === 'home' ? 'home,voice' : 'work,voice';
      lines.push(`TEL;TYPE=${tag}:${escapeVCard(p.number)}`);
    } else {
      const tag =
        p.type === 'mobile'
          ? 'CELL'
          : p.type === 'home'
            ? 'HOME,VOICE'
            : p.type === 'business'
              ? 'WORK,VOICE'
              : 'VOICE';
      lines.push(`TEL;TYPE=${tag}:${escapeVCard(p.number)}`);
    }
  }

  for (const a of c.addresses) {
    const typeTag = a.type === 'home' ? 'HOME' : 'WORK';
    const prefix = version === '2.1' ? `ADR;${typeTag};CHARSET=UTF-8` : `ADR;TYPE=${typeTag}`;
    lines.push(
      `${prefix}:;;${escapeVCard(a.street ?? '')};${escapeVCard(a.city ?? '')};${escapeVCard(a.state ?? '')};${escapeVCard(a.postalCode ?? '')};${escapeVCard(a.country ?? '')}`,
    );
  }

  if (c.website) {
    lines.push(`URL:${escapeVCard(c.website)}`);
  }
  if (c.birthday) {
    lines.push(`BDAY:${version === '4.0' ? c.birthday.replace(/-/g, '') : c.birthday}`);
  }
  if (c.notes) {
    lines.push(`NOTE:${escapeVCard(c.notes)}`);
  }
  if (c.categories.length > 0) {
    lines.push(`CATEGORIES:${c.categories.map(escapeVCard).join(',')}`);
  }
  if (c.photoUrl) {
    if (version === '4.0') {
      lines.push(`PHOTO:${c.photoUrl}`);
    } else {
      lines.push(`PHOTO;VALUE=URI:${c.photoUrl}`);
    }
  } else if (c.photoBase64) {
    const match = c.photoBase64.match(/^data:image\/([a-z0-9]+);base64,(.+)$/i);
    if (match) {
      const fmt = match[1].toUpperCase();
      if (version === '4.0') {
        lines.push(`PHOTO:${c.photoBase64}`);
      } else {
        lines.push(`PHOTO;ENCODING=b;TYPE=${fmt}:${match[2]}`);
      }
    }
  }

  lines.push('END:VCARD');
  return lines.join('\r\n');
}

/**
 * Erzeugt eine Multi-vCard (.vcf) in vCard 2.1, 3.0 oder 4.0 für alle übergebenen Kontakte.
 */
export function contactsToVCard(contacts: Contact[], version: VCardVersion = '3.0'): string {
  return contacts.map((c) => buildSingleVCard(c, version)).join('\r\n');
}

function sanitizeFileName(raw: string): string {
  return raw
    .replace(/[<>:"/\\|?*\x00-\x1f]/g, '_')
    .replace(/\s+/g, '_')
    .replace(/_+/g, '_')
    .replace(/^_|_$/g, '')
    .slice(0, 80);
}

/**
 * Erzeugt ein .zip-Archiv mit einer separaten .vcf-Datei pro Kontakt (ideal für klassisches Outlook-Doppelklick).
 */
export async function contactsToIndividualVCardZip(
  contacts: Contact[],
  version: VCardVersion = '3.0',
  naming: 'fullname' | 'lastname_first' | 'company_name' = 'fullname',
): Promise<Uint8Array> {
  const zip = new JSZip();
  const usedNames = new Map<string, number>();

  for (const c of contacts) {
    let base = '';
    if (naming === 'lastname_first') {
      base = [c.lastName, c.firstName].filter(Boolean).join('_') || c.displayName;
    } else if (naming === 'company_name') {
      base = [c.company, c.displayName].filter(Boolean).join('_') || c.displayName;
    } else {
      base = c.displayName;
    }

    const clean = sanitizeFileName(base) || 'Kontakt';
    const count = (usedNames.get(clean.toLowerCase()) ?? 0) + 1;
    usedNames.set(clean.toLowerCase(), count);
    const fileName = count === 1 ? `${clean}.vcf` : `${clean}_${count}.vcf`;

    zip.file(fileName, buildSingleVCard(c, version));
  }

  return zip.generateAsync({ type: 'uint8array' });
}

function escapeCsvCell(val: string): string {
  if (/[",;\r\n]/.test(val)) {
    return `"${val.replace(/"/g, '""')}"`;
  }
  return val;
}

/**
 * Erzeugt eine Outlook-kompatible CSV-Datei (UTF-8 mit BOM).
 */
export function contactsToOutlookCsv(contacts: Contact[]): string {
  const headers = [
    'Title',
    'First Name',
    'Middle Name',
    'Last Name',
    'Company',
    'Department',
    'Job Title',
    'E-mail Address',
    'E-mail 2 Address',
    'Mobile Phone',
    'Business Phone',
    'Home Phone',
    'Business Street',
    'Business Postal Code',
    'Business City',
    'Business State',
    'Business Country/Region',
    'Web Page',
    'Birthday',
    'Categories',
    'Notes',
  ];

  const rows = contacts.map((c) => {
    const mobile = c.phones.find((p) => p.type === 'mobile')?.number ?? '';
    const business = c.phones.find((p) => p.type === 'business')?.number ?? '';
    const home = c.phones.find((p) => p.type === 'home')?.number ?? '';
    const addr = c.addresses.find((a) => a.type === 'business') ?? c.addresses[0];

    return [
      c.title ?? '',
      c.firstName,
      c.middleName ?? '',
      c.lastName,
      c.company ?? '',
      c.department ?? '',
      c.jobTitle ?? '',
      c.emails[0]?.address ?? '',
      c.emails[1]?.address ?? '',
      mobile,
      business,
      home,
      addr?.street ?? '',
      addr?.postalCode ?? '',
      addr?.city ?? '',
      addr?.state ?? '',
      addr?.country ?? '',
      c.website ?? '',
      c.birthday ?? '',
      c.categories.join(';'),
      c.notes ?? '',
    ]
      .map(escapeCsvCell)
      .join(',');
  });

  return '\uFEFF' + [headers.join(','), ...rows].join('\r\n');
}

/**
 * Erzeugt eine Google-Kontakte-kompatible CSV-Datei.
 */
export function contactsToGoogleCsv(contacts: Contact[]): string {
  const headers = [
    'First Name',
    'Middle Name',
    'Last Name',
    'Organization Name',
    'Organization Title',
    'Organization Department',
    'E-mail 1 - Value',
    'E-mail 2 - Value',
    'Phone 1 - Type',
    'Phone 1 - Value',
    'Phone 2 - Type',
    'Phone 2 - Value',
    'Address 1 - Street',
    'Address 1 - Postal Code',
    'Address 1 - City',
    'Address 1 - Country',
    'Website 1 - Value',
    'Birthday',
    'Notes',
    'Labels',
  ];

  const phoneLabel = (t?: Contact['phones'][number]['type']) =>
    t === 'mobile' ? 'Mobile' : t === 'home' ? 'Home' : 'Work';

  const rows = contacts.map((c) => {
    const addr = c.addresses[0];
    return [
      c.firstName,
      c.middleName ?? '',
      c.lastName,
      c.company ?? '',
      c.jobTitle ?? '',
      c.department ?? '',
      c.emails[0]?.address ?? '',
      c.emails[1]?.address ?? '',
      c.phones[0] ? phoneLabel(c.phones[0].type) : '',
      c.phones[0]?.number ?? '',
      c.phones[1] ? phoneLabel(c.phones[1].type) : '',
      c.phones[1]?.number ?? '',
      addr?.street ?? '',
      addr?.postalCode ?? '',
      addr?.city ?? '',
      addr?.country ?? '',
      c.website ?? '',
      c.birthday ?? '',
      c.notes ?? '',
      c.categories.join(' ::: '),
    ]
      .map(escapeCsvCell)
      .join(',');
  });

  return '\uFEFF' + [headers.join(','), ...rows].join('\r\n');
}

/**
 * Erzeugt eine Excel-Arbeitsmappe (.xlsx) mit allen Kontakten.
 */
export function contactsToExcelBuffer(contacts: Contact[]): Uint8Array {
  const data = contacts.map((c) => {
    const mobile = c.phones.find((p) => p.type === 'mobile')?.number ?? '';
    const business = c.phones.find((p) => p.type === 'business')?.number ?? '';
    const home = c.phones.find((p) => p.type === 'home')?.number ?? '';
    const addr = c.addresses.find((a) => a.type === 'business') ?? c.addresses[0];
    return {
      Anrede: c.title ?? '',
      Vorname: c.firstName,
      Zweitname: c.middleName ?? '',
      Nachname: c.lastName,
      Firma: c.company ?? '',
      Abteilung: c.department ?? '',
      Position: c.jobTitle ?? '',
      'E-Mail': c.emails[0]?.address ?? '',
      'E-Mail 2': c.emails[1]?.address ?? '',
      Mobil: mobile,
      'Telefon Geschäftlich': business,
      'Telefon Privat': home,
      Straße: addr?.street ?? '',
      PLZ: addr?.postalCode ?? '',
      Stadt: addr?.city ?? '',
      Land: addr?.country ?? '',
      Website: c.website ?? '',
      Geburtstag: c.birthday ?? '',
      Kategorien: c.categories.join('; '),
      Notizen: c.notes ?? '',
    };
  });

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.json_to_sheet(data);
  XLSX.utils.book_append_sheet(wb, ws, 'Kontakte');
  const buf = XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
  return new Uint8Array(buf);
}

/**
 * Erzeugt eine Thunderbird LDIF-Datei (.ldif).
 */
export function contactsToLdif(contacts: Contact[]): string {
  return contacts
    .map((c, idx) => {
      const uid = c.emails[0]?.address || `kontakt_${idx + 1}`;
      const lines = [
        `dn: cn=${c.displayName},mail=${uid}`,
        'objectclass: top',
        'objectclass: person',
        'objectclass: organizationalPerson',
        'objectclass: inetOrgPerson',
        'objectclass: mozillaAbPersonAlpha',
        `cn: ${c.displayName}`,
      ];
      if (c.firstName) lines.push(`givenName: ${c.firstName}`);
      if (c.lastName) lines.push(`sn: ${c.lastName}`);
      if (c.emails[0]) lines.push(`mail: ${c.emails[0].address}`);
      if (c.emails[1]) lines.push(`mozillaSecondEmail: ${c.emails[1].address}`);
      const mobile = c.phones.find((p) => p.type === 'mobile')?.number;
      const biz = c.phones.find((p) => p.type === 'business')?.number;
      const home = c.phones.find((p) => p.type === 'home')?.number;
      if (mobile) lines.push(`mobile: ${mobile}`);
      if (biz) lines.push(`telephoneNumber: ${biz}`);
      if (home) lines.push(`homePhone: ${home}`);
      if (c.company) lines.push(`o: ${c.company}`);
      if (c.department) lines.push(`ou: ${c.department}`);
      if (c.jobTitle) lines.push(`title: ${c.jobTitle}`);
      const addr = c.addresses[0];
      if (addr?.street) lines.push(`street: ${addr.street}`);
      if (addr?.postalCode) lines.push(`postalCode: ${addr.postalCode}`);
      if (addr?.city) lines.push(`l: ${addr.city}`);
      if (addr?.country) lines.push(`c: ${addr.country}`);
      if (c.website) lines.push(`mozillaWorkUrl: ${c.website}`);
      if (c.notes) lines.push(`description: ${c.notes.replace(/\n/g, ' ')}`);
      return lines.join('\n');
    })
    .join('\n\n');
}

function escapeHtml(raw: string): string {
  return raw
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/**
 * Erzeugt ein druckfertiges HTML-Dokument für den PDF-Export.
 */
export function contactsToPrintableHtml(
  contacts: Contact[],
  title = 'Kontakt-Import — Kontaktliste',
): string {
  const rows = contacts
    .map(
      (c) => `
      <tr>
        <td><strong>${escapeHtml(c.displayName)}</strong>${c.jobTitle ? `<div class="sub">${escapeHtml(c.jobTitle)}</div>` : ''}</td>
        <td>${escapeHtml(c.company ?? '—')}</td>
        <td>${c.emails.map((e) => escapeHtml(e.address)).join('<br/>') || '—'}</td>
        <td>${c.phones.map((p) => escapeHtml(p.number)).join('<br/>') || '—'}</td>
        <td>${escapeHtml(
          c.addresses[0]
            ? [c.addresses[0].street, c.addresses[0].postalCode, c.addresses[0].city]
                .filter(Boolean)
                .join(', ')
            : '—',
        )}</td>
      </tr>`,
    )
    .join('');

  return `<!doctype html>
<html lang="de">
<head>
  <meta charset="utf-8" />
  <title>${escapeHtml(title)}</title>
  <style>
    body { font-family: 'Segoe UI', Arial, sans-serif; color: #1f2937; margin: 28px; font-size: 11px; }
    h1 { color: #0078d4; font-size: 18px; margin-bottom: 4px; }
    .meta { color: #6b7280; margin-bottom: 16px; font-size: 10px; }
    table { width: 100%; border-collapse: collapse; }
    th { background: #f3f4f6; text-align: left; padding: 7px 8px; border-bottom: 2px solid #0078d4; font-size: 10px; text-transform: uppercase; }
    td { padding: 7px 8px; border-bottom: 1px solid #e5e7eb; vertical-align: top; }
    .sub { color: #6b7280; font-size: 10px; margin-top: 2px; }
    @media print { body { margin: 12mm; } tr { page-break-inside: avoid; } }
  </style>
</head>
<body>
  <h1>${escapeHtml(title)}</h1>
  <div class="meta">${contacts.length} Kontakte · Erstellt mit Kontakt-Import am ${new Date().toLocaleDateString('de-DE')}</div>
  <table>
    <thead>
      <tr><th>Name</th><th>Firma</th><th>E-Mail</th><th>Telefon</th><th>Adresse</th></tr>
    </thead>
    <tbody>${rows}</tbody>
  </table>
</body>
</html>`;
}

/**
 * Konvertiert einen internen Kontakt in das Microsoft Graph API Kontakt-Payload.
 */
export function toGraphContactPayload(
  contact: Contact,
  extraCategories: string[] = [],
): Record<string, unknown> {
  const categories = Array.from(
    new Set([...contact.categories, ...extraCategories].map((c) => c.trim()).filter(Boolean)),
  );

  const mobilePhone = contact.phones.find((p) => p.type === 'mobile')?.number;
  const businessPhones = contact.phones
    .filter((p) => p.type === 'business' || p.type === 'other')
    .map((p) => p.number)
    .slice(0, 2);
  const homePhones = contact.phones
    .filter((p) => p.type === 'home')
    .map((p) => p.number)
    .slice(0, 2);

  const businessAddress = contact.addresses.find((a) => a.type === 'business');
  const homeAddress = contact.addresses.find((a) => a.type === 'home');
  const otherAddress = contact.addresses.find((a) => a.type === 'other');

  const formatAddr = (a?: Contact['addresses'][number]) =>
    a
      ? {
          street: a.street ?? '',
          city: a.city ?? '',
          state: a.state ?? '',
          postalCode: a.postalCode ?? '',
          countryOrRegion: a.country ?? '',
        }
      : undefined;

  const payload: Record<string, unknown> = {
    title: contact.title || undefined,
    givenName: contact.firstName || undefined,
    middleName: contact.middleName || undefined,
    surname: contact.lastName || undefined,
    displayName: contact.displayName,
    companyName: contact.company || undefined,
    department: contact.department || undefined,
    jobTitle: contact.jobTitle || undefined,
    emailAddresses: contact.emails.slice(0, 3).map((e) => ({
      address: e.address,
      name: e.name || contact.displayName,
    })),
    mobilePhone: mobilePhone || undefined,
    businessPhones,
    homePhones,
    businessAddress: formatAddr(businessAddress),
    homeAddress: formatAddr(homeAddress),
    otherAddress: formatAddr(otherAddress),
    businessHomePage: contact.website || undefined,
    birthday: contact.birthday ? `${contact.birthday}T00:00:00Z` : undefined,
    personalNotes: contact.notes || undefined,
    categories,
  };

  return Object.fromEntries(Object.entries(payload).filter(([, v]) => v !== undefined));
}
