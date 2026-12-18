import type { Contact } from './types.js';

function escapeVCard(val: string): string {
  return val
    .replace(/\\/g, '\\\\')
    .replace(/\n/g, '\\n')
    .replace(/,/g, '\\,')
    .replace(/;/g, '\\;');
}

/**
 * Erzeugt eine Multi-vCard 3.0 (.vcf) für alle übergebenen Kontakte.
 */
export function contactsToVCard(contacts: Contact[]): string {
  return contacts
    .map((c) => {
      const lines: string[] = [
        'BEGIN:VCARD',
        'VERSION:3.0',
        `N:${escapeVCard(c.lastName)};${escapeVCard(c.firstName)};${escapeVCard(c.middleName ?? '')};${escapeVCard(c.title ?? '')};`,
        `FN:${escapeVCard(c.displayName)}`,
      ];

      if (c.company || c.department) {
        lines.push(`ORG:${escapeVCard(c.company ?? '')};${escapeVCard(c.department ?? '')}`);
      }
      if (c.jobTitle) {
        lines.push(`TITLE:${escapeVCard(c.jobTitle)}`);
      }
      for (const e of c.emails) {
        lines.push(`EMAIL;TYPE=INTERNET:${escapeVCard(e.address)}`);
      }
      for (const p of c.phones) {
        const typeTag =
          p.type === 'mobile'
            ? 'CELL'
            : p.type === 'home'
              ? 'HOME,VOICE'
              : p.type === 'business'
                ? 'WORK,VOICE'
                : 'VOICE';
        lines.push(`TEL;TYPE=${typeTag}:${escapeVCard(p.number)}`);
      }
      for (const a of c.addresses) {
        const typeTag = a.type === 'home' ? 'HOME' : 'WORK';
        lines.push(
          `ADR;TYPE=${typeTag}:;;${escapeVCard(a.street ?? '')};${escapeVCard(a.city ?? '')};${escapeVCard(a.state ?? '')};${escapeVCard(a.postalCode ?? '')};${escapeVCard(a.country ?? '')}`,
        );
      }
      if (c.website) {
        lines.push(`URL:${escapeVCard(c.website)}`);
      }
      if (c.birthday) {
        lines.push(`BDAY:${c.birthday}`);
      }
      if (c.notes) {
        lines.push(`NOTE:${escapeVCard(c.notes)}`);
      }
      if (c.categories.length > 0) {
        lines.push(`CATEGORIES:${c.categories.map(escapeVCard).join(',')}`);
      }
      lines.push('END:VCARD');
      return lines.join('\r\n');
    })
    .join('\r\n');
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
 * Konvertiert einen internen Kontakt in das Microsoft Graph API Kontakt-Payload.
 * https://learn.microsoft.com/en-us/graph/api/resources/contact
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

  // Entferne undefined-Felder für saubere Graph-API-Requests
  return Object.fromEntries(Object.entries(payload).filter(([, v]) => v !== undefined));
}
