import type {
  Contact,
  ContactAddress,
  ContactEmail,
  ContactPhone,
  PhoneType,
} from './types.js';

const HONORIFICS = [
  'prof. dr.',
  'prof.',
  'dr.',
  'dipl.-ing.',
  'herr',
  'frau',
  'mr.',
  'mrs.',
  'ms.',
];

export function generateId(): string {
  if (typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function') {
    return crypto.randomUUID();
  }
  return `c_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 10)}`;
}

/**
 * Formatiert Telefonnummern sauber (z. B. "0049 170 / 123456" -> "+49 170 123456").
 * Wenn `defaultCountryCode` (z. B. "+49") angegeben ist, werden führende Orts-/Mobilnullen
 * wie "0170 123456" automatisch in "+49 170 123456" umgewandelt.
 */
export function normalizePhone(raw: string, defaultCountryCode?: string): string {
  const trimmed = raw.trim();
  if (!trimmed) return '';
  let cleaned = trimmed.replace(/[^\d+()\s/-]/g, '');
  if (cleaned.startsWith('00')) {
    cleaned = '+' + cleaned.slice(2);
  }
  // Mehrfache Trennzeichen vereinheitlichen
  cleaned = cleaned.replace(/[()/]+/g, ' ').replace(/\s+/g, ' ').trim();

  if (
    defaultCountryCode &&
    defaultCountryCode.startsWith('+') &&
    cleaned.startsWith('0') &&
    !cleaned.startsWith('00') &&
    cleaned.replace(/\D/g, '').length >= 7
  ) {
    cleaned = `${defaultCountryCode} ${cleaned.slice(1).trim()}`;
  }

  return cleaned;
}

/**
 * Reduziert eine Telefonnummer auf vergleichbare Ziffern für die Duplikat-Erkennung.
 */
export function phoneComparisonKey(raw: string): string {
  let digits = raw.replace(/\D/g, '');
  if (digits.startsWith('00')) {
    digits = digits.slice(2);
  }
  // Deutsche Landesvorwahl normalisieren (0170... -> 49170...)
  if (digits.startsWith('0') && !digits.startsWith('00') && digits.length >= 7) {
    digits = '49' + digits.slice(1);
  }
  return digits;
}

/**
 * Zerlegt einen vollständigen Namen in Titel, Vorname, Zweitname und Nachname.
 * Unterstützt auch "Nachname, Vorname".
 */
export function splitFullName(fullName: string): {
  title?: string;
  firstName: string;
  middleName?: string;
  lastName: string;
} {
  let working = fullName.trim().replace(/\s+/g, ' ');
  if (!working) {
    return { firstName: '', lastName: '' };
  }

  let title: string | undefined;
  const lower = working.toLowerCase();
  for (const h of HONORIFICS) {
    if (lower.startsWith(h + ' ')) {
      title = working.slice(0, h.length).trim();
      working = working.slice(h.length).trim();
      break;
    }
  }

  // Format: "Mustermann, Max"
  if (working.includes(',')) {
    const [lastPart, restPart] = working.split(',').map((s) => s.trim());
    const restTokens = (restPart ?? '').split(/\s+/).filter(Boolean);
    return {
      title,
      firstName: restTokens[0] ?? '',
      middleName: restTokens.length > 1 ? restTokens.slice(1).join(' ') : undefined,
      lastName: lastPart ?? '',
    };
  }

  const parts = working.split(/\s+/).filter(Boolean);
  if (parts.length === 1) {
    return { title, firstName: parts[0], lastName: '' };
  }
  if (parts.length === 2) {
    return { title, firstName: parts[0], lastName: parts[1] };
  }
  return {
    title,
    firstName: parts[0],
    middleName: parts.slice(1, -1).join(' '),
    lastName: parts[parts.length - 1],
  };
}

/**
 * Normalisiert Datumsangaben (z. B. "15.04.1988" oder "1988/04/15") auf ISO "YYYY-MM-DD".
 */
export function normalizeBirthday(raw?: string): string | undefined {
  if (!raw) return undefined;
  const s = raw.trim();
  if (!s) return undefined;

  // YYYY-MM-DD
  const iso = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (iso) {
    return `${iso[1]}-${iso[2].padStart(2, '0')}-${iso[3].padStart(2, '0')}`;
  }

  // DD.MM.YYYY or DD/MM/YYYY
  const dmy = s.match(/^(\d{1,2})[./](\d{1,2})[./](\d{4})$/);
  if (dmy) {
    return `${dmy[3]}-${dmy[2].padStart(2, '0')}-${dmy[1].padStart(2, '0')}`;
  }

  // YYYYMMDD (vCard)
  const compact = s.match(/^(\d{4})(\d{2})(\d{2})$/);
  if (compact) {
    return `${compact[1]}-${compact[2]}-${compact[3]}`;
  }

  return undefined;
}

export function isValidEmail(email: string): boolean {
  return /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email.trim());
}

export function computeDisplayName(
  firstName: string,
  lastName: string,
  company?: string,
  fallbackEmail?: string,
): string {
  const full = [firstName, lastName].map((s) => s.trim()).filter(Boolean).join(' ');
  if (full) return full;
  if (company?.trim()) return company.trim();
  if (fallbackEmail?.trim()) return fallbackEmail.trim();
  return 'Unbenannter Kontakt';
}

export function validateContact(contact: Contact): string[] {
  const warnings: string[] = [];
  if (!contact.firstName.trim() && !contact.lastName.trim() && !contact.company?.trim()) {
    warnings.push('missing_name');
  }
  if (contact.emails.length === 0 && contact.phones.length === 0) {
    warnings.push('missing_contact_info');
  }
  for (const e of contact.emails) {
    if (e.address && !isValidEmail(e.address)) {
      warnings.push(`invalid_email:${e.address}`);
    }
  }
  return warnings;
}

/**
 * Erkennt unvollständige "Junk"-Kontakte (ohne Name/Firma, ohne E-Mail/Telefon
 * oder nur ungültige E-Mail ohne weitere Kontaktdaten).
 */
export function isJunkContact(contact: Contact): boolean {
  const hasNameOrCompany = Boolean(
    contact.firstName.trim() || contact.lastName.trim() || contact.company?.trim(),
  );
  if (!hasNameOrCompany) return true;
  if (contact.emails.length === 0 && contact.phones.length === 0) return true;
  const hasValidChannel =
    contact.emails.some((e) => isValidEmail(e.address)) || contact.phones.length > 0;
  return !hasValidChannel;
}

export function normalizeContact(
  partial: Partial<Contact> & { fullName?: string },
  sourceFile: string,
  defaultCountryCode?: string,
): Contact {
  let title = partial.title?.trim() || undefined;
  let firstName = partial.firstName?.trim() || '';
  let middleName = partial.middleName?.trim() || undefined;
  let lastName = partial.lastName?.trim() || '';

  if (!firstName && !lastName && (partial.fullName || partial.displayName)) {
    const split = splitFullName(partial.fullName || partial.displayName || '');
    title = title || split.title;
    firstName = split.firstName;
    middleName = middleName || split.middleName;
    lastName = split.lastName;
  }

  const seenEmails = new Set<string>();
  const emails: ContactEmail[] = [];
  for (const e of partial.emails ?? []) {
    const addr = (e.address ?? '').trim().toLowerCase();
    if (!addr || seenEmails.has(addr)) continue;
    seenEmails.add(addr);
    emails.push({ address: addr, name: e.name?.trim() || undefined });
  }

  const seenPhones = new Set<string>();
  const phones: ContactPhone[] = [];
  for (const p of partial.phones ?? []) {
    const num = normalizePhone(p.number ?? '', defaultCountryCode);
    const key = phoneComparisonKey(num);
    if (!num || !key || seenPhones.has(key)) continue;
    seenPhones.add(key);
    const type: PhoneType =
      p.type === 'mobile' || p.type === 'business' || p.type === 'home' || p.type === 'other'
        ? p.type
        : 'business';
    phones.push({ number: num, type });
  }

  const addresses: ContactAddress[] = (partial.addresses ?? [])
    .map((a) => ({
      type: a.type ?? 'business',
      street: a.street?.trim() || undefined,
      postalCode: a.postalCode?.trim() || undefined,
      city: a.city?.trim() || undefined,
      state: a.state?.trim() || undefined,
      country: a.country?.trim() || undefined,
    }))
    .filter((a) => a.street || a.postalCode || a.city || a.state || a.country);

  const company = partial.company?.trim() || undefined;
  const displayName =
    partial.displayName?.trim() ||
    computeDisplayName(firstName, lastName, company, emails[0]?.address);

  const contact: Contact = {
    id: partial.id || generateId(),
    sourceFile: partial.sourceFile || sourceFile,
    selected: partial.selected ?? true,
    title,
    firstName,
    middleName,
    lastName,
    displayName,
    company,
    department: partial.department?.trim() || undefined,
    jobTitle: partial.jobTitle?.trim() || undefined,
    emails,
    phones,
    addresses,
    website: partial.website?.trim() || undefined,
    photoUrl: partial.photoUrl?.trim() || undefined,
    photoBase64: partial.photoBase64?.trim() || undefined,
    birthday: normalizeBirthday(partial.birthday),
    notes: partial.notes?.trim() || undefined,
    categories: (partial.categories ?? []).map((c) => c.trim()).filter(Boolean),
    warnings: [],
    duplicate: partial.duplicate,
    duplicateAction: partial.duplicateAction ?? 'create',
  };

  contact.warnings = validateContact(contact);
  return contact;
}

export function reapplyCountryCode(contacts: Contact[], defaultCountryCode: string): Contact[] {
  if (!defaultCountryCode) return contacts;
  return contacts.map((c) => ({
    ...c,
    phones: c.phones.map((p) => ({
      ...p,
      number: normalizePhone(p.number, defaultCountryCode),
    })),
  }));
}
