import Papa from 'papaparse';
import * as XLSX from 'xlsx';
import type {
  Contact,
  ContactAddress,
  ContactEmail,
  ContactPhone,
  SupportedInputKind,
} from './types.js';
import { normalizeContact } from './normalize.js';

const STRUCTURED_EXTENSIONS = new Set(['csv', 'tsv', 'xlsx', 'xls', 'vcf', 'vcard', 'json']);
const IMAGE_EXTENSIONS = new Set(['jpg', 'jpeg', 'png', 'webp', 'heic', 'bmp', 'gif']);

export function getFileExtension(fileName: string): string {
  const parts = fileName.toLowerCase().split('.');
  return parts.length > 1 ? parts[parts.length - 1] : '';
}

export function classifyFile(fileName: string): SupportedInputKind {
  const ext = getFileExtension(fileName);
  if (STRUCTURED_EXTENSIONS.has(ext)) return 'structured';
  if (IMAGE_EXTENSIONS.has(ext)) return 'image';
  return 'unstructured';
}

type FieldKey =
  | 'title'
  | 'firstName'
  | 'middleName'
  | 'lastName'
  | 'fullName'
  | 'company'
  | 'department'
  | 'jobTitle'
  | 'email'
  | 'email2'
  | 'mobile'
  | 'businessPhone'
  | 'homePhone'
  | 'street'
  | 'postalCode'
  | 'city'
  | 'state'
  | 'country'
  | 'website'
  | 'birthday'
  | 'notes'
  | 'categories';

const HEADER_ALIASES: Record<FieldKey, string[]> = {
  title: ['anrede', 'titel', 'title', 'prefix', 'salutation'],
  firstName: ['vorname', 'first name', 'firstname', 'given name', 'givenname', 'vname'],
  middleName: ['zweitname', 'middle name', 'middlename', 'weiterer vorname'],
  lastName: ['nachname', 'familienname', 'last name', 'lastname', 'surname', 'nname'],
  fullName: ['name', 'vollständiger name', 'full name', 'fullname', 'anzeigename', 'display name', 'kontakt'],
  company: ['firma', 'unternehmen', 'organisation', 'company', 'organization', 'org', 'betrieb'],
  department: ['abteilung', 'department', 'bereich'],
  jobTitle: ['position', 'beruf', 'funktion', 'rolle', 'job title', 'jobtitle', 'role'],
  email: ['e-mail', 'e mail', 'email', 'e-mail-adresse', 'e mail adresse', 'mail', 'email address', 'e-mail 1', 'e mail 1', 'email 1'],
  email2: ['e-mail 2', 'e mail 2', 'email 2', 'weitere e-mail', 'weitere e mail', 'secondary email', 'private email'],
  mobile: ['mobil', 'handy', 'mobiltelefon', 'mobile', 'mobile phone', 'cell', 'cell phone', 'smartphone'],
  businessPhone: ['telefon', 'telefon geschäftlich', 'geschäftlich', 'phone', 'business phone', 'work phone', 'tel', 'festnetz', 'büro'],
  homePhone: ['telefon privat', 'privat', 'home phone', 'private phone'],
  street: ['straße', 'strasse', 'adresse', 'street', 'address', 'geschäftsadresse straße', 'business street'],
  postalCode: ['plz', 'postleitzahl', 'postal code', 'zip', 'zipcode', 'zip code', 'business postal code'],
  city: ['stadt', 'ort', 'wohnort', 'city', 'town', 'business city'],
  state: ['bundesland', 'region', 'state', 'province', 'business state'],
  country: ['land', 'staat', 'country', 'country/region', 'business country'],
  website: ['website', 'webseite', 'homepage', 'url', 'web', 'internet'],
  birthday: ['geburtstag', 'geburtsdatum', 'birthday', 'dob', 'date of birth'],
  notes: ['notizen', 'notiz', 'bemerkung', 'bemerkungen', 'kommentar', 'notes', 'note', 'comment'],
  categories: ['kategorie', 'kategorien', 'tags', 'gruppe', 'gruppen', 'categories', 'category', 'labels'],
};

function mapHeader(rawHeader: string): FieldKey | null {
  const normalized = rawHeader
    .trim()
    .toLowerCase()
    .replace(/[_-]+/g, ' ')
    .replace(/\s+/g, ' ');
  for (const [key, aliases] of Object.entries(HEADER_ALIASES) as [FieldKey, string[]][]) {
    if (aliases.includes(normalized)) {
      return key;
    }
  }
  // Teilübereinstimmungen für typische Outlook-Spaltennamen
  if (normalized.includes('e-mail') || normalized.includes('e mail') || normalized.includes('email')) return 'email';
  if (normalized.includes('mobil') || normalized.includes('handy') || normalized.includes('cell')) return 'mobile';
  if (normalized.includes('telefon') || normalized.includes('phone') || normalized.includes('tel.')) return 'businessPhone';
  if (normalized.includes('firma') || normalized.includes('company')) return 'company';
  return null;
}

function rowObjectToContact(row: Record<string, unknown>, sourceFile: string): Contact | null {
  const mapped: Partial<Record<FieldKey, string>> = {};
  const extraEmails: ContactEmail[] = [];
  const extraPhones: ContactPhone[] = [];

  for (const [col, rawVal] of Object.entries(row)) {
    const val = rawVal == null ? '' : String(rawVal).trim();
    if (!val) continue;
    const field = mapHeader(col);
    if (!field) continue;

    if (field === 'email' || field === 'email2') {
      extraEmails.push({ address: val });
    } else if (field === 'mobile') {
      extraPhones.push({ number: val, type: 'mobile' });
    } else if (field === 'businessPhone') {
      extraPhones.push({ number: val, type: 'business' });
    } else if (field === 'homePhone') {
      extraPhones.push({ number: val, type: 'home' });
    } else if (!mapped[field]) {
      mapped[field] = val;
    }
  }

  const hasAny =
    Object.keys(mapped).length > 0 || extraEmails.length > 0 || extraPhones.length > 0;
  if (!hasAny) return null;

  const addresses: ContactAddress[] = [];
  if (mapped.street || mapped.postalCode || mapped.city || mapped.state || mapped.country) {
    addresses.push({
      type: 'business',
      street: mapped.street,
      postalCode: mapped.postalCode,
      city: mapped.city,
      state: mapped.state,
      country: mapped.country,
    });
  }

  return normalizeContact(
    {
      title: mapped.title,
      firstName: mapped.firstName,
      middleName: mapped.middleName,
      lastName: mapped.lastName,
      fullName: mapped.fullName,
      company: mapped.company,
      department: mapped.department,
      jobTitle: mapped.jobTitle,
      emails: extraEmails,
      phones: extraPhones,
      addresses,
      website: mapped.website,
      birthday: mapped.birthday,
      notes: mapped.notes,
      categories: mapped.categories
        ? mapped.categories
            .split(/[;,]/)
            .map((c) => c.trim())
            .filter(Boolean)
        : [],
    },
    sourceFile,
  );
}

export function parseCsvText(csvText: string, sourceFile: string): Contact[] {
  const cleaned = csvText.replace(/^\uFEFF/, '').trim();
  if (!cleaned) return [];

  const result = Papa.parse<Record<string, unknown>>(cleaned, {
    header: true,
    skipEmptyLines: true,
    delimitersToGuess: [';', ',', '\t', '|'],
  });

  const contacts: Contact[] = [];
  for (const row of result.data) {
    const c = rowObjectToContact(row, sourceFile);
    if (c) contacts.push(c);
  }
  return contacts;
}

export function parseExcelBuffer(buffer: ArrayBuffer | Uint8Array, sourceFile: string): Contact[] {
  const workbook = XLSX.read(buffer, { type: 'array' });
  const contacts: Contact[] = [];

  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName];
    if (!sheet) continue;
    const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(sheet, {
      defval: '',
      raw: false,
    });
    for (const row of rows) {
      const c = rowObjectToContact(row, sourceFile);
      if (c) contacts.push(c);
    }
  }
  return contacts;
}

function unescapeVCardValue(val: string): string {
  return val
    .replace(/\\n/gi, '\n')
    .replace(/\\,/g, ',')
    .replace(/\\;/g, ';')
    .replace(/\\\\/g, '\\')
    .trim();
}

export function parseVCardText(vcardText: string, sourceFile: string): Contact[] {
  // RFC 6350/2426 line unfolding
  const unfolded = vcardText.replace(/\r\n/g, '\n').replace(/\n[ \t]/g, '');
  const blocks = unfolded.split(/BEGIN:VCARD/i).slice(1);
  const contacts: Contact[] = [];

  for (const block of blocks) {
    const endIdx = block.search(/END:VCARD/i);
    const body = endIdx >= 0 ? block.slice(0, endIdx) : block;
    const lines = body.split('\n').map((l) => l.trim()).filter(Boolean);

    let firstName = '';
    let middleName: string | undefined;
    let lastName = '';
    let title: string | undefined;
    let fullName = '';
    let company: string | undefined;
    let department: string | undefined;
    let jobTitle: string | undefined;
    let website: string | undefined;
    let birthday: string | undefined;
    let notes: string | undefined;
    const categories: string[] = [];
    const emails: ContactEmail[] = [];
    const phones: ContactPhone[] = [];
    const addresses: ContactAddress[] = [];

    for (const line of lines) {
      const colonIdx = line.indexOf(':');
      if (colonIdx === -1) continue;
      const keyPart = line.slice(0, colonIdx).toUpperCase();
      const rawValue = line.slice(colonIdx + 1);
      const [propRaw, ...paramParts] = keyPart.split(';');
      // Strip group prefix like "item1.EMAIL"
      const prop = propRaw.includes('.') ? propRaw.split('.').pop()! : propRaw;
      const params = paramParts.join(';');

      switch (prop) {
        case 'N': {
          const [ln, fn, mn, prefix] = rawValue.split(';').map(unescapeVCardValue);
          if (ln) lastName = ln;
          if (fn) firstName = fn;
          if (mn) middleName = mn;
          if (prefix) title = prefix;
          break;
        }
        case 'FN':
          fullName = unescapeVCardValue(rawValue);
          break;
        case 'ORG': {
          const [org, dept] = rawValue.split(';').map(unescapeVCardValue);
          if (org) company = org;
          if (dept) department = dept;
          break;
        }
        case 'TITLE':
          jobTitle = unescapeVCardValue(rawValue);
          break;
        case 'EMAIL':
          emails.push({ address: unescapeVCardValue(rawValue) });
          break;
        case 'TEL': {
          const isMobile = params.includes('CELL') || params.includes('MOBILE');
          const isHome = params.includes('HOME');
          const isWork = params.includes('WORK');
          phones.push({
            number: unescapeVCardValue(rawValue),
            type: isMobile ? 'mobile' : isHome ? 'home' : isWork ? 'business' : 'other',
          });
          break;
        }
        case 'ADR': {
          const [, , street, city, state, postalCode, country] = rawValue
            .split(';')
            .map(unescapeVCardValue);
          const isHome = params.includes('HOME');
          addresses.push({
            type: isHome ? 'home' : 'business',
            street,
            city,
            state,
            postalCode,
            country,
          });
          break;
        }
        case 'URL':
          website = unescapeVCardValue(rawValue);
          break;
        case 'BDAY':
          birthday = unescapeVCardValue(rawValue);
          break;
        case 'NOTE':
          notes = unescapeVCardValue(rawValue);
          break;
        case 'CATEGORIES':
          categories.push(
            ...rawValue
              .split(',')
              .map(unescapeVCardValue)
              .filter(Boolean),
          );
          break;
      }
    }

    if (firstName || lastName || fullName || company || emails.length || phones.length) {
      contacts.push(
        normalizeContact(
          {
            title,
            firstName,
            middleName,
            lastName,
            fullName,
            company,
            department,
            jobTitle,
            emails,
            phones,
            addresses,
            website,
            birthday,
            notes,
            categories,
          },
          sourceFile,
        ),
      );
    }
  }

  return contacts;
}

export function parseJsonText(jsonText: string, sourceFile: string): Contact[] {
  const parsed = JSON.parse(jsonText);
  const list = Array.isArray(parsed)
    ? parsed
    : Array.isArray(parsed?.contacts)
      ? parsed.contacts
      : [parsed];

  const contacts: Contact[] = [];
  for (const item of list) {
    if (!item || typeof item !== 'object') continue;
    if ('emails' in item || 'phones' in item || 'firstName' in item || 'lastName' in item) {
      contacts.push(normalizeContact(item as Partial<Contact>, sourceFile));
    } else {
      const c = rowObjectToContact(item as Record<string, unknown>, sourceFile);
      if (c) contacts.push(c);
    }
  }
  return contacts;
}

/**
 * Lokaler Heuristik-Parser für unstrukturierten Text (z. B. E-Mail-Signaturen, Copy & Paste)
 * als schneller Offline-Fallback, wenn keine KI-API konfiguriert ist.
 */
export function parseUnstructuredTextHeuristic(text: string, sourceFile: string): Contact[] {
  const normalized = text.replace(/\r\n/g, '\n').trim();
  if (!normalized) return [];

  // Trenne Blöcke bei doppelten Leerzeilen oder Trennlinien (--- / ===)
  const blocks = normalized
    .split(/\n\s*(?:---+|\*\*\*+|===+)\s*\n|\n{2,}/)
    .map((b) => b.trim())
    .filter(Boolean);

  const contacts: Contact[] = [];

  for (const block of blocks) {
    const emailMatches = block.match(/[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/g) ?? [];
    const phoneMatches =
      block.match(/(?:\+|00)?\d[\d\s()/.-]{6,}\d/g)?.filter((m) => m.replace(/\D/g, '').length >= 7) ??
      [];
    const urlMatch = block.match(/(?:https?:\/\/|www\.)[^\s,;<>]+/i)?.[0];

    if (emailMatches.length === 0 && phoneMatches.length === 0) {
      continue;
    }

    const lines = block
      .split('\n')
      .map((l) => l.trim())
      .filter(Boolean);

    // Erste sinnvolle Zeile ohne E-Mail/Telefon/URL als Name interpretieren
    const nameLine = lines.find(
      (l) =>
        !l.includes('@') &&
        !/(?:tel|fax|mobil|mobile|phone|http|www\.)/i.test(l) &&
        !/^\+?\d[\d\s()/.-]{5,}$/.test(l) &&
        l.length <= 60,
    );

    const companyLine = lines.find(
      (l) =>
        l !== nameLine &&
        /(?:gmbh|ag|kg|ohg|ug|inc\.|ltd\.|llc|corp\.|e\.v\.|mbh|gbr|se\b|co\.)/i.test(l),
    );

    const jobLine = lines.find(
      (l) =>
        l !== nameLine &&
        l !== companyLine &&
        !l.includes('@') &&
        !/(?:tel|fax|mobil|mobile|phone|http|www\.|str\.|straße|strasse|\d{5})/i.test(l) &&
        l.length <= 60,
    );

    // Deutsche PLZ + Stadt erkennen
    const addrMatch = block.match(/\b(\d{5})\s+([A-ZÄÖÜ][a-zäöüßA-ZÄÖÜ\s-]{2,30})/);
    const streetLine = lines.find((l) => /(?:str\.|straße|strasse|weg|allee|platz|ring)\s+\d+/i.test(l));

    const phones: ContactPhone[] = phoneMatches.map((raw) => {
      const idx = block.indexOf(raw);
      const context = block.slice(Math.max(0, idx - 20), idx).toLowerCase();
      const isMobile =
        context.includes('mobil') ||
        context.includes('handy') ||
        context.includes('cell') ||
        /^(?:\+49|0049|0)\s*1[567]/.test(raw.trim());
      return {
        number: raw,
        type: isMobile ? 'mobile' : 'business',
      };
    });

    const addresses: ContactAddress[] = [];
    if (streetLine || addrMatch) {
      addresses.push({
        type: 'business',
        street: streetLine,
        postalCode: addrMatch?.[1],
        city: addrMatch?.[2]?.trim(),
      });
    }

    contacts.push(
      normalizeContact(
        {
          fullName: nameLine,
          company: companyLine,
          jobTitle: jobLine,
          emails: emailMatches.map((address) => ({ address })),
          phones,
          addresses,
          website: urlMatch,
        },
        sourceFile,
      ),
    );
  }

  return contacts;
}
