import Papa from 'papaparse';
import * as XLSX from 'xlsx';
import { decodeTextBuffer } from './encoding.js';
import { isValidEmail, normalizeBirthday, normalizeContact } from './normalize.js';
import type {
  Contact,
  ContactAddress,
  ContactEmail,
  ContactPhone,
  MappableField,
  SheetPreview,
  TabularInspection,
} from './types.js';

export const HEADER_ALIAS_MAP: Record<Exclude<MappableField, 'ignore'>, string[]> = {
  title: ['anrede', 'titel', 'title', 'prefix', 'salutation', 'name prefix'],
  firstName: ['vorname', 'first name', 'firstname', 'given name', 'givenname', 'vname'],
  middleName: ['zweitname', 'middle name', 'middlename', 'weiterer vorname', 'additional name'],
  lastName: ['nachname', 'familienname', 'last name', 'lastname', 'surname', 'family name', 'nname'],
  fullName: ['name', 'vollständiger name', 'full name', 'fullname', 'anzeigename', 'display name', 'kontakt', 'kontaktperson', 'file as'],
  company: ['firma', 'firmenname', 'kundenname', 'unternehmen', 'organisation', 'company', 'organization', 'org', 'betrieb', 'organization 1 name', 'organization name', 'account name'],
  department: ['abteilung', 'department', 'bereich', 'organization 1 department', 'organization department'],
  jobTitle: ['position', 'beruf', 'funktion', 'rolle', 'job title', 'jobtitle', 'role', 'organization 1 title', 'organization title'],
  email: ['e-mail', 'e mail', 'email', 'e-mail-adresse', 'e mail adresse', 'e-mail-adresse 1', 'e mail adresse 1', 'mailadresse', 'mail', 'email address', 'e-mail 1', 'e mail 1', 'email 1', 'e mail 1 value', 'email 1 value', 'primary email'],
  email2: ['e-mail 2', 'e mail 2', 'email 2', 'e mail 2 value', 'email 2 value', 'weitere e-mail', 'weitere e mail', 'secondary email', 'private email'],
  mobile: ['mobil', 'mobilnummer', 'handy', 'handynummer', 'mobiltelefon', 'mobile', 'mobile phone', 'cell', 'cell phone', 'smartphone', 'phone 1 value', 'mobile number'],
  businessPhone: ['telefon', 'telefon geschäftlich', 'geschäftstelefon', 'geschäftlich', 'phone', 'business phone', 'work phone', 'tel', 'festnetz', 'büro', 'phone 2 value', 'direct phone', 'fax', 'telefax'],
  homePhone: ['telefon privat', 'privattelefon', 'privat', 'home phone', 'private phone'],
  street: ['straße', 'strasse', 'anschrift', 'hausnummer', 'adresse', 'street', 'address', 'geschäftsadresse straße', 'business street', 'home street', 'address 1 street', 'address 1 formatted', 'street address'],
  postalCode: ['plz', 'postleitzahl', 'postal code', 'zip', 'zipcode', 'zip code', 'business postal code', 'home postal code', 'address 1 postal code'],
  city: ['stadt', 'ort', 'wohnort', 'city', 'town', 'business city', 'home city', 'address 1 city'],
  state: ['bundesland', 'region', 'state', 'province', 'business state', 'address 1 region'],
  country: ['land', 'staat', 'country', 'country/region', 'business country', 'address 1 country'],
  website: ['website', 'webseite', 'homepage', 'url', 'web', 'internet', 'web page', 'website 1 value'],
  birthday: ['geburtstag', 'geburtsdatum', 'birthday', 'dob', 'date of birth'],
  notes: ['notizen', 'notiz', 'bemerkung', 'bemerkungen', 'kommentar', 'notes', 'note', 'comment', 'description'],
  categories: ['kategorie', 'kategorien', 'tags', 'gruppe', 'gruppen', 'categories', 'category', 'labels', 'group membership'],
  photoUrl: ['photo', 'foto', 'avatar', 'photo url', 'bild', 'image url', 'bild url', 'profilbild'],
};

export function matchHeaderToField(rawHeader: string): MappableField {
  const normalized = rawHeader
    .trim()
    .toLowerCase()
    .replace(/[_-]+/g, ' ')
    .replace(/\s+/g, ' ');

  if (!normalized) return 'ignore';

  for (const [field, aliases] of Object.entries(HEADER_ALIAS_MAP) as Array<
    [Exclude<MappableField, 'ignore'>, string[]]
  >) {
    if (aliases.includes(normalized)) {
      return field;
    }
  }

  // Teilübereinstimmungen
  if (normalized.includes('e-mail 2') || normalized.includes('e mail 2') || normalized.includes('email 2')) {
    return 'email2';
  }
  if (normalized.includes('e-mail') || normalized.includes('e mail') || normalized.includes('email')) {
    return 'email';
  }
  if (normalized.includes('mobil') || normalized.includes('handy') || normalized.includes('cell')) {
    return 'mobile';
  }
  if (normalized.includes('home phone') || normalized.includes('privat')) {
    return 'homePhone';
  }
  if (normalized.includes('telefon') || normalized.includes('phone') || normalized.includes('tel.')) {
    return 'businessPhone';
  }
  if (normalized.includes('firma') || normalized.includes('company') || normalized.includes('organization')) {
    return 'company';
  }
  if (normalized.includes('photo') || normalized.includes('foto') || normalized.includes('avatar')) {
    return 'photoUrl';
  }
  if (normalized.includes('geburt') || normalized.includes('birthday')) {
    return 'birthday';
  }

  return 'ignore';
}

function inferFieldFromSamples(values: string[], usedFields: Set<MappableField>): MappableField {
  const nonEmpty = values.map((v) => v.trim()).filter(Boolean);
  if (nonEmpty.length === 0) return 'ignore';

  const emailCount = nonEmpty.filter((v) => isValidEmail(v)).length;
  if (emailCount >= Math.max(1, Math.floor(nonEmpty.length * 0.5))) {
    return usedFields.has('email') ? 'email2' : 'email';
  }

  const photoUrlCount = nonEmpty.filter((v) =>
    /^https?:\/\/.+\.(?:jpg|jpeg|png|webp|gif)(?:\?.*)?$/i.test(v),
  ).length;
  if (photoUrlCount >= Math.max(1, Math.floor(nonEmpty.length * 0.5)) && !usedFields.has('photoUrl')) {
    return 'photoUrl';
  }

  const urlCount = nonEmpty.filter((v) => /^(?:https?:\/\/|www\.)/i.test(v)).length;
  if (urlCount >= Math.max(1, Math.floor(nonEmpty.length * 0.5)) && !usedFields.has('website')) {
    return 'website';
  }

  const phoneCount = nonEmpty.filter((v) => {
    const digits = v.replace(/\D/g, '');
    return digits.length >= 7 && /^[+\d\s()./-]+$/.test(v);
  }).length;
  if (phoneCount >= Math.max(1, Math.floor(nonEmpty.length * 0.5))) {
    const looksMobile = nonEmpty.some((v) => /^(?:\+49|0049|0)\s*1[567]/.test(v));
    if (looksMobile && !usedFields.has('mobile')) return 'mobile';
    return usedFields.has('businessPhone') ? 'mobile' : 'businessPhone';
  }

  const birthdayCount = nonEmpty.filter((v) => Boolean(normalizeBirthday(v))).length;
  if (birthdayCount >= Math.max(1, Math.floor(nonEmpty.length * 0.6)) && !usedFields.has('birthday')) {
    return 'birthday';
  }

  const plzCount = nonEmpty.filter((v) => /^\d{5}$/.test(v)).length;
  if (plzCount >= Math.max(1, Math.floor(nonEmpty.length * 0.6)) && !usedFields.has('postalCode')) {
    return 'postalCode';
  }

  const companyCount = nonEmpty.filter((v) =>
    /(?:gmbh|ag\b|kg\b|ug\b|inc\.|ltd\.|llc|corp\.|e\.v\.|mbh)/i.test(v),
  ).length;
  if (companyCount >= 1 && !usedFields.has('company')) {
    return 'company';
  }

  // Name heuristics when no header row exists
  if (!usedFields.has('fullName') && !usedFields.has('firstName')) {
    const twoWords = nonEmpty.filter((v) => /^[A-ZÄÖÜ][a-zäöüß-]+\s+[A-ZÄÖÜ][a-zäöüß-]+/.test(v)).length;
    if (twoWords >= Math.max(1, Math.floor(nonEmpty.length * 0.5))) {
      return 'fullName';
    }
    if (!usedFields.has('firstName')) return 'firstName';
  } else if (usedFields.has('firstName') && !usedFields.has('lastName')) {
    return 'lastName';
  }

  return 'ignore';
}

export function suggestColumnMapping(
  headers: string[],
  sampleRows: string[][],
  hasHeaderRow: boolean,
): Record<number, MappableField> {
  const mapping: Record<number, MappableField> = {};
  const used = new Set<MappableField>();
  const colCount = Math.max(
    headers.length,
    ...sampleRows.map((r) => r.length),
    0,
  );

  for (let i = 0; i < colCount; i++) {
    let field: MappableField = 'ignore';
    if (hasHeaderRow && headers[i]) {
      const candidate = matchHeaderToField(headers[i]);
      if (candidate !== 'ignore') {
        if (candidate === 'email' && used.has('email')) {
          field = 'email2';
        } else if (candidate === 'businessPhone' && used.has('businessPhone')) {
          field = used.has('mobile') ? 'homePhone' : 'mobile';
        } else {
          field = candidate;
        }
      }
    }

    if (field === 'ignore') {
      const samples = sampleRows.slice(0, 6).map((r) => r[i] ?? '');
      field = inferFieldFromSamples(samples, used);
    }

    if (field !== 'ignore') {
      used.add(field);
    }
    mapping[i] = field;
  }

  return mapping;
}

export function inspectTabularBuffer(
  buffer: ArrayBuffer | Uint8Array,
  fileName: string,
): TabularInspection {
  const ext = fileName.toLowerCase().split('.').pop() || '';
  const isCsv = ext === 'csv' || ext === 'tsv';

  if (isCsv) {
    const decoded = decodeTextBuffer(buffer);
    const cleaned = decoded.text.trim();
    const parsed = cleaned
      ? Papa.parse<string[]>(cleaned, {
          header: false,
          skipEmptyLines: true,
          delimitersToGuess: [';', ',', '\t', '|'],
        })
      : { data: [] };

    const rows = (parsed.data ?? []).map((r) => r.map((c) => (c == null ? '' : String(c).trim())));
    const headers = rows[0] ?? [];
    const dataRows = rows.slice(1);

    const sheet: SheetPreview = {
      sheetName: 'CSV',
      headers,
      rows,
      rowCount: Math.max(0, dataRows.length),
      suggestedMapping: suggestColumnMapping(headers, dataRows, true),
    };

    return {
      fileName,
      fileKind: 'csv',
      detectedEncoding: decoded.encoding,
      encodingRepaired: decoded.repaired,
      sheets: [sheet],
    };
  }

  const workbook = XLSX.read(buffer, { type: 'array' });
  const sheets: SheetPreview[] = [];

  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName];
    if (!sheet) continue;
    const rawMatrix = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
      header: 1,
      defval: '',
      raw: false,
    });
    const rows = rawMatrix
      .map((r) => (Array.isArray(r) ? r.map((c) => (c == null ? '' : String(c).trim())) : []))
      .filter((r) => r.some((cell) => cell !== ''));

    if (rows.length === 0) continue;

    const headers = rows[0] ?? [];
    const dataRows = rows.slice(1);

    sheets.push({
      sheetName,
      headers,
      rows,
      rowCount: Math.max(0, dataRows.length),
      suggestedMapping: suggestColumnMapping(headers, dataRows, true),
    });
  }

  return {
    fileName,
    fileKind: 'excel',
    detectedEncoding: 'xlsx',
    encodingRepaired: false,
    sheets,
  };
}

export function inspectRawSheets(
  fileName: string,
  rawSheets: Array<{ name: string; rows: string[][] }>,
  fileKind: 'csv' | 'excel' | 'accdb' = 'accdb',
): TabularInspection {
  const sheets: SheetPreview[] = [];

  for (const raw of rawSheets) {
    const rows = raw.rows
      .map((r) => r.map((c) => (c == null ? '' : String(c).trim())))
      .filter((r) => r.some((cell) => cell !== ''));
    if (rows.length === 0) continue;

    const headers = rows[0] ?? [];
    const dataRows = rows.slice(1);
    sheets.push({
      sheetName: raw.name,
      headers,
      rows,
      rowCount: Math.max(0, dataRows.length),
      suggestedMapping: suggestColumnMapping(headers, dataRows, true),
    });
  }

  return {
    fileName,
    fileKind,
    detectedEncoding: fileKind === 'accdb' ? 'access-db' : 'utf-8',
    encodingRepaired: false,
    sheets,
  };
}

export function buildContactsFromTable(
  rows: string[][],
  mapping: Record<number, MappableField>,
  hasHeaderRow: boolean,
  sourceFile: string,
  defaultCountryCode?: string,
): Contact[] {
  const dataRows = hasHeaderRow ? rows.slice(1) : rows;
  const contacts: Contact[] = [];

  for (const row of dataRows) {
    const mapped: Partial<Record<Exclude<MappableField, 'ignore'>, string>> = {};
    const emails: ContactEmail[] = [];
    const phones: ContactPhone[] = [];

    for (const [colIndexStr, field] of Object.entries(mapping)) {
      if (field === 'ignore') continue;
      const idx = Number(colIndexStr);
      const val = (row[idx] ?? '').trim();
      if (!val) continue;

      if (field === 'email' || field === 'email2') {
        emails.push({ address: val });
      } else if (field === 'mobile') {
        phones.push({ number: val, type: 'mobile' });
      } else if (field === 'businessPhone') {
        phones.push({ number: val, type: 'business' });
      } else if (field === 'homePhone') {
        phones.push({ number: val, type: 'home' });
      } else if (!mapped[field]) {
        mapped[field] = val;
      }
    }

    const hasAny =
      Object.keys(mapped).length > 0 || emails.length > 0 || phones.length > 0;
    if (!hasAny) continue;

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

    contacts.push(
      normalizeContact(
        {
          title: mapped.title,
          firstName: mapped.firstName,
          middleName: mapped.middleName,
          lastName: mapped.lastName,
          fullName: mapped.fullName,
          company: mapped.company,
          department: mapped.department,
          jobTitle: mapped.jobTitle,
          emails,
          phones,
          addresses,
          website: mapped.website,
          photoUrl: mapped.photoUrl,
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
        defaultCountryCode,
      ),
    );
  }

  return contacts;
}

export function createSampleCsvText(): string {
  const rows = [
    [
      'Anrede',
      'Vorname',
      'Nachname',
      'Firma',
      'Abteilung',
      'Position',
      'E-Mail',
      'Mobil',
      'Telefon',
      'Straße',
      'PLZ',
      'Stadt',
      'Land',
      'Geburtstag',
      'Website',
      'Kategorien',
      'Notizen',
    ],
    [
      'Dr.',
      'Anna',
      'Weber',
      'Nordwind Solutions GmbH',
      'Geschäftsführung',
      'CEO',
      'anna.weber@nordwind.de',
      '+49 170 4455661',
      '+49 40 882210',
      'Elbchaussee 42',
      '22765',
      'Hamburg',
      'Deutschland',
      '14.06.1984',
      'https://nordwind.de',
      'Messe 2026;VIP',
      'Erstkontakt Hamburg',
    ],
    [
      '',
      'Markus',
      'Hoffmann',
      'Musterwerk AG',
      'Vertrieb',
      'Key Account Manager',
      'm.hoffmann@musterwerk.de',
      '0171 9988223',
      '+49 89 3311220',
      'Maximilianstr. 18',
      '80539',
      'München',
      'Deutschland',
      '03.11.1990',
      'https://musterwerk.de',
      'Kunden',
      'Angebot Q2 angefragt',
    ],
  ];
  return '\uFEFF' + rows.map((r) => r.map((c) => `"${c.replace(/"/g, '""')}"`).join(';')).join('\r\n');
}

export function createSampleExcelBuffer(): Uint8Array {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([
    [
      'Anrede',
      'Vorname',
      'Nachname',
      'Firma',
      'Abteilung',
      'Position',
      'E-Mail',
      'Mobil',
      'Telefon',
      'Straße',
      'PLZ',
      'Stadt',
      'Land',
      'Geburtstag',
      'Website',
      'Kategorien',
      'Notizen',
    ],
    [
      'Dr.',
      'Anna',
      'Weber',
      'Nordwind Solutions GmbH',
      'Geschäftsführung',
      'CEO',
      'anna.weber@nordwind.de',
      '+49 170 4455661',
      '+49 40 882210',
      'Elbchaussee 42',
      '22765',
      'Hamburg',
      'Deutschland',
      '14.06.1984',
      'https://nordwind.de',
      'Messe 2026;VIP',
      'Erstkontakt Hamburg',
    ],
    [
      '',
      'Markus',
      'Hoffmann',
      'Musterwerk AG',
      'Vertrieb',
      'Key Account Manager',
      'm.hoffmann@musterwerk.de',
      '0171 9988223',
      '+49 89 3311220',
      'Maximilianstr. 18',
      '80539',
      'München',
      'Deutschland',
      '03.11.1990',
      'https://musterwerk.de',
      'Kunden',
      'Angebot Q2 angefragt',
    ],
  ]);
  XLSX.utils.book_append_sheet(wb, ws, 'Kontakte');
  const buf = XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
  return new Uint8Array(buf);
}
