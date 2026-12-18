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
  title: [
    'anrede',
    'anr',
    'titel',
    'tit',
    'title',
    'prefix',
    'salutation',
    'name prefix',
  ],
  firstName: [
    'vorname',
    'vname',
    'v name',
    'vor',
    'vorn',
    'vn',
    'first name',
    'firstname',
    'given name',
    'givenname',
  ],
  middleName: [
    'zweitname',
    'middle name',
    'middlename',
    'weiterer vorname',
    'additional name',
  ],
  lastName: [
    'nachname',
    'nname',
    'n name',
    'nach',
    'nachn',
    'nn',
    'famname',
    'fam name',
    'familienname',
    'zuname',
    'last name',
    'lastname',
    'surname',
    'family name',
  ],
  fullName: [
    'name',
    'vollständiger name',
    'vollstaendiger name',
    'full name',
    'fullname',
    'anzeigename',
    'display name',
    'kontakt',
    'kontaktperson',
    'ansprechpartner',
    'file as',
  ],
  company: [
    'firma',
    'fa',
    'firmenname',
    'kundenname',
    'unternehmen',
    'organisation',
    'company',
    'organization',
    'org',
    'betrieb',
    'arbg',
    'arbeitgeber',
    'branche',
    'br',
    'organization 1 name',
    'organization name',
    'account name',
  ],
  department: [
    'abteilung',
    'abt',
    'department',
    'bereich',
    'organization 1 department',
    'organization department',
  ],
  jobTitle: [
    'position',
    'pos',
    'beruf',
    'taetigkeit',
    'tätigkeit',
    'funktion',
    'rolle',
    'job title',
    'jobtitle',
    'role',
    'organization 1 title',
    'organization title',
  ],
  email: [
    'e-mail',
    'e mail',
    'email',
    'e-mail-adresse',
    'e mail adresse',
    'e-mail-adresse 1',
    'e mail adresse 1',
    'mailadresse',
    'mail',
    'em',
    'e m',
    'email address',
    'e-mail 1',
    'e mail 1',
    'email 1',
    'e mail 1 value',
    'email 1 value',
    'primary email',
  ],
  email2: [
    'e-mail 2',
    'e mail 2',
    'email 2',
    'e mail 2 value',
    'email 2 value',
    'weitere e-mail',
    'weitere e mail',
    'secondary email',
    'private email',
  ],
  mobile: [
    'mob',
    'mobil',
    'mobilnummer',
    'mobilnr',
    'handy',
    'handynr',
    'handynummer',
    'funk',
    'funknummer',
    'mobiltelefon',
    'mobile',
    'mobile phone',
    'cell',
    'cell phone',
    'smartphone',
    'phone 1 value',
    'mobile number',
  ],
  businessPhone: [
    'telefon',
    'telefonnummer',
    'telnr',
    'tel nr',
    'tel',
    'fon',
    'durchwahl',
    'dw',
    'geschtel',
    'telg',
    'tel g',
    'tel gesch',
    'telefon geschäftlich',
    'telefon geschaeftlich',
    'geschäftstelefon',
    'geschaeftstelefon',
    'geschäftlich',
    'geschaeftlich',
    'phone',
    'business phone',
    'work phone',
    'festnetz',
    'büro',
    'buero',
    'phone 2 value',
    'direct phone',
    'fax',
    'telefax',
  ],
  homePhone: [
    'privtel',
    'telp',
    'tel p',
    'tel priv',
    'telefon privat',
    'privattelefon',
    'privat',
    'home phone',
    'private phone',
  ],
  street: [
    'str',
    'straße',
    'strasse',
    'str hnr',
    'hnr',
    'hausnr',
    'hausnummer',
    'anschrift',
    'adresse',
    'street',
    'address',
    'geschäftsadresse straße',
    'business street',
    'home street',
    'address 1 street',
    'address 1 formatted',
    'street address',
  ],
  postalCode: [
    'plz',
    'postl',
    'postleitzahl',
    'postal code',
    'zip',
    'zipcode',
    'zip code',
    'business postal code',
    'home postal code',
    'address 1 postal code',
  ],
  city: [
    'stadt',
    'ort',
    'wohnort',
    'city',
    'town',
    'business city',
    'home city',
    'address 1 city',
  ],
  state: [
    'bundesland',
    'bl',
    'region',
    'state',
    'province',
    'business state',
    'address 1 region',
  ],
  country: [
    'land',
    'lkz',
    'staat',
    'country',
    'country/region',
    'business country',
    'address 1 country',
  ],
  website: [
    'website',
    'webseite',
    'homepage',
    'hp',
    'url',
    'web',
    'internet',
    'web page',
    'website 1 value',
  ],
  birthday: [
    'geb',
    'gebdat',
    'geb dat',
    'gebdatum',
    'geb datum',
    'geburtsdat',
    'geburtsdatum',
    'geburtstag',
    'birthday',
    'dob',
    'date of birth',
  ],
  notes: [
    'notizen',
    'notiz',
    'bem',
    'bemerkung',
    'bemerkungen',
    'info',
    'kommentar',
    'kdnr',
    'kd nr',
    'kundennummer',
    'kunden nr',
    'geschl',
    'geschlecht',
    'alter',
    'notes',
    'note',
    'comment',
    'description',
  ],
  categories: [
    'kategorie',
    'kategorien',
    'kat',
    'tags',
    'gruppe',
    'gruppen',
    'categories',
    'category',
    'labels',
    'group membership',
  ],
  photoUrl: [
    'photo',
    'foto',
    'avatar',
    'photo url',
    'bild',
    'image url',
    'bild url',
    'profilbild',
  ],
};

const PERSON_CORE_FIELDS = new Set<MappableField>([
  'firstName',
  'lastName',
  'fullName',
  'title',
  'birthday',
  'jobTitle',
]);

export interface ParsedHeaderInfo {
  normalizedFull: string;
  baseHeader: string;
  personIndex: number | null;
}

export interface TablePersonGroups {
  isMultiPerson: boolean;
  personIndices: number[];
  columnPersonIndex: Record<number, number | null>;
}

/**
 * Zerlegt Spaltennamen wie "Vname 1", "geb. 2", "Beruf_1", "Person 2 Vorname"
 * in den normalisierten Basisnamen und optionalen Personen-Index.
 */
export function parseHeaderIndex(rawHeader: string): ParsedHeaderInfo {
  const normalizedFull = rawHeader
    .trim()
    .toLowerCase()
    .replace(/[._/-]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();

  if (!normalizedFull) {
    return { normalizedFull: '', baseHeader: '', personIndex: null };
  }

  // "person 2 vorname" / "kontakt 2 mail" / "p2 vname"
  const prefixPerson = normalizedFull.match(/^(?:person|kontakt|partner|p)\s*(\d+)\s+(.+)$/);
  if (prefixPerson) {
    const idx = Number(prefixPerson[1]);
    if (idx >= 1 && idx <= 9) {
      return { normalizedFull, baseHeader: prefixPerson[2].trim(), personIndex: idx };
    }
  }

  // "2 vorname" / "1 geb"
  const leadingNum = normalizedFull.match(/^(\d+)\s+([a-zäöüß].+)$/);
  if (leadingNum) {
    const idx = Number(leadingNum[1]);
    if (idx >= 1 && idx <= 9) {
      return { normalizedFull, baseHeader: leadingNum[2].trim(), personIndex: idx };
    }
  }

  // "vname 1", "vname1", "geb 2", "beruf 1", "tel g 2"
  const trailingNum = normalizedFull.match(/^(.+?)\s*(\d+)$/);
  if (trailingNum && !/^\d+$/.test(trailingNum[1].trim())) {
    const idx = Number(trailingNum[2]);
    if (idx >= 1 && idx <= 9) {
      return { normalizedFull, baseHeader: trailingNum[1].trim(), personIndex: idx };
    }
  }

  return { normalizedFull, baseHeader: normalizedFull, personIndex: null };
}

const IGNORED_HEADER_EXACT = new Set([
  'iban',
  'bic',
  'swift',
  'blz',
  'bankleitzahl',
  'konto',
  'kto',
  'ktonr',
  'kto nr',
  'kontonr',
  'kontonummer',
  'bank',
  'bankname',
  'kreditinstitut',
  'sepa',
  'mandat',
  'mandatsref',
  'mandatsreferenz',
  'zahlung',
  'zahlweise',
  'zahlungsart',
  'sf',
  'sfnr',
  'sf nr',
  'sf klasse',
  'sfklasse',
  'sf kh',
  'sf vk',
  'schadenfreiheitsklasse',
  'vertrag',
  'vertragsnr',
  'vertragsnummer',
  'vnr',
  'v nr',
  'vsnr',
  'vs nr',
  'police',
  'policenr',
  'policennr',
  'policennummer',
  'versicherungsnummer',
  'versicherungsnr',
  'vers nr',
  'tarif',
  'sparte',
  'gesellschaft',
  'versicherer',
  'makler',
  'vermittler',
  'beitrag',
  'jahresbeitrag',
  'monatsbeitrag',
  'praemie',
  'prämie',
  'summe',
  'betrag',
  'euro',
  'eur',
  'provision',
  'rabatt',
  'laufzeit',
  'beginn',
  'vertragsbeginn',
  'ablauf',
  'vertragsablauf',
  'ende',
  'vertragsende',
  'storno',
  'stornodatum',
  'kuendigung',
  'kündigung',
  'status',
  'kennzeichen',
  'kfz',
  'kfz kz',
  'kz',
  'fin',
  'fahrgestellnummer',
  'hsn',
  'tsn',
  'erstzulassung',
  'ez',
  'km',
  'kilometer',
  'steuernr',
  'steuernummer',
  'steuer id',
  'steuerid',
  'ust id',
  'ustid',
  'uid',
  'svnr',
  'sozialversicherungsnummer',
  'personalnr',
  'personalnummer',
  'ausweis',
  'ausweisnr',
  'passnr',
  'aktenzeichen',
  'az',
  'beleg',
  'belegnr',
  'rechnung',
  'rechnungsnr',
  'vorgang',
  'vorgangsnr',
  'id',
  'lfd',
  'lfd nr',
  'lfdnr',
  'nr',
  'nummer',
  'datum',
  'erstellt',
  'erstellungsdatum',
  'geaendert',
  'geändert',
  'aktualisiert',
  'stand',
  'timestamp',
  'zeitstempel',
  'fonds',
  'fondsnr',
  'fonds nr',
  'gebuehr',
  'gebühr',
  'gebuehren',
  'gebühren',
  'gebaeude',
  'gebäude',
  'strom',
  'passwort',
  'kennwort',
  'antwort',
  'export',
  'import',
  'report',
  'support',
]);

const IGNORED_HEADER_FRAGMENTS = [
  'iban',
  'bic',
  'swift',
  'kontonr',
  'kontonummer',
  'ktonr',
  'bankleitzahl',
  'sepa',
  'mandat',
  'schadenfrei',
  'vertragsn',
  'vertragsbeginn',
  'vertragsablauf',
  'vertragsende',
  'policen',
  'versicherungsn',
  'beitrag',
  'praemie',
  'prämie',
  'provision',
  'kennzeichen',
  'steuern',
  'steuer id',
  'ust id',
  'rechnungsn',
  'gebuehr',
  'gebühr',
  'gebaeude',
  'gebäude',
  'fonds',
  'storno',
  'passwort',
  'kennwort',
];

function isIgnoredNonContactHeader(candidate: string): boolean {
  if (!candidate) return true;
  if (IGNORED_HEADER_EXACT.has(candidate)) return true;
  if (IGNORED_HEADER_FRAGMENTS.some((frag) => candidate.includes(frag))) return true;
  if (/^sf\b/.test(candidate)) return true;
  return false;
}

function isGenericHeaderName(rawHeader: string): boolean {
  const clean = rawHeader.trim().toLowerCase();
  if (!clean) return true;
  return /^(?:spalte|column|col|field|feld|unnamed|f)\s*[:._-]?\s*\d+$/.test(clean);
}

export function isIbanValue(raw: string): boolean {
  const compact = raw.replace(/\s+/g, '').toUpperCase();
  return /^[A-Z]{2}\d{2}[A-Z0-9]{11,30}$/.test(compact);
}

export function isDateLikeValue(raw: string): boolean {
  const v = raw.trim();
  if (!v) return false;
  // DD.MM.YYYY, DD/MM/YYYY, DD-MM-YYYY (auch mit Uhrzeit)
  if (/^\d{1,2}[./-]\d{1,2}[./-]\d{2,4}(?:\s+\d{1,2}:\d{2}(?::\d{2})?)?$/.test(v)) return true;
  // YYYY-MM-DD / YYYY/MM/DD (auch ISO Timestamp)
  if (/^\d{4}[./-]\d{1,2}[./-]\d{1,2}(?:[T\s]\d{1,2}:\d{2}.*)?$/.test(v)) return true;
  return false;
}

export function isCurrencyOrNumericCodeValue(raw: string): boolean {
  const v = raw.trim();
  if (!v) return false;
  if (/[€$£¥]|\b(?:eur|usd|chf)\b/i.test(v)) return true;
  if (/^-?\d{1,3}(?:\.\d{3})*,\d{2}$/.test(v)) return true; // 1.250,00
  if (/^-?\d+\.\d{2}$/.test(v)) return true; // 125.00
  if (/^sf[\s/-]*\d+/i.test(v)) return true; // SF 12, SF-10
  return false;
}

export function isPlausiblePhoneValue(raw: string): boolean {
  const v = raw.trim();
  if (!v) return false;
  if (isIbanValue(v) || isDateLikeValue(v) || isCurrencyOrNumericCodeValue(v)) return false;
  // Muss ausschließlich aus typischen Telefonzeichen bestehen
  if (!/^[+\d\s()./-]+$/.test(v)) return false;
  const digits = v.replace(/\D/g, '');
  if (digits.length < 7 || digits.length > 15) return false;
  // Telefonnummern beginnen typischerweise mit +, 00, 0 oder (0 — reine Ziffernblöcke wie BLZ/Vertragsnr/Konto ausschließen
  if (!/^(?:\+|00|0|\(\s*0|\(\s*\+)/.test(v)) return false;
  return true;
}

function matchNormalizedAlias(candidate: string): MappableField {
  if (!candidate) return 'ignore';
  if (isIgnoredNonContactHeader(candidate)) return 'ignore';

  for (const [field, aliases] of Object.entries(HEADER_ALIAS_MAP) as Array<
    [Exclude<MappableField, 'ignore'>, string[]]
  >) {
    if (aliases.includes(candidate)) {
      return field;
    }
  }

  // Teilübereinstimmungen inkl. deutscher Abkürzungen (strikt, ohne Fehlzuordnung)
  if (candidate.includes('e mail 2') || candidate.includes('email 2')) {
    return 'email2';
  }
  if (
    candidate.includes('e mail') ||
    candidate.includes('email') ||
    candidate.includes('mailadr') ||
    candidate === 'mail'
  ) {
    return 'email';
  }
  if (
    candidate.includes('vorname') ||
    candidate.includes('vname') ||
    candidate === 'vorn' ||
    candidate.startsWith('vorn ')
  ) {
    return 'firstName';
  }
  if (
    candidate.includes('nachname') ||
    candidate.includes('nname') ||
    candidate.includes('familienn') ||
    candidate.includes('famname')
  ) {
    return 'lastName';
  }
  if (candidate.includes('anrede') || candidate === 'anr' || candidate.startsWith('anr ') || candidate.includes('titel')) {
    return 'title';
  }
  if (
    candidate.includes('beruf') ||
    candidate.includes('tätig') ||
    candidate.includes('taetig') ||
    candidate.includes('position') ||
    candidate.includes('funktion')
  ) {
    return 'jobTitle';
  }
  if (candidate.includes('abteilung') || candidate === 'abt' || candidate.startsWith('abt ')) {
    return 'department';
  }
  if (
    candidate.includes('mobil') ||
    candidate.includes('handy') ||
    candidate.includes('funk') ||
    candidate.includes('cell') ||
    candidate === 'mob' ||
    candidate.startsWith('mob ')
  ) {
    return 'mobile';
  }
  if (
    candidate.includes('home phone') ||
    candidate.includes('privat') ||
    candidate.includes('telp') ||
    candidate.includes('tel p') ||
    candidate.includes('privtel')
  ) {
    return 'homePhone';
  }
  if (
    candidate.includes('telefon') ||
    candidate.includes('phone') ||
    candidate.includes('telnr') ||
    candidate.includes('telg') ||
    candidate.includes('tel g') ||
    candidate.includes('durchwahl') ||
    candidate.includes('fax') ||
    candidate === 'tel' ||
    candidate.startsWith('tel ') ||
    candidate === 'fon' ||
    candidate.startsWith('fon ')
  ) {
    return 'businessPhone';
  }
  if (
    candidate.includes('firma') ||
    candidate.includes('company') ||
    candidate.includes('organization') ||
    candidate.includes('betrieb') ||
    candidate.includes('arbeitgeb') ||
    candidate.includes('arbg')
  ) {
    return 'company';
  }
  if (
    candidate.includes('straß') ||
    candidate.includes('strass') ||
    candidate.includes('hausnr') ||
    candidate.includes('hausnummer') ||
    candidate === 'hnr' ||
    candidate.startsWith('hnr ') ||
    candidate.includes('anschrift') ||
    candidate === 'str' ||
    candidate.startsWith('str ')
  ) {
    return 'street';
  }
  if (candidate.includes('plz') || candidate.includes('postl') || candidate.includes('zip')) {
    return 'postalCode';
  }
  if (
    candidate === 'ort' ||
    candidate === 'stadt' ||
    candidate.includes('wohnort') ||
    candidate.includes('stadt')
  ) {
    return 'city';
  }
  if (
    candidate.includes('geburt') ||
    candidate.includes('gebdat') ||
    candidate === 'geb' ||
    candidate.startsWith('geb ') ||
    candidate.includes('birthday')
  ) {
    return 'birthday';
  }
  if (candidate.includes('homepage') || candidate.includes('website') || candidate.includes('webseite') || candidate.includes('url')) {
    return 'website';
  }
  if (
    candidate.includes('bemerk') ||
    candidate.includes('notiz') ||
    candidate.includes('kdnr') ||
    candidate.includes('kundennum') ||
    candidate.includes('geschl') ||
    candidate.includes('kommentar')
  ) {
    return 'notes';
  }
  if (candidate.includes('photo') || candidate.includes('foto') || candidate.includes('avatar')) {
    return 'photoUrl';
  }

  return 'ignore';
}

export function matchHeaderToField(rawHeader: string, ignoreNumberSuffix = false): MappableField {
  const parsed = parseHeaderIndex(rawHeader);
  if (!parsed.normalizedFull) return 'ignore';

  if (isIgnoredNonContactHeader(parsed.normalizedFull) || isIgnoredNonContactHeader(parsed.baseHeader)) {
    return 'ignore';
  }

  if (!ignoreNumberSuffix) {
    const exactFull = matchNormalizedAlias(parsed.normalizedFull);
    if (exactFull !== 'ignore') {
      return exactFull;
    }
  }

  return matchNormalizedAlias(parsed.baseHeader);
}

/**
 * Erkennt automatisch, ob eine Tabelle mehrere nummerierte Personen pro Zeile enthält
 * (z. B. "Vname 1", "geb 1", "Beruf 1", "Vname 2", "geb 2", "Beruf 2").
 */
export function detectTablePersonGroups(
  headers: string[],
  mapping: Record<number, MappableField>,
): TablePersonGroups {
  const columnPersonIndex: Record<number, number | null> = {};
  const coreIndicesByField = new Map<MappableField, Set<number>>();
  const allIndices = new Set<number>();

  headers.forEach((h, idx) => {
    const field = mapping[idx];
    if (!field || field === 'ignore') {
      columnPersonIndex[idx] = null;
      return;
    }
    const { personIndex } = parseHeaderIndex(h || '');
    columnPersonIndex[idx] = personIndex;
    if (personIndex !== null) {
      allIndices.add(personIndex);
      if (PERSON_CORE_FIELDS.has(field)) {
        const set = coreIndicesByField.get(field) ?? new Set<number>();
        set.add(personIndex);
        coreIndicesByField.set(field, set);
      }
    }
  });

  let isMultiPerson = false;
  for (const set of coreIndicesByField.values()) {
    if (set.size >= 2 || Array.from(set).some((n) => n >= 2)) {
      isMultiPerson = true;
      break;
    }
  }

  const personIndices = isMultiPerson
    ? Array.from(allIndices).sort((a, b) => a - b)
    : [];

  return {
    isMultiPerson,
    personIndices,
    columnPersonIndex: isMultiPerson ? columnPersonIndex : {},
  };
}

function inferFieldFromSamples(values: string[], usedFields: Set<MappableField>): MappableField {
  const nonEmpty = values.map((v) => v.trim()).filter(Boolean);
  if (nonEmpty.length === 0) return 'ignore';

  // IBAN-, Währungs- oder SF-Spalten niemals zuordnen
  const nonContactCount = nonEmpty.filter(
    (v) => isIbanValue(v) || isCurrencyOrNumericCodeValue(v),
  ).length;
  if (nonContactCount >= Math.max(1, Math.floor(nonEmpty.length * 0.4))) {
    return 'ignore';
  }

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

  // Datum VOR Telefon prüfen, damit Daten wie 14.05.1985 niemals als Telefonnummer erkannt werden
  const dateCount = nonEmpty.filter((v) => isDateLikeValue(v) || Boolean(normalizeBirthday(v))).length;
  if (dateCount >= Math.max(1, Math.floor(nonEmpty.length * 0.6))) {
    return !usedFields.has('birthday') ? 'birthday' : 'ignore';
  }

  const phoneCount = nonEmpty.filter((v) => isPlausiblePhoneValue(v)).length;
  if (phoneCount >= Math.max(1, Math.floor(nonEmpty.length * 0.5))) {
    const looksMobile = nonEmpty.some((v) => /^(?:\+49|0049|0)\s*1[567]/.test(v));
    if (looksMobile && !usedFields.has('mobile')) return 'mobile';
    return usedFields.has('businessPhone') ? 'mobile' : 'businessPhone';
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

  // Name-Heuristik nur für reine Textwerte ohne Ziffern
  const pureNameWords = nonEmpty.filter((v) => /^[A-ZÄÖÜ][a-zäöüß-]+(?:\s+[A-ZÄÖÜ][a-zäöüß-]+)*$/.test(v));
  if (pureNameWords.length >= Math.max(1, Math.floor(nonEmpty.length * 0.6))) {
    if (!usedFields.has('fullName') && !usedFields.has('firstName')) {
      const twoWords = pureNameWords.filter((v) => v.includes(' ')).length;
      if (twoWords >= Math.max(1, Math.floor(nonEmpty.length * 0.5))) {
        return 'fullName';
      }
      return 'firstName';
    } else if (usedFields.has('firstName') && !usedFields.has('lastName')) {
      return 'lastName';
    }
  }

  return 'ignore';
}

export function suggestColumnMapping(
  headers: string[],
  sampleRows: string[][],
  hasHeaderRow: boolean,
): Record<number, MappableField> {
  const mapping: Record<number, MappableField> = {};
  const colCount = Math.max(
    headers.length,
    ...sampleRows.map((r) => r.length),
    0,
  );

  // Vorab prüfen, ob Multi-Personen-Spalten (z. B. Vname 1 + Vname 2) existieren
  const preliminary: Record<number, MappableField> = {};
  if (hasHeaderRow) {
    for (let i = 0; i < colCount; i++) {
      if (headers[i]) {
        preliminary[i] = matchHeaderToField(headers[i], true);
      }
    }
  }
  const personGroups = hasHeaderRow
    ? detectTablePersonGroups(headers, preliminary)
    : { isMultiPerson: false, personIndices: [], columnPersonIndex: {} };

  const usedGlobal = new Set<MappableField>();
  const usedByPerson = new Map<number, Set<MappableField>>();

  for (let i = 0; i < colCount; i++) {
    let field: MappableField = 'ignore';
    const rawHeader = headers[i] ?? '';
    const pIdx = personGroups.isMultiPerson ? personGroups.columnPersonIndex[i] ?? null : null;
    const used =
      pIdx !== null
        ? (usedByPerson.get(pIdx) ?? new Set<MappableField>())
        : usedGlobal;

    if (hasHeaderRow && rawHeader.trim()) {
      const candidate = matchHeaderToField(rawHeader, personGroups.isMultiPerson);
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

    // Beispielwert-Heuristik NUR bei fehlender oder generischer Überschrift (z. B. "Spalte 1") anwenden.
    // Unbekannte Abkürzungen wie "SF-Nr", "IBAN", "Tarif", "Vertragsbeginn" bleiben bewusst auf "ignore"!
    if (field === 'ignore' && (!hasHeaderRow || isGenericHeaderName(rawHeader))) {
      const samples = sampleRows.slice(0, 6).map((r) => r[i] ?? '');
      field = inferFieldFromSamples(samples, used);
    }

    if (field !== 'ignore') {
      used.add(field);
      if (pIdx !== null) {
        usedByPerson.set(pIdx, used);
      }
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

interface RowAccumulator {
  mapped: Partial<Record<Exclude<MappableField, 'ignore'>, string>>;
  streetParts: string[];
  noteParts: string[];
  emails: ContactEmail[];
  phones: ContactPhone[];
}

function createAccumulator(): RowAccumulator {
  return {
    mapped: {},
    streetParts: [],
    noteParts: [],
    emails: [],
    phones: [],
  };
}

function applyCellToAccumulator(
  acc: RowAccumulator,
  field: Exclude<MappableField, 'ignore'>,
  val: string,
  headerLabel?: string,
): void {
  if (field === 'email' || field === 'email2') {
    acc.emails.push({ address: val });
  } else if (field === 'mobile') {
    if (!isIbanValue(val) && !isDateLikeValue(val) && !isCurrencyOrNumericCodeValue(val)) {
      acc.phones.push({ number: val, type: 'mobile' });
    }
  } else if (field === 'businessPhone') {
    if (!isIbanValue(val) && !isDateLikeValue(val) && !isCurrencyOrNumericCodeValue(val)) {
      acc.phones.push({ number: val, type: 'business' });
    }
  } else if (field === 'homePhone') {
    if (!isIbanValue(val) && !isDateLikeValue(val) && !isCurrencyOrNumericCodeValue(val)) {
      acc.phones.push({ number: val, type: 'home' });
    }
  } else if (field === 'street') {
    acc.streetParts.push(val);
  } else if (field === 'notes') {
    const cleanLabel = headerLabel?.trim();
    const isGenericNote =
      !cleanLabel || /^(?:notiz(?:en)?|bem(?:erkung(?:en)?)?|notes?|comment|info)$/i.test(cleanLabel);
    acc.noteParts.push(isGenericNote ? val : `${cleanLabel}: ${val}`);
  } else if (!acc.mapped[field]) {
    acc.mapped[field] = val;
  }
}

function accumulatorToContact(
  primary: RowAccumulator,
  shared: RowAccumulator | null,
  sourceFile: string,
  defaultCountryCode?: string,
): Contact | null {
  const mapped: Partial<Record<Exclude<MappableField, 'ignore'>, string>> = {
    ...(shared?.mapped ?? {}),
    ...primary.mapped,
  };
  const streetParts =
    primary.streetParts.length > 0 ? primary.streetParts : (shared?.streetParts ?? []);
  const street = streetParts.join(' ').trim() || undefined;
  if (street) mapped.street = street;

  const noteParts = [...(shared?.noteParts ?? []), ...primary.noteParts];
  const notes = noteParts.length > 0 ? noteParts.join('\n') : undefined;
  if (notes) mapped.notes = notes;

  const emails = [...primary.emails, ...(shared?.emails ?? [])];
  const phones = [...primary.phones, ...(shared?.phones ?? [])];

  const hasAny =
    Object.keys(mapped).length > 0 || emails.length > 0 || phones.length > 0;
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
  );
}

export function buildContactsFromTable(
  rows: string[][],
  mapping: Record<number, MappableField>,
  hasHeaderRow: boolean,
  sourceFile: string,
  defaultCountryCode?: string,
  explicitHeaders?: string[],
): Contact[] {
  const headers = explicitHeaders ?? (hasHeaderRow ? (rows[0] ?? []) : []);
  const dataRows = hasHeaderRow ? rows.slice(1) : rows;
  const contacts: Contact[] = [];

  const personGroups = hasHeaderRow
    ? detectTablePersonGroups(headers, mapping)
    : { isMultiPerson: false, personIndices: [], columnPersonIndex: {} };

  const entries = Object.entries(mapping)
    .filter(([, field]) => field !== 'ignore')
    .map(([colStr, field]) => ({
      idx: Number(colStr),
      field: field as Exclude<MappableField, 'ignore'>,
      header: headers[Number(colStr)],
    }));

  for (const row of dataRows) {
    if (!personGroups.isMultiPerson) {
      const acc = createAccumulator();
      for (const { idx, field, header } of entries) {
        const val = (row[idx] ?? '').trim();
        if (!val) continue;
        applyCellToAccumulator(acc, field, val, header);
      }
      const contact = accumulatorToContact(acc, null, sourceFile, defaultCountryCode);
      if (contact) contacts.push(contact);
      continue;
    }

    // Multi-Personen-Zeile (z. B. Vname 1 / Vname 2, geb 1 / geb 2, Beruf 1 / Beruf 2)
    const sharedAcc = createAccumulator();
    const personAccs = new Map<number, RowAccumulator>();
    for (const pIdx of personGroups.personIndices) {
      personAccs.set(pIdx, createAccumulator());
    }

    for (const { idx, field, header } of entries) {
      const val = (row[idx] ?? '').trim();
      if (!val) continue;
      const pIdx = personGroups.columnPersonIndex[idx] ?? null;
      if (pIdx === null) {
        applyCellToAccumulator(sharedAcc, field, val, header);
      } else {
        const acc = personAccs.get(pIdx);
        if (acc) applyCellToAccumulator(acc, field, val, header);
      }
    }

    let createdForRow = 0;
    for (const pIdx of personGroups.personIndices) {
      const pAcc = personAccs.get(pIdx);
      if (!pAcc) continue;
      const hasPersonOwnData =
        Object.keys(pAcc.mapped).length > 0 ||
        pAcc.emails.length > 0 ||
        pAcc.phones.length > 0 ||
        pAcc.streetParts.length > 0 ||
        pAcc.noteParts.length > 0;
      if (!hasPersonOwnData) continue;

      const contact = accumulatorToContact(pAcc, sharedAcc, sourceFile, defaultCountryCode);
      if (contact) {
        contacts.push(contact);
        createdForRow++;
      }
    }

    // Falls alle Person-1/2-Spalten leer waren, aber gemeinsame Daten (z. B. Firma + Mail) vorhanden sind
    if (createdForRow === 0) {
      const fallback = accumulatorToContact(sharedAcc, null, sourceFile, defaultCountryCode);
      if (fallback) contacts.push(fallback);
    }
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
