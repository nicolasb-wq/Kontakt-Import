/**
 * @file tableInspector.ts
 * @description Tabellarische Struktur-Analyse und Spalten-Mapping für CSV, TSV, Excel (.xlsx/.xls/.ods)
 * und Access (.accdb/.mdb). Erkennt deutsche und englische Spaltenüberschriften, trennt
 * Multi-Personen-Zeilen (z. B. "Vname 1 / Vname 2") und filtert Nicht-Kontaktdaten (IBAN, Daten, Beträge)
 * zuverlässig heraus. Wird in `parsers.ts`, `ColumnMappingModal.tsx` und `apps/backend/src/app.ts` genutzt.
 */

import Papa from 'papaparse';
import * as XLSX from 'xlsx';
import { decodeTextBuffer } from './encoding.js';
import {
  cleanUrlCell,
  extractEmailsFromCell,
  normalizeBirthday,
  normalizeContact,
} from './normalize.js';
import type {
  Contact,
  ContactAddress,
  ContactEmail,
  ContactPhone,
  MappableField,
  SheetPreview,
  TabularInspection,
} from './types.js';

/** Zuordnungstabelle bekannter deutscher und englischer Spaltennamen auf Zielfelder. */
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
    'rufname',
    'first',
    'first name',
    'firstname',
    'given',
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
    'geburtsname',
    'zuname',
    'last',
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
  nickName: [
    'spitzname',
    'nickname',
    'nick',
    'alias',
    'kurzname',
  ],
  company: [
    'firma',
    'fa',
    'firmenname',
    'firmenbezeichnung',
    'kundenname',
    'unternehmen',
    'organisation',
    'kanzlei',
    'praxis',
    'verein',
    'institution',
    'dienststelle',
    'behörde',
    'behoerde',
    'company',
    'organization',
    'org',
    'betrieb',
    'arbg',
    'arbeitgeber',
    'employer',
    'firm',
    'business name',
    'organization 1 name',
    'organization name',
    'account name',
  ],
  department: [
    'abteilung',
    'abt',
    'department',
    'bereich',
    'fachbereich',
    'referat',
    'dezernat',
    'team',
    'division',
    'unit',
    'organization 1 department',
    'organization department',
  ],
  jobTitle: [
    'position',
    'pos',
    'beruf',
    'stellung',
    'stelle',
    'taetigkeit',
    'tätigkeit',
    'funktion',
    'rolle',
    'jobtitel',
    'job title',
    'jobtitle',
    'role',
    'organization 1 title',
    'organization title',
  ],
  profession: [
    'beschäftigung',
    'beschaeftigung',
    'erwerbstätigkeit',
    'erwerbstaetigkeit',
    'berufsstand',
    'berufsbezeichnung',
    'tätigkeitsbereich',
    'taetigkeitsbereich',
    'gewerbe',
    'profession',
    'occupation',
  ],
  officeLocation: [
    'bürostandort',
    'buerostandort',
    'standort',
    'dienstsitz',
    'büroort',
    'bueroort',
    'raum',
    'zimmer',
    'office',
    'office location',
  ],
  spouseName: [
    'ehepartner',
    'partner',
    'partnerin',
    'ehefrau',
    'ehemann',
    'lebenspartner',
    'lebenspartnerin',
    'spouse',
    'spouse name',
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
    'mail adr',
    'mail',
    'mail privat',
    'e-mail privat',
    'e mail privat',
    'email privat',
    'privatmail',
    'privat mail',
    'geschäftsmail',
    'geschaeftsmail',
    'kundenmail',
    'kontaktmail',
    'firmenmail',
    'dienstmail',
    'mail geschäftlich',
    'mail geschaeftlich',
    'mail gesch',
    'e adr',
    'eadr',
    'e post',
    'epost',
    'elektronische post',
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
    'mail 2',
    'e-mail-adresse 2',
    'e mail adresse 2',
    'mailadresse 2',
    'e mail 2 value',
    'email 2 value',
    'weitere e-mail',
    'weitere e mail',
    'secondary email',
    'private email',
  ],
  email3: [
    'e-mail 3',
    'e mail 3',
    'email 3',
    'mail 3',
    'e-mail-adresse 3',
    'e mail adresse 3',
    'mailadresse 3',
    'e mail 3 value',
    'email 3 value',
    'dritte e-mail',
    'dritte e mail',
  ],
  mobile: [
    'mob',
    'mobil',
    'mobil tel',
    'telefon mobil',
    'tel mobil',
    'tel m',
    'telm',
    'mobilnummer',
    'mobilnr',
    'handy',
    'handynr',
    'handynummer',
    'funk',
    'funknummer',
    'funktelefon',
    'mobiltelefon',
    'whatsapp',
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
    'rufnummer',
    'rufnr',
    'telnr',
    'tel nr',
    'tel',
    'tel 1',
    'tel 2',
    'telefon 1',
    'telefon 2',
    'fon',
    'durchwahl',
    'dw',
    'geschtel',
    'telg',
    'tel g',
    'tel gesch',
    'tel dienst',
    'telefon dienstlich',
    'diensttelefon',
    'zentrale',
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
    'faxnr',
    'faxnummer',
    'telefax',
  ],
  homePhone: [
    'privtel',
    'telp',
    'tel p',
    'tel priv',
    'tel privat',
    'privat tel',
    'privat telefon',
    'telefon privat',
    'privattelefon',
    'privat nr',
    'privatnummer',
    'festnetz privat',
    'rufnummer privat',
    'privat',
    'home phone',
    'home tel',
    'private phone',
  ],
  street: [
    'str',
    'straße',
    'strasse',
    'str hnr',
    'str nr',
    'straße nr',
    'strasse nr',
    'hnr',
    'hausnr',
    'hausnummer',
    'anschrift',
    'adresse',
    'geschäftsadresse',
    'geschaeftsadresse',
    'firmenadresse',
    'büroadresse',
    'bueroadresse',
    'adresse geschäftlich',
    'adresse geschaeftlich',
    'straße geschäftlich',
    'strasse geschäftlich',
    'str gesch',
    'str g',
    'street',
    'address',
    'geschäftsadresse straße',
    'business street',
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
    'address 1 postal code',
  ],
  city: [
    'stadt',
    'ort',
    'wohnort',
    'city',
    'town',
    'business city',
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
    'nation',
    'länderkürzel',
    'laenderkuerzel',
    'country',
    'country region',
    'business country',
    'business country region',
    'address 1 country',
  ],
  homeStreet: [
    'privatadresse',
    'privatanschrift',
    'wohnadresse',
    'wohnanschrift',
    'privatstraße',
    'privatstrasse',
    'privatstr',
    'wohnstraße',
    'wohnstrasse',
    'wohnstr',
    'straße privat',
    'strasse privat',
    'str privat',
    'str p',
    'adresse privat',
    'anschrift privat',
    'hausnr privat',
    'hnr privat',
    'home street',
    'home address',
  ],
  homePostalCode: [
    'plz privat',
    'privat plz',
    'plz p',
    'wohnplz',
    'postleitzahl privat',
    'home postal code',
    'home zip',
  ],
  homeCity: [
    'ort privat',
    'stadt privat',
    'privatort',
    'ort p',
    'home city',
    'home town',
  ],
  homeState: [
    'bundesland privat',
    'region privat',
    'home state',
    'home region',
  ],
  homeCountry: [
    'land privat',
    'staat privat',
    'home country',
    'home country region',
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
    'geboren',
    'geboren am',
    'geb am',
    'geburtsdat',
    'geburtsdatum',
    'geburtstag',
    'birthday',
    'bday',
    'dob',
    'date of birth',
    'birth date',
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

/** Felder, die zu einer einzelnen Person gehören, wenn mehrere Personen pro Tabellenzeile vorkommen. */
const PERSON_CORE_FIELDS = new Set<MappableField>([
  'firstName',
  'lastName',
  'fullName',
  'title',
  'birthday',
  'jobTitle',
  'profession',
]);

/** Zerlegte Informationen einer Tabellenüberschrift inklusive optionaler Personennummer. */
export interface ParsedHeaderInfo {
  normalizedFull: string;
  baseHeader: string;
  personIndex: number | null;
}

/** Ergebnis der Multi-Personen-Erkennung über alle Spalten einer Tabelle. */
export interface TablePersonGroups {
  isMultiPerson: boolean;
  personIndices: number[];
  columnPersonIndex: Record<number, number | null>;
}

/**
 * Zerlegt Spaltennamen wie "Vname 1", "geb. 2", "Beruf_1", "Mail (privat)", "E-Mail (1)", "Name (2)"
 * in den normalisierten Basisnamen und optionalen Personen-Index.
 * @param rawHeader Rohe Spaltenüberschrift.
 * @returns Normalisierter Gesamtname, Basisname und optionaler Personen-Index (1–9).
 */
export function parseHeaderIndex(rawHeader: string): ParsedHeaderInfo {
  const normalizedFull = rawHeader
    .trim()
    .toLowerCase()
    .replace(/[._/\\():;,\[\]#-]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();

  if (!normalizedFull) {
    return { normalizedFull: '', baseHeader: '', personIndex: null };
  }

  // Präfix wie "person 2 vorname" / "kontakt 2 mail" / "p2 vname" erkennen
  const prefixPerson = normalizedFull.match(/^(?:person|kontakt|partner|p)\s*(\d+)\s+(.+)$/);
  if (prefixPerson) {
    const idx = Number(prefixPerson[1]);
    if (idx >= 1 && idx <= 9) {
      return { normalizedFull, baseHeader: prefixPerson[2].trim(), personIndex: idx };
    }
  }

  // Vorangestellte Nummer wie "2 vorname" / "1 geb" erkennen
  const leadingNum = normalizedFull.match(/^(\d+)\s+([a-zäöüß].+)$/);
  if (leadingNum) {
    const idx = Number(leadingNum[1]);
    if (idx >= 1 && idx <= 9) {
      return { normalizedFull, baseHeader: leadingNum[2].trim(), personIndex: idx };
    }
  }

  // Nachgestellte Nummer wie "vname 1", "vname1", "geb 2", "beruf 1", "tel g 2" erkennen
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
  'branche',
  'br',
  'abgeschlossen',
]);

/** Teilstrings typischer Vertrags-, Bank- oder Steuer-Spalten, die ignoriert werden müssen. */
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
  'immobil',
  'abgeschlossen',
];

/**
 * Prüft, ob ein normalisierter Spaltenkopf sicher keine Kontaktspalte ist.
 * @param candidate Normalisierter Spaltenkopf.
 * @returns `true`, falls die Spalte ignoriert werden soll.
 */
function isIgnoredNonContactHeader(candidate: string): boolean {
  if (!candidate) return true;
  if (IGNORED_HEADER_EXACT.has(candidate)) return true;
  // Fragmentliste durchlaufen, um Finanz- und Vertragsfelder sicher auszuschließen
  if (IGNORED_HEADER_FRAGMENTS.some((frag) => candidate.includes(frag))) return true;
  if (/^sf\b/.test(candidate)) return true;
  return false;
}

/**
 * Prüft, ob eine Überschrift nur ein generischer Platzhalter (z. B. "Spalte 1") ist.
 * @param rawHeader Roher Spaltentitel.
 * @returns `true`, falls kein aussagekräftiger Spaltenname vorliegt.
 */
function isGenericHeaderName(rawHeader: string): boolean {
  const clean = rawHeader.trim().toLowerCase();
  if (!clean) return true;
  return /^(?:spalte|column|col|field|feld|unnamed|f)\s*[:._-]?\s*\d+$/.test(clean);
}

/**
 * Erkennt IBAN-Kontonummern, damit sie niemals als Telefonnummern importiert werden.
 * @param raw Zellwert.
 * @returns `true`, wenn der Wert dem IBAN-Format entspricht.
 */
export function isIbanValue(raw: string): boolean {
  const compact = raw.replace(/\s+/g, '').toUpperCase();
  return /^[A-Z]{2}\d{2}[A-Z0-9]{11,30}$/.test(compact);
}

/**
 * Erkennt Datumsangaben (auch mit Uhrzeit), um sie von Telefonnummern zu unterscheiden.
 * @param raw Zellwert.
 * @returns `true`, wenn der Wert wie ein Datum aussieht.
 */
export function isDateLikeValue(raw: string): boolean {
  const v = raw.trim();
  if (!v) return false;
  // DD.MM.YYYY, DD/MM/YYYY, DD-MM-YYYY (auch mit Uhrzeit)
  if (/^\d{1,2}[./-]\d{1,2}[./-]\d{2,4}(?:\s+\d{1,2}:\d{2}(?::\d{2})?)?$/.test(v)) return true;
  // YYYY-MM-DD / YYYY/MM/DD (auch ISO Timestamp)
  if (/^\d{4}[./-]\d{1,2}[./-]\d{1,2}(?:[T\s]\d{1,2}:\d{2}.*)?$/.test(v)) return true;
  return false;
}

/**
 * Erkennt Währungsbeträge, Dezimalzahlen und SF-Klassen-Codes.
 * @param raw Zellwert.
 * @returns `true`, wenn der Wert eine Währung oder Vertragszahl darstellt.
 */
export function isCurrencyOrNumericCodeValue(raw: string): boolean {
  const v = raw.trim();
  if (!v) return false;
  if (/[€$£¥]|\b(?:eur|usd|chf)\b/i.test(v)) return true;
  if (/^-?\d{1,3}(?:\.\d{3})*,\d{2}$/.test(v)) return true; // 1.250,00
  if (/^-?\d+\.\d{2}$/.test(v)) return true; // 125.00
  if (/^sf[\s/-]*\d+/i.test(v)) return true; // SF 12, SF-10
  return false;
}

/** Begriffe, die auf Bank-, Steuer-, Vertrags- oder Aktennummern statt auf Rufnummern hindeuten. */
const NON_PHONE_KEYWORD_REGEX =
  /\b(?:vertrag|vertragsnr|vertragsnummer|police|policenr|policennr|konto|ktonr|kto|iban|bic|blz|steuer|steuernr|ust|rechnung|rechnungsnr|fonds|aktenzeichen|sf[\s-]?nr)\b/i;

/**
 * Extrahiert eine oder mehrere gültige Rufnummern aus einem Tabellenzellwert.
 * Unterstützt Mehrfachnummern (z. B. `;`, `,`, `oder`, ` / `), entfernt bekannte Labels
 * wie `Handy:` oder `(privat)`, ergänzt bei Mobilnummern fehlende führende Nullen (Excel)
 * und filtert IBANs, Datumsangaben, Beträge sowie Vertragstexte zuverlässig heraus.
 * @param raw Roher Zellinhalt aus einer Telefon-Spalte.
 * @param defaultType Standard-Telefontyp der zugeordneten Spalte.
 * @returns Liste erkannter, innerhalb der Zelle deduplizierter Rufnummern.
 */
export function extractPhonesFromCell(
  raw: string,
  defaultType: ContactPhone['type'] = 'business',
): ContactPhone[] {
  const trimmed = raw.trim();
  // Leere Zellen oder eindeutige Vertrags-/Finanzwerte sofort abweisen
  if (!trimmed) return [];
  if (isIbanValue(trimmed) || isDateLikeValue(trimmed) || isCurrencyOrNumericCodeValue(trimmed)) {
    return [];
  }
  if (NON_PHONE_KEYWORD_REGEX.test(trimmed)) {
    return [];
  }

  // Zellwert an sicheren Trennern (Semikolon, Komma, Zeilenumbruch, Pipe, "oder"/"und") teilen
  const primaryParts = trimmed.split(/[;,\r\n|]+|\s+(?:oder|und|bzw\.?|or|and)\s+/i);
  const rawSegments: string[] = [];

  // Schrägstrich mit Leerzeichen (" / ") nur trennen, wenn jede Seite eine vollständige Nummer (>= 7 Ziffern) ergibt
  for (const part of primaryParts) {
    const cleanPart = part.trim();
    if (!cleanPart) continue;
    if (/\s+\/\s+/.test(cleanPart)) {
      const slashParts = cleanPart.split(/\s+\/\s+/).map((s) => s.trim()).filter(Boolean);
      const allFullNumbers =
        slashParts.length > 1 &&
        slashParts.every((sp) => sp.replace(/\D/g, '').length >= 7);
      if (allFullNumbers) {
        rawSegments.push(...slashParts);
      } else {
        rawSegments.push(cleanPart);
      }
    } else {
      rawSegments.push(cleanPart);
    }
  }

  const results: ContactPhone[] = [];
  const seenDigits = new Set<string>();

  // Jedes Teilsegment einzeln klassifizieren, bereinigen und validieren
  for (const seg of rawSegments) {
    // Typ aus explizitem Textzusatz im Zellwert ableiten, sonst Spaltentyp beibehalten
    let phoneType: ContactPhone['type'] = defaultType;
    if (/\b(?:mobil|handy|cell|funk)\b/i.test(seg)) {
      phoneType = 'mobile';
    } else if (/\b(?:privat|home)\b/i.test(seg)) {
      phoneType = 'home';
    } else if (
      /\b(?:gesch(?:äft(?:lich)?|aeft(?:lich)?)|büro|buero|work|office|fax|telefax)\b/i.test(seg)
    ) {
      phoneType = 'business';
    }

    // Durchwahl-Anhängsel ("ext. 42", "dw 12") sowie bekannte Labels und Text-Klammerzusätze entfernen
    const cleanedSeg = seg
      .replace(/\b(?:ext\.?|dw|durchwahl)\s*[:.]?\s*\d{1,5}\b/gi, ' ')
      .replace(/\([^)]*[a-zäöüß][^)]*\)/gi, ' ')
      .replace(
        /\b(?:tel(?:efon)?|phone|fon|mob(?:il)?|handy|cell|funk|priv(?:at)?|home|gesch(?:äft(?:lich)?|aeft(?:lich)?)|büro|buero|work|office|fax|telefax|ruf(?:nr|nummer)?|nr|nummer)\s*[:.]?/gi,
        ' ',
      )
      .trim();

    // Verbleiben nach dem Bereinigen unbekannte Wörter (z. B. "Projekt 1234567"), Segment verwerfen
    if (!cleanedSeg || /[a-zäöüß]{2,}/i.test(cleanedSeg)) {
      continue;
    }

    // Rufnummern-Abschnitte inklusive Vorwahlzeichen aus dem bereinigten Text herauslösen
    const candidates = cleanedSeg.match(/(?:\+\s*\d|\(\s*\+?\d|\d)[\d\s()./-]{5,}\d/g) ?? [];
    for (const candRaw of candidates) {
      let cand = candRaw.trim();
      // Einzelne Teilkandidaten erneut gegen IBAN-, Datums- und Währungsregeln prüfen
      if (isIbanValue(cand) || isDateLikeValue(cand) || isCurrencyOrNumericCodeValue(cand)) {
        continue;
      }
      let digits = cand.replace(/\D/g, '');
      // Zu kurze oder zu lange Ziffernfolgen (keine echte Rufnummer) überspringen
      if (digits.length < 7 || digits.length > 15) {
        continue;
      }
      // Durch Excel abgeschnittene führende Null bei deutschen Mobilnummern (15x/16x/17x) wiederherstellen
      if (
        (phoneType === 'mobile' || defaultType === 'mobile') &&
        !/^(?:\+|00|0|\(\s*0|\(\s*\+)/.test(cand) &&
        /^1[567]\d{8,9}$/.test(digits)
      ) {
        cand = `0${cand}`;
        digits = `0${digits}`;
      }
      // Doppelte Rufnummern innerhalb derselben Zelle nicht mehrfach ablegen
      if (seenDigits.has(digits)) continue;
      seenDigits.add(digits);
      results.push({ number: cand, type: phoneType });
    }
  }

  return results;
}

/**
 * Prüft anhand von Beispielwerten, ob ein Wert plausibel eine Telefonnummer ist.
 * @param raw Roher Zellwert.
 * @returns `true`, wenn Format und Ziffernlänge einer Rufnummer entsprechen.
 */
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

/**
 * Ordnet einen normalisierten Spaltenkopf-Teilstring mittels Exakt- und Wortgrenzen-Regeln
 * einem Kontakt-Zielfeld zu.
 * @param candidate Normalisierter Spaltentitel.
 * @returns Zugeordnetes `MappableField` oder `'ignore'`.
 */
function matchNormalizedAlias(candidate: string): MappableField {
  // Leere Kandidaten oder bekannte Finanz-/Vertrags-Spalten sofort ignorieren
  if (!candidate) return 'ignore';
  if (isIgnoredNonContactHeader(candidate)) return 'ignore';

  // Zuerst exakte Alias-Treffer in HEADER_ALIAS_MAP prüfen
  for (const [field, aliases] of Object.entries(HEADER_ALIAS_MAP) as Array<
    [Exclude<MappableField, 'ignore'>, string[]]
  >) {
    // Exakte Übereinstimmung beendet die Suche mit höchster Zuverlässigkeit
    if (aliases.includes(candidate)) {
      return field;
    }
  }

  // 1) E-Mail-Felder (email3 -> email2 -> email) VOR Telefon und Adresse prüfen,
  // damit z. B. "Mail privat" oder "Privatmail" niemals bei homePhone landet
  const isNonEmailMailHeader = /\b(?:mailing\s*list|mailings|mailbox)\b/.test(candidate);
  if (!isNonEmailMailHeader) {
    if (
      candidate.includes('e mail 3') ||
      candidate.includes('email 3') ||
      candidate.includes('mail 3') ||
      candidate.includes('e mail adresse 3') ||
      candidate.includes('emailadresse 3') ||
      /dritt.*mail/.test(candidate)
    ) {
      return 'email3';
    }
    if (
      candidate.includes('e mail 2') ||
      candidate.includes('email 2') ||
      candidate.includes('mail 2') ||
      candidate.includes('e mail adresse 2') ||
      candidate.includes('emailadresse 2') ||
      /zweit.*mail|alternativ.*mail|ersatz.*mail/.test(candidate)
    ) {
      return 'email2';
    }
    if (
      candidate.includes('e mail') ||
      candidate.includes('email') ||
      candidate.includes('mailadr') ||
      candidate.includes('e post') ||
      candidate.includes('epost') ||
      candidate.includes('e adr') ||
      /\bmail\b/.test(candidate) ||
      /(?:privat|gesch(?:äft|aeft)|dienst|büro|buero|firmen|kunden|kontakt|haupt|arbeit|work|home|business|office)mail/.test(
        candidate,
      )
    ) {
      return 'email';
    }
  }

  // 2) Website-/URL-Spalten VOR Adressen prüfen ("Webadresse" / "Internetadresse" -> website)
  if (
    candidate.includes('homepage') ||
    candidate.includes('website') ||
    candidate.includes('webseite') ||
    candidate.includes('webadresse') ||
    candidate.includes('internetadresse') ||
    /\burl\b/.test(candidate)
  ) {
    return 'website';
  }

  // 3) Explizite Privat-/Wohnadressen VOR Telefonnummern prüfen ("Privatadresse", "Straße privat" -> homeStreet)
  const isExplicitHomeAddr =
    candidate !== 'wohnort' &&
    (/\b(?:privat|home|wohn)\b/.test(candidate) ||
      /(?:privat|wohn)(?:adr|anschr|str|plz|ort|stadt|land|bundesl)/.test(candidate));
  if (isExplicitHomeAddr) {
    if (candidate.includes('plz') || candidate.includes('postl') || candidate.includes('zip')) {
      return 'homePostalCode';
    }
    if (candidate.includes('bundesland') || /\bstate\b/.test(candidate)) {
      return 'homeState';
    }
    if (/\bland\b/.test(candidate) || candidate.includes('country')) {
      return 'homeCountry';
    }
    if (candidate.includes('ort') || candidate.includes('stadt') || candidate.includes('city')) {
      return 'homeCity';
    }
    if (
      candidate.includes('straß') ||
      candidate.includes('strass') ||
      candidate.includes('hausnr') ||
      candidate.includes('hausnummer') ||
      candidate.includes('anschrift') ||
      candidate.includes('adresse') ||
      candidate.includes('address') ||
      /\bstr\b/.test(candidate) ||
      /\badr\b/.test(candidate)
    ) {
      return 'homeStreet';
    }
  }

  // 4) Personenbezogene Namens- und Beziehungsfelder zuordnen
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
  if (
    candidate.includes('spitzname') ||
    candidate.includes('nickname') ||
    /\bnick\b/.test(candidate)
  ) {
    return 'nickName';
  }
  if (
    candidate.includes('ehepartner') ||
    candidate.includes('lebenspartner') ||
    /\bspouse\b/.test(candidate) ||
    candidate === 'partner' ||
    candidate.startsWith('partner ')
  ) {
    return 'spouseName';
  }

  // 5) Beruf/Beschäftigung (`profession`) und Position/Jobtitel (`jobTitle`) getrennt erkennen
  if (
    candidate.includes('beschäftig') ||
    candidate.includes('beschaeftig') ||
    candidate.includes('erwerbstätig') ||
    candidate.includes('erwerbstaetig') ||
    candidate.includes('berufsstand') ||
    candidate.includes('profession') ||
    candidate.includes('occupation') ||
    candidate.includes('gewerbe')
  ) {
    return 'profession';
  }
  // Jobtitel / Position VOR allgemeinem Titel/Anrede prüfen ("Jobtitel" -> jobTitle, nicht title; "Beruf 1" bleibt jobTitle)
  if (
    candidate.includes('jobtitel') ||
    candidate.includes('job title') ||
    candidate.includes('jobtitle') ||
    candidate.includes('beruf') ||
    candidate.includes('tätig') ||
    candidate.includes('taetig') ||
    candidate.includes('position') ||
    candidate.includes('funktion')
  ) {
    return 'jobTitle';
  }
  // Titel / Anrede nur ohne "job"-Bezug erkennen
  if (
    !candidate.includes('job') &&
    (candidate.includes('anrede') ||
      candidate === 'anr' ||
      candidate.startsWith('anr ') ||
      /\btitel\b/.test(candidate))
  ) {
    return 'title';
  }
  // Abteilungs-Spalten und gängige Abkürzung "abt" erkennen
  if (candidate.includes('abteilung') || candidate === 'abt' || candidate.startsWith('abt ')) {
    return 'department';
  }
  // Bürostandort / Arbeitsort für Outlook-Feld officeLocation erkennen
  if (
    candidate.includes('büroort') ||
    candidate.includes('bueroort') ||
    candidate.includes('bürostandort') ||
    candidate.includes('buerostandort') ||
    candidate.includes('office location') ||
    candidate.includes('officelocation') ||
    candidate.includes('arbeitsort') ||
    candidate.includes('standort') ||
    /\bbüro\b|\bbuero\b|\bzimmer\b|\braum\b|\betage\b/.test(candidate)
  ) {
    return 'officeLocation';
  }

  // 6) Mobiltelefon strikt mit Wortgrenze und Ausschluss von "Immobilien" erkennen
  if (
    !candidate.includes('immobil') &&
    (/\bmobil/.test(candidate) ||
      candidate.includes('handy') ||
      /\bfunk/.test(candidate) ||
      /\bcell\b/.test(candidate) ||
      candidate === 'mob' ||
      candidate.startsWith('mob '))
  ) {
    return 'mobile';
  }
  // Private Telefonnummern NUR bei expliziten Telefon-Indikatoren zuordnen (niemals bloßes "privat"!)
  if (
    candidate.includes('home phone') ||
    candidate.includes('private phone') ||
    candidate.includes('home tel') ||
    candidate.includes('telp') ||
    candidate.includes('tel p') ||
    candidate.includes('tel priv') ||
    candidate.includes('privtel') ||
    candidate.includes('privattelefon') ||
    candidate.includes('priv telefon') ||
    candidate === 'privat' ||
    (candidate.includes('privat') &&
      /\b(?:tel|telefon|fon|ruf|nr|nummer|festnetz|phone)\b/.test(candidate))
  ) {
    return 'homePhone';
  }
  // Geschäftliche Telefon- oder Faxnummern (Fax bleibt geschäftlich) zuordnen
  if (
    candidate.includes('telefon') ||
    candidate.includes('phone') ||
    candidate.includes('telnr') ||
    candidate.includes('telg') ||
    candidate.includes('tel g') ||
    candidate.includes('durchwahl') ||
    /\bfax\b/.test(candidate) ||
    candidate.includes('telefax') ||
    candidate === 'tel' ||
    candidate.startsWith('tel ') ||
    candidate === 'fon' ||
    candidate.startsWith('fon ')
  ) {
    return 'businessPhone';
  }

  // 7) Firmen-/Organisations- und Arbeitgeber-Spalten zuordnen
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
  // 8) Straßen-, Anschriften- und Hausnummern-Spalten (werden später in streetParts kombiniert)
  if (
    candidate.includes('straß') ||
    candidate.includes('strass') ||
    candidate.includes('hausnr') ||
    candidate.includes('hausnummer') ||
    candidate === 'hnr' ||
    candidate.startsWith('hnr ') ||
    candidate.includes('anschrift') ||
    candidate.includes('adresse') ||
    candidate === 'str' ||
    candidate.startsWith('str ')
  ) {
    return 'street';
  }
  // Postleitzahl-Spalten zuordnen
  if (candidate.includes('plz') || candidate.includes('postl') || candidate.includes('zip')) {
    return 'postalCode';
  }
  // Orts-/Stadt-Spalten zuordnen (neutrales "Wohnort" wird ggf. in suggestColumnMapping zu homeCity hochgestuft)
  if (
    candidate === 'ort' ||
    candidate === 'stadt' ||
    candidate.includes('wohnort') ||
    /\bstadt\b/.test(candidate)
  ) {
    return 'city';
  }
  // Bundesland-/Staats-Spalten zuordnen
  if (candidate.includes('bundesland') || candidate === 'province' || candidate === 'state') {
    return 'state';
  }
  // Länder-Spalten (z. B. "Business Country/Region", "Land (Geschäftlich)") zuordnen
  if (
    /\bcountry\b/.test(candidate) ||
    candidate === 'land' ||
    candidate.startsWith('land ') ||
    candidate.endsWith(' land') ||
    /\bstaat\b/.test(candidate)
  ) {
    return 'country';
  }
  // Geburtstags-Spalten inklusive Kurzform "geb" zuordnen
  if (
    candidate.includes('geburt') ||
    candidate.includes('gebdat') ||
    candidate === 'geb' ||
    candidate.startsWith('geb ') ||
    candidate.includes('birthday')
  ) {
    return 'birthday';
  }
  // Notizen mit Wortgrenze für "geschl", damit "Abgeschlossen" niemals hier landet
  if (
    candidate.includes('bemerk') ||
    candidate.includes('notiz') ||
    candidate.includes('kdnr') ||
    candidate.includes('kundennum') ||
    /\bgeschl(?:echt)?\b/.test(candidate) ||
    candidate.includes('kommentar')
  ) {
    return 'notes';
  }
  // Profilbild-Spalten zuordnen
  if (candidate.includes('photo') || candidate.includes('foto') || candidate.includes('avatar')) {
    return 'photoUrl';
  }

  return 'ignore';
}

/**
 * Ordnet eine rohe Tabellenüberschrift unter Berücksichtigung optionaler Personen-Nummern zu.
 * @param rawHeader Roher Spaltenname.
 * @param ignoreNumberSuffix Wenn `true`, wird eine führende/nachgestellte Personennummer abgestreift.
 * @returns Erkanntes Kontakt-Zielfeld.
 */
export function matchHeaderToField(rawHeader: string, ignoreNumberSuffix = false): MappableField {
  const parsed = parseHeaderIndex(rawHeader);
  // Leere Überschriften ignorieren
  if (!parsed.normalizedFull) return 'ignore';

  // Sowohl Gesamt- als auch Basis-Überschrift gegen Nicht-Kontakt-Regeln absichern
  if (isIgnoredNonContactHeader(parsed.normalizedFull) || isIgnoredNonContactHeader(parsed.baseHeader)) {
    return 'ignore';
  }

  // Wenn die Suffixnummer Teil des Feldnamens sein kann (z. B. "E-Mail 2", "Telefon 2"), zuerst exakt prüfen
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
 * @param headers Liste der Spaltenüberschriften.
 * @param mapping Vorläufiges Spalten-Mapping.
 * @returns Strukturinformation über erkannte Personengruppen je Spalte.
 */
export function detectTablePersonGroups(
  headers: string[],
  mapping: Record<number, MappableField>,
): TablePersonGroups {
  const columnPersonIndex: Record<number, number | null> = {};
  const coreIndicesByField = new Map<MappableField, Set<number>>();
  const allIndices = new Set<number>();

  // Alle Spalten nach Personen-Suffix/Präfix untersuchen
  headers.forEach((h, idx) => {
    const field = mapping[idx];
    // Ignorierte oder ungemappte Spalten gehören zu keiner Personengruppe
    if (!field || field === 'ignore') {
      columnPersonIndex[idx] = null;
      return;
    }
    const { personIndex } = parseHeaderIndex(h || '');
    columnPersonIndex[idx] = personIndex;
    // Spalten mit erkannter Personennummer den jeweiligen Gruppen zuordnen
    if (personIndex !== null) {
      allIndices.add(personIndex);
      // Nur Kern-Personenfelder (Name, Geburtstag, Beruf) lösen den Multi-Personen-Modus aus
      if (PERSON_CORE_FIELDS.has(field)) {
        const set = coreIndicesByField.get(field) ?? new Set<number>();
        set.add(personIndex);
        coreIndicesByField.set(field, set);
      }
    }
  });

  let isMultiPerson = false;
  // Multi-Personen-Modus nur aktivieren, wenn ein Kernfeld >= 2 Indizes oder Index >= 2 trägt
  for (const set of coreIndicesByField.values()) {
    // Mindestens zwei verschiedene Personennummern oder explizite Person 2+ bestätigen Multi-Personen-Tabelle
    if (set.size >= 2 || Array.from(set).some((n) => n >= 2)) {
      isMultiPerson = true;
      break;
    }
  }

  // Erkannte Personenindizes aufsteigend sortieren, sofern Multi-Personen-Modus aktiv ist
  const personIndices = isMultiPerson
    ? Array.from(allIndices).sort((a, b) => a - b)
    : [];

  return {
    isMultiPerson,
    personIndices,
    columnPersonIndex: isMultiPerson ? columnPersonIndex : {},
  };
}

/**
 * Leitet ein Kontaktfeld aus Beispielwerten einer Spalte ohne aussagekräftige Überschrift ab.
 * @param values Stichprobe der Spaltenwerte.
 * @param usedFields Bereits belegte Zielfelder derselben Personengruppe.
 * @returns Abgeleitetes Zielfeld oder `'ignore'`.
 */
function inferFieldFromSamples(values: string[], usedFields: Set<MappableField>): MappableField {
  // Alle Beispielzellen trimmen und leere Werte ausklammern
  const nonEmpty = values.map((v) => v.trim()).filter(Boolean);
  // Spalten ohne Beispielwerte bleiben unzugeordnet
  if (nonEmpty.length === 0) return 'ignore';

  // IBAN-, Währungs- oder SF-Spalten anhand eines 40%-Schwellenwerts niemals zuordnen
  const nonContactCount = nonEmpty.filter(
    (v) => isIbanValue(v) || isCurrencyOrNumericCodeValue(v),
  ).length;
  if (nonContactCount >= Math.max(1, Math.floor(nonEmpty.length * 0.4))) {
    return 'ignore';
  }

  // Mehrheitlich gültige E-Mail-Adressen (inkl. mailto:/Hyperlink/Mehrfachzellen) auf email -> email2 -> email3 abbilden
  const emailCount = nonEmpty.filter((v) => extractEmailsFromCell(v).length > 0).length;
  if (emailCount >= Math.max(1, Math.floor(nonEmpty.length * 0.5))) {
    if (!usedFields.has('email')) return 'email';
    if (!usedFields.has('email2')) return 'email2';
    return 'email3';
  }

  // Bild-URLs (.jpg, .png, ...) bevorzugt dem Profilfoto-Feld zuordnen
  const photoUrlCount = nonEmpty.filter((v) => {
    const cleaned = cleanUrlCell(v);
    return Boolean(cleaned && /^https?:\/\/.+\.(?:jpg|jpeg|png|webp|gif)(?:\?.*)?$/i.test(cleaned));
  }).length;
  if (photoUrlCount >= Math.max(1, Math.floor(nonEmpty.length * 0.5)) && !usedFields.has('photoUrl')) {
    return 'photoUrl';
  }

  // Sonstige Web-URLs als Website vorschlagen
  const urlCount = nonEmpty.filter((v) => {
    const cleaned = cleanUrlCell(v);
    return Boolean(cleaned && /^(?:https?:\/\/|www\.)/i.test(cleaned));
  }).length;
  if (urlCount >= Math.max(1, Math.floor(nonEmpty.length * 0.5)) && !usedFields.has('website')) {
    return 'website';
  }

  // Datum VOR Telefon prüfen, damit Daten wie 14.05.1985 niemals als Telefonnummer erkannt werden
  const dateCount = nonEmpty.filter((v) => isDateLikeValue(v) || Boolean(normalizeBirthday(v))).length;
  if (dateCount >= Math.max(1, Math.floor(nonEmpty.length * 0.6))) {
    return !usedFields.has('birthday') ? 'birthday' : 'ignore';
  }

  // Plausible Rufnummern anhand typischer Mobilvorwahlen oder bereits belegter Geschäftsnummer einordnen
  const phoneCount = nonEmpty.filter((v) => isPlausiblePhoneValue(v)).length;
  if (phoneCount >= Math.max(1, Math.floor(nonEmpty.length * 0.5))) {
    const looksMobile = nonEmpty.some((v) => /^(?:\+49|0049|0)\s*1[567]/.test(v));
    if (looksMobile && !usedFields.has('mobile')) return 'mobile';
    return usedFields.has('businessPhone') ? 'mobile' : 'businessPhone';
  }

  // Reine 5-stellige Zahlenblöcke als deutsche Postleitzahl vorschlagen
  const plzCount = nonEmpty.filter((v) => /^\d{5}$/.test(v)).length;
  if (plzCount >= Math.max(1, Math.floor(nonEmpty.length * 0.6)) && !usedFields.has('postalCode')) {
    return 'postalCode';
  }

  // Rechtsformen (GmbH, AG, ...) in Stichproben identifizieren Firmennamen
  const companyCount = nonEmpty.filter((v) =>
    /(?:gmbh|ag\b|kg\b|ug\b|inc\.|ltd\.|llc|corp\.|e\.v\.|mbh)/i.test(v),
  ).length;
  if (companyCount >= 1 && !usedFields.has('company')) {
    return 'company';
  }

  // Name-Heuristik nur für reine Textwerte ohne Ziffern
  const pureNameWords = nonEmpty.filter((v) => /^[A-ZÄÖÜ][a-zäöüß-]+(?:\s+[A-ZÄÖÜ][a-zäöüß-]+)*$/.test(v));
  if (pureNameWords.length >= Math.max(1, Math.floor(nonEmpty.length * 0.6))) {
    // Noch kein Namensfeld belegt: bei überwiegend mehrteiligen Werten fullName, sonst firstName
    if (!usedFields.has('fullName') && !usedFields.has('firstName')) {
      const twoWords = pureNameWords.filter((v) => v.includes(' ')).length;
      if (twoWords >= Math.max(1, Math.floor(nonEmpty.length * 0.5))) {
        return 'fullName';
      }
      return 'firstName';
    } else if (usedFields.has('firstName') && !usedFields.has('lastName')) {
      // Zweite reine Namensspalte nach Vorname als Nachname vorschlagen
      return 'lastName';
    }
  }

  return 'ignore';
}

/**
 * Erstellt einen intelligenten Spalten-Mapping-Vorschlag für eine Tabelle.
 * Verhindert das Umbiegen von Fax/Telefax sowie von "Telefon 2", sofern in derselben
 * Personengruppe eine dedizierte Mobil-Spalte vorhanden ist, wertet "Name" neben "Vorname"
 * automatisch als Nachname und rettet eindeutige E-Mails/Mobilnummern/URLs aus unbekannten Spalten.
 * @param headers Spaltenüberschriften.
 * @param sampleRows Stichproben der Datenzeilen.
 * @param hasHeaderRow Gibt an, ob die erste Zeile echte Spaltentitel enthält.
 * @returns Zuordnung von Spaltenindex auf Zielfeld.
 */
export function suggestColumnMapping(
  headers: string[],
  sampleRows: string[][],
  hasHeaderRow: boolean,
): Record<number, MappableField> {
  const mapping: Record<number, MappableField> = {};
  // Maximale Spaltenanzahl aus Überschriften und Stichprobenzeilen bestimmen
  const colCount = Math.max(
    headers.length,
    ...sampleRows.map((r) => r.length),
    0,
  );
  // Bis zu 50 Datenzeilen als breitere Stichprobe nutzen (bessere Erkennung bei Lücken am Tabellenanfang)
  const sampleSlice = sampleRows.slice(0, 50);

  // Vorab prüfen, ob Multi-Personen-Spalten (z. B. Vname 1 + Vname 2) existieren
  const preliminary: Record<number, MappableField> = {};
  if (hasHeaderRow) {
    // Jede Spaltenüberschrift ohne Nummernsuffix vormappen, um Personengruppen zu erkennen
    for (let i = 0; i < colCount; i++) {
      if (headers[i]) {
        preliminary[i] = matchHeaderToField(headers[i], true);
      }
    }
  }
  const personGroups = hasHeaderRow
    ? detectTablePersonGroups(headers, preliminary)
    : { isMultiPerson: false, personIndices: [], columnPersonIndex: {} };

  // Vorab je Personengruppe zentrale Ankerfelder erfassen (Mobil, Vorname, Nachname, Privatadress-Anker)
  const mobileGroups = new Set<number | 'global'>();
  const firstNameGroups = new Set<number | 'global'>();
  const lastNameGroups = new Set<number | 'global'>();
  const homeAddrGroups = new Set<number | 'global'>();
  const hasExplicitHomeCityGroups = new Set<number | 'global'>();
  if (hasHeaderRow) {
    // Alle Spalten auf Gruppen-Anker prüfen
    for (let i = 0; i < colCount; i++) {
      const candidate = matchHeaderToField(headers[i] ?? '', personGroups.isMultiPerson);
      const groupKey = personGroups.isMultiPerson
        ? (personGroups.columnPersonIndex[i] ?? 'global')
        : 'global';
      // Gefundene Schlüsselrollen je Personengruppe für kontextabhängige Upgrades vormerken
      if (candidate === 'mobile') {
        mobileGroups.add(groupKey);
      } else if (candidate === 'firstName') {
        firstNameGroups.add(groupKey);
      } else if (candidate === 'lastName') {
        lastNameGroups.add(groupKey);
      } else if (candidate === 'homeStreet' || candidate === 'homePostalCode') {
        homeAddrGroups.add(groupKey);
      } else if (candidate === 'homeCity') {
        hasExplicitHomeCityGroups.add(groupKey);
      }
    }
  }

  const usedGlobal = new Set<MappableField>();
  const usedByPerson = new Map<number, Set<MappableField>>();

  // Alle Spalten einzeln durchgehen und ohne Konflikte zuordnen
  for (let i = 0; i < colCount; i++) {
    let field: MappableField = 'ignore';
    const rawHeader = headers[i] ?? '';
    const parsedH = parseHeaderIndex(rawHeader);
    const pIdx = personGroups.isMultiPerson ? personGroups.columnPersonIndex[i] ?? null : null;
    const groupKey: number | 'global' = pIdx !== null ? pIdx : 'global';
    const used =
      pIdx !== null
        ? (usedByPerson.get(pIdx) ?? new Set<MappableField>())
        : usedGlobal;

    // Wenn eine echte Kopfzeile vorliegt, zuerst anhand der Spaltenüberschrift mappen
    if (hasHeaderRow && rawHeader.trim()) {
      const candidate = matchHeaderToField(rawHeader, personGroups.isMultiPerson);
      const isFaxHeader = /\bfax\b|telefax/i.test(rawHeader);
      // Konflikte bei wiederholten E-Mail-/Telefon-Spalten sowie kontextabhängigen Feldern auflösen
      if (candidate !== 'ignore') {
        if (candidate === 'email') {
          // Mehrere E-Mail-Spalten innerhalb einer Gruppe auf email -> email2 -> email3 verteilen
          if (!used.has('email')) {
            field = 'email';
          } else if (!used.has('email2')) {
            field = 'email2';
          } else {
            field = 'email3';
          }
        } else if (candidate === 'email2' && used.has('email2')) {
          field = 'email3';
        } else if (
          candidate === 'fullName' &&
          parsedH.baseHeader === 'name' &&
          !used.has('lastName') &&
          !lastNameGroups.has(groupKey) &&
          (firstNameGroups.has(groupKey) || (groupKey === 'global' && firstNameGroups.size > 0))
        ) {
          // Steht "Name" neben einer Vornamen-Spalte (auch gemeinsam bei Vname 1/2), ohne expliziten Nachnamen -> Nachname
          field = 'lastName';
        } else if (
          candidate === 'city' &&
          /\bwohnort\b/.test(parsedH.baseHeader) &&
          !used.has('homeCity') &&
          homeAddrGroups.has(groupKey) &&
          !hasExplicitHomeCityGroups.has(groupKey)
        ) {
          // Neutrales "Wohnort" nur dann zu homeCity hochstufen, wenn Privatstraße/-PLZ vorhanden ist
          field = 'homeCity';
          hasExplicitHomeCityGroups.add(groupKey);
        } else if (candidate === 'businessPhone' && used.has('businessPhone')) {
          // Fax/Telefax niemals auf Mobil oder Privat umbiegen
          if (isFaxHeader) {
            field = 'businessPhone';
          } else if (mobileGroups.has(groupKey)) {
            // Wenn in derselben Gruppe eine echte Mobil-Spalte wartet, Telefon 2 auf Privat oder Geschäft belassen
            field = used.has('homePhone') ? 'businessPhone' : 'homePhone';
          } else {
            field = used.has('mobile') ? 'homePhone' : 'mobile';
          }
        } else {
          field = candidate;
        }
      }
    }

    // Bis zu 15 nicht-leere Beispielwerte aus den ersten 50 Zeilen sammeln
    const collectSamples = (): string[] =>
      sampleSlice
        .map((r) => (r[i] ?? '').trim())
        .filter(Boolean)
        .slice(0, 15);

    if (field === 'ignore' && (!hasHeaderRow || isGenericHeaderName(rawHeader))) {
      // Vollständige Heuristik nur bei fehlender oder generischer Überschrift (z. B. "Spalte 1")
      field = inferFieldFromSamples(collectSamples(), used);
    } else if (
      field === 'ignore' &&
      !isIgnoredNonContactHeader(parsedH.normalizedFull) &&
      !isIgnoredNonContactHeader(parsedH.baseHeader)
    ) {
      // Sichere Inhaltsrettung für unbekannte, nicht-ignorierte Spalten (z. B. "Kontaktinfo"):
      // nur eindeutige E-Mails, Mobil-/Internationale Nummern oder Web-URLs retten; "XYZ-Code"/"SF-Nr" bleiben ignoriert
      const samples = collectSamples();
      if (samples.length > 0) {
        const nonContactCount = samples.filter(
          (v) => isIbanValue(v) || isCurrencyOrNumericCodeValue(v),
        ).length;
        if (nonContactCount < Math.max(1, Math.floor(samples.length * 0.4))) {
          const emailHits = samples.filter((v) => extractEmailsFromCell(v).length > 0).length;
          const phoneHits = samples.filter(
            (v) => isPlausiblePhoneValue(v) && /^(?:\+|00|0\s*1[567])/.test(v),
          ).length;
          const urlHits = samples.filter((v) => {
            const u = cleanUrlCell(v);
            return Boolean(u && /^(?:https?:\/\/|www\.)/i.test(u));
          }).length;

          // Eindeutige E-Mail-Spalten ab 40 % Trefferquote übernehmen
          if (emailHits >= Math.max(1, Math.ceil(samples.length * 0.4))) {
            field = !used.has('email') ? 'email' : !used.has('email2') ? 'email2' : 'email3';
          } else if (phoneHits >= Math.max(1, Math.ceil(samples.length * 0.6))) {
            // Eindeutige Mobil- oder internationale Rufnummern ab 60 % Trefferquote übernehmen
            const looksMobile = samples.some((v) => /^(?:\+49|0049|0)\s*1[567]/.test(v));
            if (looksMobile && !used.has('mobile')) {
              field = 'mobile';
            } else if (!used.has('businessPhone')) {
              field = 'businessPhone';
            } else if (!used.has('homePhone')) {
              field = 'homePhone';
            }
          } else if (urlHits >= Math.max(1, Math.ceil(samples.length * 0.6))) {
            // Eindeutige Web- oder Bild-URLs ab 60 % Trefferquote zuordnen
            const imageHits = samples.filter((v) => {
              const u = cleanUrlCell(v);
              return Boolean(
                u && /^https?:\/\/.+\.(?:jpg|jpeg|png|webp|gif)(?:\?.*)?$/i.test(u),
              );
            }).length;
            if (
              imageHits >= Math.max(1, Math.ceil(samples.length * 0.6)) &&
              !used.has('photoUrl')
            ) {
              field = 'photoUrl';
            } else if (!used.has('website')) {
              field = 'website';
            }
          }
        }
      }
    }

    // Belegte Felder pro Personengruppe bzw. global festhalten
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

/**
 * Analysiert eine CSV-, TSV- oder Excel-Datei (.xlsx/.xls/.ods) in eine Vorschau
 * inklusive Encoding-Reparatur, Datumsformatierung (`yyyy-mm-dd`) und Mapping-Vorschlag.
 * @param buffer Roher Dateipuffer.
 * @param fileName Ursprünglicher Dateiname.
 * @returns Vollständige `TabularInspection` mit allen nicht-leeren Blättern.
 */
export function inspectTabularBuffer(
  buffer: ArrayBuffer | Uint8Array,
  fileName: string,
): TabularInspection {
  const ext = fileName.toLowerCase().split('.').pop() || '';
  const isCsv = ext === 'csv' || ext === 'tsv';

  // Textbasierte CSV/TSV-Dateien zuerst zeichensatzsicher dekodieren und per PapaParse zerlegen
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

    // Alle CSV-Zellen einheitlich in getrimmte Strings umwandeln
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

  // Excel-/Calc-Arbeitsmappen mit cellDates auslesen, damit echte Datumszellen eindeutig als Date erkannt werden
  const workbook = XLSX.read(buffer, { type: 'array', cellDates: true });
  const sheets: SheetPreview[] = [];

  // Jedes Tabellenblatt prüfen und nicht-leere Zeilen in Vorschau übernehmen
  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName];
    // Nicht vorhandene Blatt-Referenzen überspringen
    if (!sheet) continue;
    // Rohe Werte (für echte Date-Objekte) und formatierte Strings (z. B. führende Nullen bei PLZ) kombinieren
    const rawMatrix = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
      header: 1,
      defval: '',
      raw: true,
    });
    const formattedMatrix = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
      header: 1,
      defval: '',
      raw: false,
    });
    // Matrix zeilen- und zellenweise normalisieren und komplett leere Zeilen herausfiltern
    const rows = rawMatrix
      .map((r, rIdx) => {
        // Ungültige Nicht-Array-Zeilen sicher als leere Zeile behandeln
        if (!Array.isArray(r)) return [];
        const fmtRow = Array.isArray(formattedMatrix[rIdx]) ? formattedMatrix[rIdx] : [];
        const maxLen = Math.max(r.length, fmtRow.length);
        const cells: string[] = [];
        // Jede Spaltenzelle zusammenführen: Date -> YYYY-MM-DD, sonst formatierter String
        for (let cIdx = 0; cIdx < maxLen; cIdx++) {
          const rawCell = r[cIdx];
          if (rawCell instanceof Date && !Number.isNaN(rawCell.getTime())) {
            // SheetJS erzeugt Excel-Datumszellen lokalzeitbezogen; getFullYear/getMonth/getDate liefert exakt das Zell-Datum
            const yyyy = String(rawCell.getFullYear()).padStart(4, '0');
            const mm = String(rawCell.getMonth() + 1).padStart(2, '0');
            const dd = String(rawCell.getDate()).padStart(2, '0');
            cells.push(`${yyyy}-${mm}-${dd}`);
          } else {
            const fmtCell = fmtRow[cIdx] ?? rawCell;
            cells.push(fmtCell == null ? '' : String(fmtCell).trim());
          }
        }
        return cells;
      })
      .filter((r) => r.some((cell) => cell !== ''));

    // Komplett leere Arbeitsblätter nicht in der Vorschau anzeigen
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

/**
 * Bereitet bereits extrahierte Rohtabellen (z. B. aus Access .accdb/.mdb) für das Spalten-Mapping auf.
 * @param fileName Ursprünglicher Dateiname.
 * @param rawSheets Rohe Tabellenblätter mit Namen und Zeilenmatrix.
 * @param fileKind Dateikategorie (`accdb`, `excel`, `csv`).
 * @returns Aufbereitete `TabularInspection`.
 */
export function inspectRawSheets(
  fileName: string,
  rawSheets: Array<{ name: string; rows: string[][] }>,
  fileKind: 'csv' | 'excel' | 'accdb' = 'accdb',
): TabularInspection {
  const sheets: SheetPreview[] = [];

  // Alle gelieferten Tabellen bereinigen und Mapping vorschlagen
  for (const raw of rawSheets) {
    // Zellen trimmen und vollständig leere Tabellenzeilen entfernen
    const rows = raw.rows
      .map((r) => r.map((c) => (c == null ? '' : String(c).trim())))
      .filter((r) => r.some((cell) => cell !== ''));
    // Leere Access-/Tabellenblätter überspringen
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

/**
 * Teilt kombinierte Postleitzahl-/Ortsangaben (z. B. `"10115 Berlin"`) automatisch auf,
 * sobald nur eines der beiden Adressfelder belegt ist.
 * @param postalCode Optionaler PLZ-Wert.
 * @param city Optionaler Orts-Wert.
 * @returns Getrennte `postalCode`- und `city`-Werte.
 */
export function splitCombinedPlzCity(
  postalCode?: string,
  city?: string,
): { postalCode?: string; city?: string } {
  // Nur PLZ ausgefüllt: prüfen, ob der Ort direkt dahinter steht (z. B. "10115 Berlin")
  if (postalCode && !city) {
    const m = postalCode.trim().match(/^(\d{4,5})[\s,/-]+(.+)$/);
    if (m) {
      return { postalCode: m[1].trim(), city: m[2].trim() };
    }
  }
  // Nur Ort ausgefüllt: prüfen, ob die PLZ direkt davor steht (z. B. "10115 Berlin")
  if (city && !postalCode) {
    const m = city.trim().match(/^(\d{4,5})[\s,/-]+(.+)$/);
    if (m) {
      return { postalCode: m[1].trim(), city: m[2].trim() };
    }
  }
  return { postalCode, city };
}

/** Zwischenspeicher zum Aufsammeln mehrerer Spalten einer Tabellenzeile vor der Kontakt-Erzeugung. */
interface RowAccumulator {
  mapped: Partial<Record<Exclude<MappableField, 'ignore'>, string>>;
  streetParts: string[];
  homeStreetParts: string[];
  noteParts: string[];
  emails: ContactEmail[];
  phones: ContactPhone[];
}

/**
 * Erstellt einen leeren Zeilen-Akkumulator.
 * @returns Frischer `RowAccumulator`.
 */
function createAccumulator(): RowAccumulator {
  return {
    mapped: {},
    streetParts: [],
    homeStreetParts: [],
    noteParts: [],
    emails: [],
    phones: [],
  };
}

/**
 * Schreibt einen einzelnen Zellwert in das zugeordnete Zielfeld eines Zeilen-Akkumulators.
 * Verarbeitet Mehrfach-E-Mails, Access-Hyperlinks, Mehrfach-Rufnummern mit Labels sowie
 * getrennte Geschäfts- und Privatstraßen und filtert ungültige Nicht-Rufnummern aus.
 * @param acc Ziel-Akkumulator.
 * @param field Zugeordnetes Zielfeld.
 * @param val Bereinigter Zellwert.
 * @param headerLabel Optionale Spaltenüberschrift zur Kennzeichnung von Notizen.
 */
function applyCellToAccumulator(
  acc: RowAccumulator,
  field: Exclude<MappableField, 'ignore'>,
  val: string,
  headerLabel?: string,
): void {
  // E-Mail-Felder (inkl. Hyperlinks/Mehrfachzellen) bereinigt aufsammeln
  if (field === 'email' || field === 'email2' || field === 'email3') {
    const extracted = extractEmailsFromCell(val);
    if (extracted.length > 0) {
      acc.emails.push(...extracted);
    } else {
      // Rohwert erhalten, damit validateContact ungültige E-Mail-Eingaben sichtbar markiert
      acc.emails.push({ address: val });
    }
  } else if (field === 'mobile' || field === 'businessPhone' || field === 'homePhone') {
    // Telefonnummern bereinigt und typisiert extrahieren (IBANs/Daten/Vertragstexte werden verworfen)
    const phoneType: ContactPhone['type'] =
      field === 'mobile' ? 'mobile' : field === 'homePhone' ? 'home' : 'business';
    const extracted = extractPhonesFromCell(val, phoneType);
    if (extracted.length > 0) {
      acc.phones.push(...extracted);
    }
  } else if (field === 'street') {
    // Getrennte Geschäftsstraßen- und Hausnummern-Spalten später mit Leerzeichen verbinden
    acc.streetParts.push(val);
  } else if (field === 'homeStreet') {
    // Getrennte Privatstraßen- und Hausnummern-Spalten später mit Leerzeichen verbinden
    acc.homeStreetParts.push(val);
  } else if (field === 'website' || field === 'photoUrl') {
    // Access-Hyperlinks wie "Firma#https://firma.de#" auf die echte URL bereinigen
    const cleanedUrl = cleanUrlCell(val);
    if (cleanedUrl && !acc.mapped[field]) {
      acc.mapped[field] = cleanedUrl;
    }
  } else if (field === 'notes') {
    // Spezifische Quellspalten wie "KdNr" im Notizblock mit Spaltennamen präfixieren
    const cleanLabel = headerLabel?.trim();
    const isGenericNote =
      !cleanLabel || /^(?:notiz(?:en)?|bem(?:erkung(?:en)?)?|notes?|comment|info)$/i.test(cleanLabel);
    acc.noteParts.push(isGenericNote ? val : `${cleanLabel}: ${val}`);
  } else if (!acc.mapped[field]) {
    // Übrige Skalarfelder (Vorname, Nachname, Firma, Beruf, Ehepartner, ...) beim ersten Vorkommen setzen
    acc.mapped[field] = val;
  }
}

/**
 * Kombiniert einen primären Personen-Akkumulator mit optionalen gemeinsamen Zeilendaten
 * (Adresse, Firma, gemeinsame Notizen) zu einem normalisierten Kontakt.
 * @param primary Personenbezogener Akkumulator.
 * @param shared Gemeinsamer Akkumulator derselben Zeile oder `null`.
 * @param sourceFile Name der Quelldatei.
 * @param defaultCountryCode Optionale Standard-Landesvorwahl.
 * @returns Normalisierter `Contact` oder `null`, falls keine verwertbaren Felder vorliegen.
 */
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
  // Zusammengeführte Geschäftsstraßen- und Hausnummernteile übernehmen, falls vorhanden
  if (street) mapped.street = street;

  const homeStreetParts =
    primary.homeStreetParts.length > 0
      ? primary.homeStreetParts
      : (shared?.homeStreetParts ?? []);
  const homeStreet = homeStreetParts.join(' ').trim() || undefined;
  // Zusammengeführte Privatstraßen- und Hausnummernteile übernehmen, falls vorhanden
  if (homeStreet) mapped.homeStreet = homeStreet;

  const noteParts = [...(shared?.noteParts ?? []), ...primary.noteParts];
  const notes = noteParts.length > 0 ? noteParts.join('\n') : undefined;
  // Mehrere Notiz-Spalten mehrzeilig verbinden
  if (notes) mapped.notes = notes;

  const emails = [...primary.emails, ...(shared?.emails ?? [])];
  const phones = [...primary.phones, ...(shared?.phones ?? [])];

  const hasAny =
    Object.keys(mapped).length > 0 || emails.length > 0 || phones.length > 0;
  // Zeilen komplett ohne verwertbare Kontaktfelder überspringen
  if (!hasAny) return null;

  const addresses: ContactAddress[] = [];
  // Geschäftsadresse anlegen, sobald mindestens eine Adresskomponente belegt ist
  if (mapped.street || mapped.postalCode || mapped.city || mapped.state || mapped.country) {
    const bizSplit = splitCombinedPlzCity(mapped.postalCode, mapped.city);
    addresses.push({
      type: 'business',
      street: mapped.street,
      postalCode: bizSplit.postalCode,
      city: bizSplit.city,
      state: mapped.state,
      country: mapped.country,
    });
  }
  // Privatadresse getrennt anlegen, sobald mindestens eine private Adresskomponente belegt ist
  if (
    mapped.homeStreet ||
    mapped.homePostalCode ||
    mapped.homeCity ||
    mapped.homeState ||
    mapped.homeCountry
  ) {
    const homeSplit = splitCombinedPlzCity(mapped.homePostalCode, mapped.homeCity);
    addresses.push({
      type: 'home',
      street: mapped.homeStreet,
      postalCode: homeSplit.postalCode,
      city: homeSplit.city,
      state: mapped.homeState,
      country: mapped.homeCountry,
    });
  }

  return normalizeContact(
    {
      title: mapped.title,
      firstName: mapped.firstName,
      middleName: mapped.middleName,
      lastName: mapped.lastName,
      nickName: mapped.nickName,
      fullName: mapped.fullName,
      company: mapped.company,
      department: mapped.department,
      jobTitle: mapped.jobTitle,
      profession: mapped.profession,
      officeLocation: mapped.officeLocation,
      spouseName: mapped.spouseName,
      emails,
      phones,
      addresses,
      website: mapped.website,
      photoUrl: mapped.photoUrl,
      birthday: mapped.birthday,
      notes: mapped.notes,
      // Kategorien-String in bereinigtes Array aufspalten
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

/**
 * Erzeugt aus einer tabellarischen Matrix und dem gewählten Spalten-Mapping fertige Kontakte.
 * Spaltet erkannte Multi-Personen-Zeilen (z. B. Ehepartner) automatisch in einzelne Kontakte auf.
 * @param rows Gesamte Zeilenmatrix inklusive optionaler Kopfzeile.
 * @param mapping Zuordnung Spaltenindex -> Zielfeld.
 * @param hasHeaderRow Gibt an, ob `rows[0]` Überschriften enthält.
 * @param sourceFile Name der Quelldatei.
 * @param defaultCountryCode Optionale Standard-Landesvorwahl.
 * @param explicitHeaders Optional explizit übergebene Überschriften.
 * @returns Liste normalisierter Kontakte.
 */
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

  // Aktive Spaltenzuordnungen einmalig filtern und vorbereiten
  const entries = Object.entries(mapping)
    .filter(([, field]) => field !== 'ignore')
    .map(([colStr, field]) => ({
      idx: Number(colStr),
      field: field as Exclude<MappableField, 'ignore'>,
      header: headers[Number(colStr)],
    }));

  // Jede Datenzeile je nach Tabellentyp als Einzel- oder Multi-Personen-Datensatz auswerten
  for (const row of dataRows) {
    // Standardfall (1 Person pro Zeile): alle gemappten Zellen in einen gemeinsamen Akkumulator schreiben
    if (!personGroups.isMultiPerson) {
      const acc = createAccumulator();
      // Alle aktiven Spalten der Zeile einsammeln
      for (const { idx, field, header } of entries) {
        const val = (row[idx] ?? '').trim();
        // Leere Zellen auslassen
        if (!val) continue;
        applyCellToAccumulator(acc, field, val, header);
      }
      const contact = accumulatorToContact(acc, null, sourceFile, defaultCountryCode);
      // Nur gefüllte Kontakte übernehmen
      if (contact) contacts.push(contact);
      continue;
    }

    // Multi-Personen-Zeile (z. B. Vname 1 / Vname 2, geb 1 / geb 2, Beruf 1 / Beruf 2)
    const sharedAcc = createAccumulator();
    const personAccs = new Map<number, RowAccumulator>();
    // Für jede erkannte Personennummer (1, 2, ...) einen separaten Akkumulator vorbereiten
    for (const pIdx of personGroups.personIndices) {
      personAccs.set(pIdx, createAccumulator());
    }

    // Zellen entweder dem gemeinsamen Block oder dem jeweiligen Personen-Index zuordnen
    for (const { idx, field, header } of entries) {
      const val = (row[idx] ?? '').trim();
      // Leere Zellen ignorieren
      if (!val) continue;
      const pIdx = personGroups.columnPersonIndex[idx] ?? null;
      // Spalten ohne Personennummer (z. B. Adresse, Firma, KdNr) gelten für alle Personen der Zeile
      if (pIdx === null) {
        applyCellToAccumulator(sharedAcc, field, val, header);
      } else {
        const acc = personAccs.get(pIdx);
        if (acc) applyCellToAccumulator(acc, field, val, header);
      }
    }

    let createdForRow = 0;
    // Für jede gefüllte Person innerhalb der Zeile einen eigenständigen Kontakt anlegen
    for (const pIdx of personGroups.personIndices) {
      const pAcc = personAccs.get(pIdx);
      // Fehlende Gruppen-Map defensiv überspringen
      if (!pAcc) continue;
      const hasPersonOwnData =
        Object.keys(pAcc.mapped).length > 0 ||
        pAcc.emails.length > 0 ||
        pAcc.phones.length > 0 ||
        pAcc.streetParts.length > 0 ||
        pAcc.homeStreetParts.length > 0 ||
        pAcc.noteParts.length > 0;
      // Unausgefüllte Zweit-/Drittpersonen (z. B. kein Ehepartner in dieser Zeile) überspringen
      if (!hasPersonOwnData) continue;

      const contact = accumulatorToContact(pAcc, sharedAcc, sourceFile, defaultCountryCode);
      // Kontakt speichern und Zähler erhöhen, um späteren Fallback zu steuern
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

/**
 * Erzeugt den Textinhalt einer Muster-CSV-Datei (Semikolon-getrennt mit UTF-8-BOM) zum Ausprobieren.
 * @returns Muster-CSV als String.
 */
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
  // UTF-8 BOM voranstellen und jede Zeile mit maskierten Semikolon-Zellen verketten
  return '\uFEFF' + rows.map((r) => r.map((c) => `"${c.replace(/"/g, '""')}"`).join(';')).join('\r\n');
}

/**
 * Erzeugt eine binäre Muster-Excel-Datei (.xlsx) zum schnellen Testen des Imports.
 * @returns Excel-Arbeitsmappe als `Uint8Array`.
 */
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
