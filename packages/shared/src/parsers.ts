/**
 * @file parsers.ts
 * @description Lokale Offline-Parser für strukturierte und unstrukturierte Kontaktformate:
 * CSV, Excel, vCard (2.1/3.0/4.0 inkl. Quoted-Printable), MECARD-QR, LDIF, JSON, XML,
 * HTML, RTF, EML (inkl. MIME-Multipart) sowie die heuristische Text-/Signaturen-Erkennung.
 * Wichtig für schnelle, datenschutzfreundliche Extraktion ohne zwingenden KI-API-Aufruf.
 * Arbeitet eng mit `encoding.ts` (Zeichensatz-Reparatur), `normalize.ts` (Kontakt-Normalisierung)
 * und `tableInspector.ts` (Spalten-Alias-Matching und Nicht-Kontakt-Filter) zusammen und wird
 * sowohl von der Desktop-App (`apps/desktop/src/services/fileProcessor.ts`) als auch vom
 * Backend (`apps/backend/src/app.ts` und `apps/backend/src/aiExtractor.ts`) genutzt.
 */

import Papa from 'papaparse';
import * as XLSX from 'xlsx';
import { decodeTextBuffer } from './encoding.js';
import {
  cleanUrlCell,
  extractEmailsFromCell,
  normalizeContact,
  splitFullName,
} from './normalize.js';
import {
  extractPhonesFromCell,
  isCurrencyOrNumericCodeValue,
  isDateLikeValue,
  isIbanValue,
  matchHeaderToField,
  parseHeaderIndex,
  splitCombinedPlzCity,
} from './tableInspector.js';
import type {
  Contact,
  ContactAddress,
  ContactEmail,
  ContactPhone,
  MappableField,
  SupportedInputKind,
} from './types.js';

/** Dateiendungen, die als strukturierte Kontakt-/Tabellenformate eingestuft werden. */
const STRUCTURED_EXTENSIONS = new Set([
  'csv',
  'tsv',
  'xlsx',
  'xls',
  'xlsm',
  'xlsb',
  'ods',
  'accdb',
  'mdb',
  'xml',
  'vcf',
  'vcard',
  'ldif',
  'json',
]);

/** Bild-Dateiendungen für lokale QR-Auslese und optionalen KI-Vision-Fallback. */
const IMAGE_EXTENSIONS = new Set(['jpg', 'jpeg', 'png', 'webp', 'heic', 'bmp', 'gif']);

/** Typische Gruß- und Schlussformeln, die niemals als Kontaktname erkannt werden dürfen. */
const GREETING_LINE_REGEX =
  /^(?:viele\s+gr[uü][sß]e|liebe\s+gr[uü][sß]e|herzliche\s+gr[uü][sß]e|mit\s+freundlichen\s+gr[uü][sß]en|freundliche\s+gr[uü][sß]e|beste\s+gr[uü][sß]e|sch[oö]ne\s+gr[uü][sß]e|mfg|vg|lg|best\s+regards|kind\s+regards|warm\s+regards|sincerely|cheers|regards|hallo|guten\s+tag|guten\s+morgen|sehr\s+geehrte(?:\s+damen\s+und\s+herren)?)[,!.:;\s]*$/i;

/** Zuordnung häufiger benannter HTML-/XML-Entities auf ihre Unicode-Zeichen. */
const NAMED_HTML_ENTITIES: Record<string, string> = {
  nbsp: ' ',
  amp: '&',
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'",
  auml: 'ä',
  ouml: 'ö',
  uuml: 'ü',
  szlig: 'ß',
  Auml: 'Ä',
  Ouml: 'Ö',
  Uuml: 'Ü',
  euro: '€',
  ndash: '–',
  mdash: '—',
  lsquo: '‘',
  rsquo: '’',
  ldquo: '“',
  rdquo: '”',
  bdquo: '„',
  laquo: '«',
  raquo: '»',
  copy: '©',
  reg: '®',
  trade: '™',
  sect: '§',
  deg: '°',
  eacute: 'é',
  egrave: 'è',
  aacute: 'á',
  agrave: 'à',
  oacute: 'ó',
  uacute: 'ú',
  ntilde: 'ñ',
  ccedil: 'ç',
};

/**
 * Dekodiert benannte HTML-/XML-Entities (`&auml;`, `&euro;`, `&nbsp;`, ...) sowie
 * dezimale (`&#123;`) und hexadezimale (`&#x1F;`) Zeichenreferenzen.
 * WICHTIG: Bei HTML/XML stets NACH dem Entfernen der Tags aufrufen, um Markup-Injection
 * bzw. versehentliches Tag-Stripping von `&lt;...&gt;` zu vermeiden.
 * @param raw Roher Text mit HTML-/XML-Entities.
 * @returns Dekodierter Klartext.
 */
export function decodeHtmlEntities(raw: string): string {
  return raw
    .replace(/<!\[CDATA\[([\s\S]*?)\]\]>/g, '$1')
    // Hexadezimale Zeichenreferenzen (z. B. &#x20AC; -> €) sicher in Unicode-Codepoints auflösen
    .replace(/&#x([0-9a-fA-F]+);/g, (_m, hex: string) => {
      const cp = parseInt(hex, 16);
      return Number.isFinite(cp) && cp > 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : '';
    })
    // Dezimale Zeichenreferenzen (z. B. &#228; -> ä) auflösen
    .replace(/&#(\d+);/g, (_m, dec: string) => {
      const cp = parseInt(dec, 10);
      return Number.isFinite(cp) && cp > 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : '';
    })
    // Benannte Entities zuerst exakt (groß-/kleinschreibungsabhängig für &Auml;/&auml;) und sonst klein nachschlagen
    .replace(/&([a-zA-Z]+);/g, (full, name: string) => {
      // Exakter Treffer (unterscheidet z. B. Ä von ä)
      if (Object.prototype.hasOwnProperty.call(NAMED_HTML_ENTITIES, name)) {
        return NAMED_HTML_ENTITIES[name];
      }
      // Fallback für kleingeschriebene/abweichende Schreibweisen (z. B. &EURO;)
      const lower = name.toLowerCase();
      if (Object.prototype.hasOwnProperty.call(NAMED_HTML_ENTITIES, lower)) {
        return NAMED_HTML_ENTITIES[lower];
      }
      return full;
    });
}

/**
 * Ermittelt die kleingeschriebene Dateiendung ohne führenden Punkt.
 * @param fileName Dateiname oder Pfad.
 * @returns Dateiendung (z. B. `'vcf'`, `'xlsx'`) oder `''`.
 */
export function getFileExtension(fileName: string): string {
  const parts = fileName.toLowerCase().split('.');
  return parts.length > 1 ? parts[parts.length - 1] : '';
}

/**
 * Klassifiziert eine Datei in `structured`, `image` oder `unstructured` für die Verarbeitungspipeline.
 * @param fileName Dateiname.
 * @returns Eingabekategorie.
 */
export function classifyFile(fileName: string): SupportedInputKind {
  const ext = getFileExtension(fileName);
  // Bekannte Tabellen- und Adressbuchformate werden lokal strukturiert verarbeitet
  if (STRUCTURED_EXTENSIONS.has(ext)) return 'structured';
  // Bilddateien durchlaufen QR-Scanner und optionalen Vision-OCR-Pfad
  if (IMAGE_EXTENSIONS.has(ext)) return 'image';
  // Alle übrigen Formate (PDF, DOCX, EML, RTF, HTML, TXT) gelten als unstrukturiert
  return 'unstructured';
}

/**
 * Wandelt eine Liste von `[Spaltenname, Rohwert]`-Paaren anhand von Spalten-Aliasen in einen Kontakt um.
 * Unterstützt `email3`, getrennte Privat-/Geschäftsadressen, Hyperlink-Bereinigung, Mehrfachzellen,
 * `"Name"` -> `lastName` neben `"Vorname"` sowie neutrales `"Wohnort"` -> `homeCity` bei Privatadress-Anker.
 * @param entries Schlüssel-Wert-Paare aus Tabelle, JSON oder `Label: Value`-Textblöcken.
 * @param sourceFile Quelldateiname.
 * @param defaultCountryCode Optionale Standard-Landesvorwahl.
 * @returns Normalisierter `Contact` oder `null`, falls keine verwertbaren Felder vorliegen.
 */
function entriesToContact(
  entries: Array<[string, unknown]>,
  sourceFile: string,
  defaultCountryCode?: string,
): Contact | null {
  const mapped: Partial<Record<Exclude<MappableField, 'ignore'>, string>> = {};
  const streetParts: string[] = [];
  const homeStreetParts: string[] = [];
  const extraEmails: ContactEmail[] = [];
  const extraPhones: ContactPhone[] = [];

  // Vorab prüfen, ob ein Vornamen-Feld oder Privatadress-Anker existiert
  let hasFirstName = false;
  let hasHomeAddrAnchor = false;
  let hasExplicitHomeCity = false;
  // Vorab alle Einträge scannen, um Vornamen- und Privatadress-Ankerfelder zu erkennen
  for (const [col, rawVal] of entries) {
    const val = rawVal == null ? '' : String(rawVal).trim();
    // Leere Werte bei der Ankerprüfung überspringen
    if (!val) continue;
    const field = matchHeaderToField(col);
    // Anker-Flags setzen, um spätere kontextabhängige Upgrades ("Name", "Wohnort") zu steuern
    if (field === 'firstName') {
      hasFirstName = true;
    } else if (field === 'homeStreet' || field === 'homePostalCode') {
      hasHomeAddrAnchor = true;
    } else if (field === 'homeCity') {
      hasExplicitHomeCity = true;
    }
  }

  // Jedes Paar unter Berücksichtigung der vorab ermittelten Kontextfelder zuordnen
  for (const [col, rawVal] of entries) {
    const val = rawVal == null ? '' : String(rawVal).trim();
    // Leere Zellen überspringen
    if (!val) continue;
    const parsedHeader = parseHeaderIndex(col);
    let field = matchHeaderToField(col);
    // Als irrelevant erkannte Spalten (z. B. IBAN, Vertrag) verwerfen
    if (field === 'ignore') continue;

    // Steht "Name" neben "Vorname", handelt es sich um den Nachnamen
    if (field === 'fullName' && parsedHeader.baseHeader === 'name' && hasFirstName && !mapped.lastName) {
      field = 'lastName';
    } else if (
      field === 'city' &&
      /\bwohnort\b/.test(parsedHeader.baseHeader) &&
      hasHomeAddrAnchor &&
      !hasExplicitHomeCity
    ) {
      // Neutrales "Wohnort" nur bei vorhandener Privatstraße/-PLZ zur Privatadresse zählen
      field = 'homeCity';
      hasExplicitHomeCity = true;
    }

    // E-Mails (inkl. Hyperlinks/Mehrfachzellen) und Rufnummern bereinigt einsammeln
    if (field === 'email' || field === 'email2' || field === 'email3') {
      const extracted = extractEmailsFromCell(val);
      // Gültig erkannte Adressen übernehmen, sonst Rohwert zur Validierungswarnung behalten
      if (extracted.length > 0) {
        extraEmails.push(...extracted);
      } else {
        extraEmails.push({ address: val });
      }
    } else if (field === 'mobile' || field === 'businessPhone' || field === 'homePhone') {
      const phoneType: ContactPhone['type'] =
        field === 'mobile' ? 'mobile' : field === 'homePhone' ? 'home' : 'business';
      const extracted = extractPhonesFromCell(val, phoneType);
      // Nur geprüfte Rufnummern aufnehmen (IBANs/Daten/Verträge sind bereits herausgefiltert)
      if (extracted.length > 0) {
        extraPhones.push(...extracted);
      }
    } else if (field === 'street') {
      // Getrennte Geschäftsstraßen- und Hausnummern-Teile sammeln
      streetParts.push(val);
    } else if (field === 'homeStreet') {
      // Getrennte Privatstraßen- und Hausnummern-Teile sammeln
      homeStreetParts.push(val);
    } else if (field === 'website' || field === 'photoUrl') {
      const cleanedUrl = cleanUrlCell(val);
      // Bereinigte Access-/Web-URL beim ersten Vorkommen übernehmen
      if (cleanedUrl && !mapped[field]) {
        mapped[field] = cleanedUrl;
      }
    } else if (!mapped[field]) {
      // Alle übrigen Skalarfelder nur beim ersten Vorkommen belegen
      mapped[field] = val;
    }
  }

  // Mehrteilige Straßen- und Hausnummernfelder jeweils mit Leerzeichen verbinden
  const businessStreet = streetParts.join(' ').trim() || undefined;
  if (businessStreet) mapped.street = businessStreet;
  const homeStreet = homeStreetParts.join(' ').trim() || undefined;
  if (homeStreet) mapped.homeStreet = homeStreet;

  const hasAny =
    Object.keys(mapped).length > 0 || extraEmails.length > 0 || extraPhones.length > 0;
  // Zeilen ohne jegliche Kontaktinformation ignorieren
  if (!hasAny) return null;

  const addresses: ContactAddress[] = [];
  // Geschäftsadresse anlegen, wenn mindestens ein geschäftlicher Adressbestandteil vorliegt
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
  // Privatadresse getrennt anlegen, wenn mindestens ein privater Adressbestandteil vorliegt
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
      emails: extraEmails,
      phones: extraPhones,
      addresses,
      website: mapped.website,
      photoUrl: mapped.photoUrl,
      birthday: mapped.birthday,
      notes: mapped.notes,
      // Kategorien aus Semikolon-/Komma-getrenntem String aufspalten und bereinigen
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
 * Wandelt ein flaches Schlüssel-Wert-Zeilenobjekt anhand von Spalten-Aliasen in einen Kontakt um.
 * @param row Spaltenname -> Zellwert.
 * @param sourceFile Quelldateiname.
 * @param defaultCountryCode Optionale Standard-Landesvorwahl.
 * @returns Normalisierter `Contact` oder `null`, falls keine verwertbaren Felder vorliegen.
 */
function rowObjectToContact(
  row: Record<string, unknown>,
  sourceFile: string,
  defaultCountryCode?: string,
): Contact | null {
  return entriesToContact(Object.entries(row), sourceFile, defaultCountryCode);
}

/**
 * Parst CSV-Text direkt anhand der Kopfzeilen.
 * @param csvText Dekodierter CSV-Text.
 * @param sourceFile Quelldateiname.
 * @param defaultCountryCode Optionale Standard-Landesvorwahl.
 * @returns Liste normalisierter Kontakte.
 */
export function parseCsvText(
  csvText: string,
  sourceFile: string,
  defaultCountryCode?: string,
): Contact[] {
  const cleaned = csvText.replace(/^\uFEFF/, '').trim();
  // Leere CSV-Dateien ohne PapaParse-Aufruf beantworten
  if (!cleaned) return [];

  const result = Papa.parse<Record<string, unknown>>(cleaned, {
    header: true,
    skipEmptyLines: true,
    delimitersToGuess: [';', ',', '\t', '|'],
  });

  const contacts: Contact[] = [];
  // Jede CSV-Zeile in einen Kontakt überführen
  for (const row of result.data) {
    const c = rowObjectToContact(row, sourceFile, defaultCountryCode);
    // Nur gefüllte Kontaktzeilen übernehmen
    if (c) contacts.push(c);
  }
  return contacts;
}

/**
 * Dekodiert einen CSV-Binärpuffer inklusive Mojibake-Reparatur und parst die Kontakte.
 * @param buffer Roher Dateipuffer.
 * @param sourceFile Quelldateiname.
 * @param defaultCountryCode Optionale Standard-Landesvorwahl.
 * @returns Liste normalisierter Kontakte.
 */
export function parseCsvBuffer(
  buffer: ArrayBuffer | Uint8Array,
  sourceFile: string,
  defaultCountryCode?: string,
): Contact[] {
  const decoded = decodeTextBuffer(buffer);
  return parseCsvText(decoded.text, sourceFile, defaultCountryCode);
}

/**
 * Liest alle Tabellenblätter einer Excel-Arbeitsmappe (.xlsx/.xls/.ods) direkt aus.
 * Formatiert echte Excel-Datumszellen zeitzonensicher als `YYYY-MM-DD`.
 * @param buffer Roher Excel-Dateipuffer.
 * @param sourceFile Quelldateiname.
 * @param defaultCountryCode Optionale Standard-Landesvorwahl.
 * @returns Liste normalisierter Kontakte.
 */
export function parseExcelBuffer(
  buffer: ArrayBuffer | Uint8Array,
  sourceFile: string,
  defaultCountryCode?: string,
): Contact[] {
  const workbook = XLSX.read(buffer, { type: 'array', cellDates: true });
  const contacts: Contact[] = [];

  // Alle Arbeitsblätter durchlaufen
  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName];
    // Fehlendes Tabellenblatt sicher überspringen
    if (!sheet) continue;
    const rawRows = XLSX.utils.sheet_to_json<Record<string, unknown>>(sheet, {
      defval: '',
      raw: true,
    });
    const fmtRows = XLSX.utils.sheet_to_json<Record<string, unknown>>(sheet, {
      defval: '',
      raw: false,
    });
    // Jede Zeile mit lokalem Datumsformat zusammenführen
    for (let rIdx = 0; rIdx < rawRows.length; rIdx++) {
      const rawRow = rawRows[rIdx];
      const fmtRow = fmtRows[rIdx] ?? {};
      const mergedRow: Record<string, unknown> = {};
      // Jede Spalte der Zeile prüfen: echte Date-Objekte als YYYY-MM-DD sichern, sonst formatierten String nutzen
      for (const key of Object.keys(rawRow)) {
        const val = rawRow[key];
        // Excel-Datumszellen unverändert anhand lokaler Kalenderfelder formatieren (verhindert UTC-Versatz)
        if (val instanceof Date && !Number.isNaN(val.getTime())) {
          const yyyy = String(val.getFullYear()).padStart(4, '0');
          const mm = String(val.getMonth() + 1).padStart(2, '0');
          const dd = String(val.getDate()).padStart(2, '0');
          mergedRow[key] = `${yyyy}-${mm}-${dd}`;
        } else {
          // Formatierte Darstellung bevorzugt verwenden (erhält z. B. führende Nullen bei PLZ)
          mergedRow[key] = fmtRow[key] ?? val;
        }
      }
      const c = rowObjectToContact(mergedRow, sourceFile, defaultCountryCode);
      // Nur nicht-leere Kontaktzeilen sammeln
      if (c) contacts.push(c);
    }
  }
  return contacts;
}

/**
 * Entfernt vCard-Maskierungen (`\n`, `\,`, `\;`, `\\`).
 * @param val Maskierter vCard-Teilwert.
 * @returns Entmaskierter Text.
 */
function unescapeVCardValue(val: string): string {
  return val
    .replace(/\\n/gi, '\n')
    .replace(/\\,/g, ',')
    .replace(/\\;/g, ';')
    .replace(/\\\\/g, '\\')
    .trim();
}

/**
 * Teilt einen vCard-Property-Wert an einem Trennzeichen (`;` oder `,`) unter Beachtung
 * von Backslash-Maskierungen (`\;`, `\,`, `\\`), sodass maskierte Trennzeichen erhalten bleiben.
 * @param raw Roher Property-Wert hinter dem Doppelpunkt.
 * @param separator Trennzeichen (`;` oder `,`).
 * @returns Liste der ungetrimmten Teilwerte.
 */
function splitEscapedVCard(raw: string, separator: ';' | ','): string[] {
  const parts: string[] = [];
  let current = '';
  let escaped = false;

  // Zeichenweise iterieren, damit `\;` / `\,` nicht fälschlich gesplittet wird
  for (let i = 0; i < raw.length; i++) {
    const ch = raw[i];
    // Direkt nach Backslash folgt ein maskiertes Zeichen — Maskierung beibehalten für unescapeVCardValue
    if (escaped) {
      current += '\\' + ch;
      escaped = false;
      continue;
    }
    // Backslash leitet Escape-Sequenz für das nächste Zeichen ein
    if (ch === '\\') {
      escaped = true;
      continue;
    }
    // Unmaskiertes Trennzeichen schließt den aktuellen Teilwert ab
    if (ch === separator) {
      parts.push(current);
      current = '';
      continue;
    }
    current += ch;
  }
  // Abschließenden einzelnen Backslash am String-Ende nicht verschlucken
  if (escaped) {
    current += '\\';
  }
  parts.push(current);
  return parts;
}

/**
 * Dekodiert Quoted-Printable-Text unter Angabe des Ziel-Charsets (z. B. `utf-8`, `iso-8859-1`).
 * @param input Quoted-Printable-kodierter Text.
 * @param charset Erkannter Zeichensatz (Standard: `'utf-8'`).
 * @returns Dekodierter Unicode-String.
 */
function decodeQuotedPrintable(input: string, charset = 'utf-8'): string {
  const unfolded = input.replace(/=[ \t]*\r?\n/g, '');
  const bytes: number[] = [];
  // Bytes anhand von `=HH`-Hexsequenzen einsammeln
  for (let i = 0; i < unfolded.length; i++) {
    // Gültige `=HH`-Hexsequenz in ein Byte konvertieren und die 2 Hex-Zeichen überspringen
    if (unfolded[i] === '=' && /^[0-9A-Fa-f]{2}$/.test(unfolded.slice(i + 1, i + 3))) {
      bytes.push(parseInt(unfolded.slice(i + 1, i + 3), 16));
      i += 2;
    } else {
      // Normales ASCII-/Bytezeichen direkt übernehmen
      bytes.push(unfolded.charCodeAt(i) & 0xff);
    }
  }
  // Mit angegebenem Zeichensatz dekodieren; bei unbekanntem Charset auf UTF-8 zurückfallen
  try {
    return new TextDecoder(charset).decode(new Uint8Array(bytes));
  } catch {
    return new TextDecoder('utf-8').decode(new Uint8Array(bytes));
  }
}

/**
 * Entfaltet die Zeilen eines einzelnen vCard-Bodys: berücksichtigt sowohl RFC-6350/2426-Einrückung
 * (Folgezeile beginnt mit Leerzeichen/Tab) als auch vCard-2.1 Quoted-Printable-Soft-Linebreaks (`=`).
 * @param body Roher Text zwischen `BEGIN:VCARD` und `END:VCARD`.
 * @returns Liste logisch zusammengehöriger vCard-Zeilen.
 */
function unfoldVCardLines(body: string): string[] {
  const rawLines = body.replace(/\r\n/g, '\n').split('\n');
  const logicalLines: string[] = [];

  // Physische Zeilen unter Beachtung von RFC-Folding und QP-Fortsetzungen zusammenführen
  for (const rawLine of rawLines) {
    // Fortsetzungszeilen nur prüfen, wenn bereits eine vorangehende logische Zeile existiert
    if (logicalLines.length > 0) {
      const prev = logicalLines[logicalLines.length - 1];
      const colonIdx = prev.indexOf(':');
      const headerUpper = colonIdx >= 0 ? prev.slice(0, colonIdx).toUpperCase() : '';
      const isQpLine = headerUpper.includes('QUOTED-PRINTABLE');

      // QP-Soft-Linebreak (`=` am Zeilenende) direkt mit nächster Zeile verbinden
      if (isQpLine && /=$/.test(prev)) {
        logicalLines[logicalLines.length - 1] = prev.slice(0, -1) + rawLine;
        continue;
      }

      // Klassisches RFC-Line-Folding (führendes Leerzeichen oder Tab)
      if (/^[ \t]/.test(rawLine)) {
        logicalLines[logicalLines.length - 1] = prev + rawLine.slice(1);
        continue;
      }
    }

    const trimmed = rawLine.trim();
    // Leere Zwischenzeilen innerhalb eines vCard-Blocks ignorieren
    if (trimmed) {
      logicalLines.push(trimmed);
    }
  }

  return logicalLines;
}

/**
 * Parst vCard-Dateien (2.1, 3.0 und 4.0) inklusive Quoted-Printable-Dekodierung,
 * escape-bewusstem Splitten (`\;`, `\,`), `mailto:`/`tel:`-Bereinigung und eingebetteten Fotos.
 * @param vcardText Roher Inhalt der `.vcf`-Datei.
 * @param sourceFile Quelldateiname.
 * @param defaultCountryCode Optionale Standard-Landesvorwahl.
 * @returns Liste normalisierter Kontakte.
 */
export function parseVCardText(
  vcardText: string,
  sourceFile: string,
  defaultCountryCode?: string,
): Contact[] {
  const normalized = vcardText.replace(/\r\n/g, '\n');
  const blocks = normalized.split(/BEGIN:VCARD/i).slice(1);
  const contacts: Contact[] = [];

  // Jeden `BEGIN:VCARD ... END:VCARD`-Block einzeln parsen
  for (const block of blocks) {
    const endIdx = block.search(/END:VCARD/i);
    const body = endIdx >= 0 ? block.slice(0, endIdx) : block;
    const lines = unfoldVCardLines(body);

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
    let photoUrl: string | undefined;
    let photoBase64: string | undefined;
    const categories: string[] = [];
    const emails: ContactEmail[] = [];
    const phones: ContactPhone[] = [];
    const addresses: ContactAddress[] = [];

    // Alle Properties des vCard-Blocks auswerten
    for (const line of lines) {
      const colonIdx = line.indexOf(':');
      // Ungültige vCard-Zeilen ohne Doppelpunkt-Trenner überspringen
      if (colonIdx === -1) continue;
      const keyPart = line.slice(0, colonIdx).toUpperCase();
      const rawValue = line.slice(colonIdx + 1);
      const [propRaw, ...paramParts] = keyPart.split(';');
      // Gruppierungspräfix wie "item1.EMAIL" entfernen
      const prop = propRaw.includes('.') ? propRaw.split('.').pop()! : propRaw;
      const params = paramParts.join(';');
      const isQp = params.includes('QUOTED-PRINTABLE');
      const charsetMatch = params.match(/CHARSET=([^;]+)/i);
      const charset = (charsetMatch?.[1] || 'utf-8').toLowerCase();

      // Hilfsfunktion zur kombinierten Quoted-Printable- und Escape-Dekodierung eines Feldsegments
      const decodePart = (segment: string): string => {
        const qpDecoded = isQp ? decodeQuotedPrintable(segment, charset) : segment;
        return unescapeVCardValue(qpDecoded);
      };

      // Erkanntes vCard-Property in die passenden Kontaktfelder überführen
      switch (prop) {
        case 'N': {
          // Strukturiertes Namensfeld `Nachname;Vorname;Zweitname;Titel` escape-sicher zerlegen
          const [ln, fn, mn, prefix] = splitEscapedVCard(rawValue, ';').map(decodePart);
          if (ln) lastName = ln;
          if (fn) firstName = fn;
          if (mn) middleName = mn;
          if (prefix) title = prefix;
          break;
        }
        case 'FN':
          fullName = decodePart(rawValue);
          break;
        case 'ORG': {
          // Organisationsfeld `Firma;Abteilung` zerlegen
          const [org, dept] = splitEscapedVCard(rawValue, ';').map(decodePart);
          if (org) company = org;
          if (dept) department = dept;
          break;
        }
        case 'TITLE':
          jobTitle = decodePart(rawValue);
          break;
        case 'EMAIL': {
          // Optionales mailto:-Schema entfernen und Adresse übernehmen
          const cleanMail = decodePart(rawValue).replace(/^mailto:/i, '').trim();
          if (cleanMail) emails.push({ address: cleanMail });
          break;
        }
        case 'TEL': {
          // Telefontyp anhand der vCard-Parameter bestimmen und optionales tel:-Präfix abschneiden
          const isMobile = params.includes('CELL') || params.includes('MOBILE');
          const isHome = params.includes('HOME');
          const isWork = params.includes('WORK');
          const cleanTel = decodePart(rawValue).replace(/^tel:/i, '').trim();
          if (cleanTel) {
            phones.push({
              number: cleanTel,
              type: isMobile ? 'mobile' : isHome ? 'home' : isWork ? 'business' : 'other',
            });
          }
          break;
        }
        case 'ADR': {
          // ADR-Struktur `;;Straße;Stadt;Bundesland;PLZ;Land` escape-bewusst zerlegen
          const [, , street, city, state, postalCode, country] = splitEscapedVCard(
            rawValue,
            ';',
          ).map(decodePart);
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
          website = decodePart(rawValue);
          break;
        case 'BDAY':
          birthday = decodePart(rawValue);
          break;
        case 'NOTE':
          notes = decodePart(rawValue);
          break;
        case 'CATEGORIES':
          // Komma-getrennte Kategorieliste dekodieren und leere Einträge ausfiltern
          categories.push(
            ...splitEscapedVCard(rawValue, ',').map(decodePart).filter(Boolean),
          );
          break;
        case 'PHOTO': {
          const val = rawValue.trim();
          // Unterscheiden zwischen externer Bild-URI, vollständiger Data-URI und rohem Base64-Block
          if (/^https?:\/\//i.test(val) || params.includes('VALUE=URI')) {
            photoUrl = val;
          } else if (val.startsWith('data:image/')) {
            photoBase64 = val;
          } else if (params.includes('ENCODING=B') || params.includes('BASE64')) {
            const typeMatch = params.match(/TYPE=([A-Z0-9]+)/);
            const mimeSub = (typeMatch?.[1] || 'jpeg').toLowerCase();
            photoBase64 = `data:image/${mimeSub};base64,${val.replace(/\s+/g, '')}`;
          }
          break;
        }
      }
    }

    // Kontakt nur erzeugen, wenn mindestens Name, Firma, E-Mail oder Telefon vorhanden ist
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
            photoUrl,
            photoBase64,
            birthday,
            notes,
            categories,
          },
          sourceFile,
          defaultCountryCode,
        ),
      );
    }
  }

  return contacts;
}

/**
 * Parst QR-Code Payloads im MECARD-Format (z. B. "MECARD:N:Mustermann,Max;TEL:+49170123;EMAIL:max@test.de;;").
 * @param raw Roher QR-Text.
 * @param sourceFile Quelldateiname.
 * @param defaultCountryCode Optionale Standard-Landesvorwahl.
 * @returns Liste normalisierter Kontakte.
 */
export function parseMeCardText(
  raw: string,
  sourceFile: string,
  defaultCountryCode?: string,
): Contact[] {
  const trimmed = raw.trim();
  // Nur Eingaben mit MECARD:-Präfix parsen
  if (!/^MECARD:/i.test(trimmed)) return [];
  const body = trimmed.replace(/^MECARD:/i, '');
  const parts = body.split(/(?<!\\);/).filter(Boolean);

  let firstName = '';
  let lastName = '';
  let company: string | undefined;
  let website: string | undefined;
  let birthday: string | undefined;
  let notes: string | undefined;
  const emails: ContactEmail[] = [];
  const phones: ContactPhone[] = [];
  const addresses: ContactAddress[] = [];

  // Alle Semikolon-getrennten MECARD-Schlüssel-Wert-Paare auslesen
  for (const part of parts) {
    const colonIdx = part.indexOf(':');
    // Unvollständige Segmente ohne Doppelpunkt ignorieren
    if (colonIdx === -1) continue;
    const key = part.slice(0, colonIdx).toUpperCase();
    const val = part.slice(colonIdx + 1).replace(/\\([;:,\\])/g, '$1').trim();
    // Leere Feldwerte überspringen
    if (!val) continue;

    // MECARD-Schlüssel auf die internen Kontaktfelder verteilen
    switch (key) {
      case 'N': {
        const split = splitFullName(val);
        firstName = split.firstName;
        lastName = split.lastName;
        break;
      }
      case 'TEL':
        phones.push({ number: val, type: 'mobile' });
        break;
      case 'EMAIL':
        emails.push({ address: val });
        break;
      case 'ORG':
        company = val;
        break;
      case 'URL':
        website = val;
        break;
      case 'BDAY':
        birthday = val;
        break;
      case 'NOTE':
        notes = val;
        break;
      case 'ADR': {
        const [, , street, city, state, postalCode, country] = val.split(',');
        addresses.push({
          type: 'business',
          street: street?.trim(),
          city: city?.trim(),
          state: state?.trim(),
          postalCode: postalCode?.trim(),
          country: country?.trim(),
        });
        break;
      }
    }
  }

  // Leere MECARD-Blöcke ohne verwertbare Daten verwerfen
  if (!firstName && !lastName && !company && emails.length === 0 && phones.length === 0) {
    return [];
  }

  return [
    normalizeContact(
      {
        firstName,
        lastName,
        company,
        emails,
        phones,
        addresses,
        website,
        birthday,
        notes,
      },
      sourceFile,
      defaultCountryCode,
    ),
  ];
}

/**
 * Parst Thunderbird LDIF-Adressbücher (.ldif) nach RFC 2849.
 * Prüft das Base64-Präfix (`::`) direkt nach dem ersten Doppelpunkt vor dem Trimmen,
 * damit normale Werte mit führendem Doppelpunkt nach Leerzeichen nicht falsch dekodiert werden.
 * @param ldifText Roher Inhalt der `.ldif`-Datei.
 * @param sourceFile Quelldateiname.
 * @param defaultCountryCode Optionale Standard-Landesvorwahl.
 * @returns Liste normalisierter Kontakte.
 */
export function parseLdifText(
  ldifText: string,
  sourceFile: string,
  defaultCountryCode?: string,
): Contact[] {
  const unfolded = ldifText.replace(/\r\n/g, '\n').replace(/\n /g, '');
  // Einzelne LDIF-Einträge an Leerzeilen auftrennen und Leereinträge verwerfen
  const records = unfolded.split(/\n{2,}/).map((r) => r.trim()).filter(Boolean);
  const contacts: Contact[] = [];

  // Jeden durch Leerzeilen getrennten LDIF-Datensatz auswerten
  for (const record of records) {
    const lines = record.split('\n');
    const attrs = new Map<string, string[]>();

    // Attribute innerhalb des LDIF-Eintrags sammeln
    for (const line of lines) {
      // LDIF-Kommentarzeilen überspringen
      if (line.startsWith('#')) continue;
      const idx = line.indexOf(':');
      // Zeilen ohne Attributtrenner ignorieren
      if (idx === -1) continue;
      const key = line.slice(0, idx).trim().toLowerCase();
      const rawAfterColon = line.slice(idx + 1);
      let val: string;
      // Doppelter Doppelpunkt unmittelbar nach dem Attributnamen (`attr:: <base64>`) zeigt Base64 an
      if (rawAfterColon.startsWith(':')) {
        const b64 = rawAfterColon.slice(1).trim();
        // Base64-Payload als UTF-8 dekodieren; bei ungültigem Base64 Rohwert als Fallback behalten
        try {
          const bin = atob(b64);
          const bytes = Uint8Array.from(bin, (ch) => ch.charCodeAt(0));
          val = new TextDecoder('utf-8').decode(bytes).trim();
        } catch {
          val = b64;
        }
      } else {
        val = rawAfterColon.trim();
      }
      const list = attrs.get(key) ?? [];
      list.push(val);
      attrs.set(key, list);
    }

    const first = (k: string) => attrs.get(k)?.[0];
    const firstName = first('givenname') || '';
    const lastName = first('sn') || '';
    const fullName = first('cn') || first('displayname') || '';
    const company = first('o') || first('company');
    const department = first('ou') || first('department');
    const jobTitle = first('title');

    // Primäre und sekundäre Thunderbird-E-Mails zusammenfassen
    const emails: ContactEmail[] = [
      ...(attrs.get('mail') ?? []),
      ...(attrs.get('mozillasecondemail') ?? []),
    ].map((address) => ({ address }));

    // Mobil-, Geschäfts- und Privatnummern ihren jeweiligen LDIF-Attributen zuordnen
    const phones: ContactPhone[] = [
      ...(attrs.get('mobile') ?? []).map((number) => ({ number, type: 'mobile' as const })),
      ...(attrs.get('telephonenumber') ?? []).map((number) => ({
        number,
        type: 'business' as const,
      })),
      ...(attrs.get('homephone') ?? []).map((number) => ({ number, type: 'home' as const })),
    ];

    const street = first('street') || first('postaladdress');
    const postalCode = first('postalcode');
    const city = first('l');
    const state = first('st');
    const country = first('c') || first('countryname');
    const addresses: ContactAddress[] = [];
    // Geschäftsadresse anlegen, sobald mindestens ein Adressfeld im LDIF-Eintrag stand
    if (street || postalCode || city || state || country) {
      addresses.push({ type: 'business', street, postalCode, city, state, country });
    }

    const website = first('mozillaworkurl') || first('labeleduri') || first('url');
    const notes = first('description');

    // Kontakt nur erzeugen, wenn mindestens Name, Firma oder ein Kommunikationskanal vorliegt
    if (firstName || lastName || fullName || company || emails.length || phones.length) {
      contacts.push(
        normalizeContact(
          {
            firstName,
            lastName,
            fullName,
            company,
            department,
            jobTitle,
            emails,
            phones,
            addresses,
            website,
            notes,
          },
          sourceFile,
          defaultCountryCode,
        ),
      );
    }
  }

  return contacts;
}

/**
 * Parst JSON-Dateien (Arrays von Kontakten, `{ contacts: [...] }` oder flache Datensätze).
 * @param jsonText JSON-Textinhalt.
 * @param sourceFile Quelldateiname.
 * @param defaultCountryCode Optionale Standard-Landesvorwahl.
 * @returns Liste normalisierter Kontakte.
 */
export function parseJsonText(
  jsonText: string,
  sourceFile: string,
  defaultCountryCode?: string,
): Contact[] {
  const parsed = JSON.parse(jsonText);
  // Sowohl Top-Level-Arrays als auch `{ contacts: [...] }` oder Einzelobjekte unterstützen
  const list = Array.isArray(parsed)
    ? parsed
    : Array.isArray(parsed?.contacts)
      ? parsed.contacts
      : [parsed];

  const contacts: Contact[] = [];
  // Alle JSON-Einträge wahlweise direkt normalisieren oder über Header-Aliase zuordnen
  for (const item of list) {
    // Primitive Werte oder null-Einträge im JSON-Array überspringen
    if (!item || typeof item !== 'object') continue;
    // Bereits unserem internen Schema ähnliche Objekte direkt über normalizeContact verarbeiten
    if ('emails' in item || 'phones' in item || 'firstName' in item || 'lastName' in item) {
      contacts.push(normalizeContact(item as Partial<Contact>, sourceFile, defaultCountryCode));
    } else {
      // Beliebige flache Export-Objekte über die Spalten-Alias-Logik zuordnen
      const c = rowObjectToContact(item as Record<string, unknown>, sourceFile, defaultCountryCode);
      // Nur verwertbare Treffer übernehmen
      if (c) contacts.push(c);
    }
  }
  return contacts;
}

/**
 * Entfernt HTML-Tags in sicherer Reihenfolge (Tag-Stripping VOR Entity-Dekodierung),
 * damit maskierte Zeichen wie `&lt;Max&gt;` erhalten bleiben und nicht als Tag gelöscht werden.
 * @param html Rohes HTML-Dokument oder HTML-Fragment.
 * @returns Lesbarer Klartext.
 */
export function stripHtmlToText(html: string): string {
  const stripped = html
    .replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(?:p|div|li|tr|h[1-6])>/gi, '\n')
    .replace(/<[^>]+>/g, ' ');

  return decodeHtmlEntities(stripped)
    .replace(/[ \t]+/g, ' ')
    .replace(/[ \t]+\n/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

/**
 * Prüft anhand der Backslash-Parität, ob das Zeichen an Position `pos` durch eine
 * ungerade Anzahl unmittelbar vorangehender Backslashes maskiert ist.
 * Beispiel: `\}` ist maskiert (1 Backslash -> ungerade), `\\}` ist NICHT maskiert (2 -> gerade).
 * @param text Gesamter Text.
 * @param pos Index des zu prüfenden Zeichens.
 * @returns `true`, wenn das Zeichen maskiert ist.
 */
function isRtfCharEscaped(text: string, pos: number): boolean {
  let backslashes = 0;
  // Rückwärts aufeinanderfolgende Backslashes zählen
  for (let i = pos - 1; i >= 0 && text[i] === '\\'; i--) {
    backslashes++;
  }
  return backslashes % 2 === 1;
}

/**
 * Entfernt komplette RTF-Metadaten- oder Destinationsgruppen (`{\fonttbl...}`, `{\*\...}`)
 * unter korrekter Berücksichtigung der Backslash-Parität.
 * @param rtf Roher RTF-Text.
 * @param keyword Schlüsselwort der zu entfernenden RTF-Gruppe.
 * @returns Bereinigter RTF-Text ohne die angegebene Gruppe.
 */
function stripRtfGroup(rtf: string, keyword: string): string {
  let result = rtf;
  const marker = `{\\${keyword}`;
  let idx = result.indexOf(marker);
  // Alle Vorkommen der Zielgruppe mit Klammer-Tiefenzähler herausschneiden
  while (idx !== -1) {
    let depth = 0;
    let end = idx;
    // Geschachtelte RTF-Klammern ab dem Gruppenstart zählen, bis Tiefe 0 erreicht ist
    for (; end < result.length; end++) {
      // Unmaskierte öffnende Klammer erhöht die Verschachtelungstiefe
      if (result[end] === '{' && !isRtfCharEscaped(result, end)) {
        depth++;
      } else if (result[end] === '}' && !isRtfCharEscaped(result, end)) {
        // Unmaskierte schließende Klammer beendet die aktuelle Ebene bzw. die gesamte Gruppe
        depth--;
        if (depth <= 0) {
          end++;
          break;
        }
      }
    }
    result = result.slice(0, idx) + ' ' + result.slice(end);
    idx = result.indexOf(marker);
  }
  return result;
}

/**
 * Konvertiert RTF-Dokumente (.rtf) inkl. Windows-1252-Hex-Umlauten (\'fc -> ü),
 * Unicode-Sequenzen (\uN?) und maskierten geschweiften Klammern (\{ / \}) in Klartext.
 * @param rtf Roher RTF-String (Latin-1/ASCII).
 * @returns Bereinigter Klartext.
 */
export function stripRtfToText(rtf: string): string {
  let text = rtf;
  // Kopf-, Schriftart-, Farb- und binäre Objektgruppen vorab entfernen
  for (const kw of ['fonttbl', 'colortbl', 'stylesheet', 'info', 'pict', 'object', '*']) {
    text = stripRtfGroup(text, kw);
  }

  // Maskierte Literale (\\, \{, \}) durch Platzhalter schützen, bevor Strukturklammern gelöscht werden
  const ESC_BS = '\uE000';
  const ESC_LB = '\uE001';
  const ESC_RB = '\uE002';
  text = text
    .replace(/\\\\/g, ESC_BS)
    .replace(/\\\{/g, ESC_LB)
    .replace(/\\\}/g, ESC_RB)
    .replace(/\\~/g, ' ')
    .replace(/\\_/g, '-')
    .replace(/\\-/g, '')
    .replace(/\\par\b/g, '\n')
    .replace(/\\line\b/g, '\n')
    .replace(/\\tab\b/g, '\t');

  // Unicode-Sequenzen \uN? auflösen (negative 16-Bit-Werte auf unsigned Codepoint umrechnen)
  text = text.replace(/\\u(-?\d+)\??/g, (_m, codeStr: string) => {
    let code = Number(codeStr);
    // RTF kodiert Codepoints > 32767 als vorzeichenbehaftete 16-Bit-Ganzzahl
    if (code < 0) code += 65536;
    return String.fromCharCode(code);
  });

  // Zusammenhängende \'hh Hex-Sequenzen über Windows-1252 dekodieren
  text = text.replace(/(?:\\'[0-9a-fA-F]{2})+/g, (seq) => {
    const matches = seq.match(/[0-9a-fA-F]{2}/g) ?? [];
    // Einzelne Hex-Bytes parsen und in einen zusammenhängenden Windows-1252-Buffer überführen
    const bytes = new Uint8Array(matches.map((h) => parseInt(h, 16)));
    return new TextDecoder('windows-1252').decode(bytes);
  });

  // Übrige RTF-Steuerwörter und ungeschützte Strukturklammern entfernen, danach Literale wiederherstellen
  text = text
    .replace(/\\[a-zA-Z]+-?\d* ?/g, '')
    .replace(/[{}]/g, '')
    .split(ESC_BS)
    .join('\\')
    .split(ESC_LB)
    .join('{')
    .split(ESC_RB)
    .join('}')
    .replace(/[ \t]+\n/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();

  return text;
}

/**
 * Extrahiert Kontakte aus strukturierten XML-Dateien (inkl. mehrerer gleichnamiger
 * Unter-Tags wie `<email>` / `<phone>` und verschachtelter Container) oder fällt auf Texterkennung zurück.
 * @param xmlText Roher XML-Text.
 * @param sourceFile Quelldateiname.
 * @param defaultCountryCode Optionale Standard-Landesvorwahl.
 * @returns Liste normalisierter Kontakte.
 */
export function parseXmlContacts(
  xmlText: string,
  sourceFile: string,
  defaultCountryCode?: string,
): Contact[] {
  const tagPattern =
    /<(contact|kontakt|person|row|entry|item|record|kunde|address)\b[^>]*>([\s\S]*?)<\/\1>/gi;
  const contacts: Contact[] = [];

  // Jeden erkannten Kontakt-Container in XML durchlaufen
  for (const match of xmlText.matchAll(tagPattern)) {
    const inner = match[2];
    const mapped: Partial<Record<Exclude<MappableField, 'ignore'>, string>> = {};
    const extraEmails: ContactEmail[] = [];
    const extraPhones: ContactPhone[] = [];

    // Auch verschachtelte Blatt-Tags (<emails><email>...</email></emails>) alle einzeln erfassen
    const fieldPattern =
      /<([a-zA-Z0-9_:-]+)\b[^>]*>([^<]*(?:<!\[CDATA\[[\s\S]*?\]\]>[^<]*)*)<\/\1>/g;
    // Alle Blatt-Tags innerhalb eines Kontakt-Elements mit matchHeaderToField zuordnen
    for (const f of inner.matchAll(fieldPattern)) {
      const key = f[1].includes(':') ? f[1].split(':').pop()! : f[1];
      const val = decodeHtmlEntities(f[2]).trim();
      // Leere XML-Elemente überspringen
      if (!val) continue;

      const field = matchHeaderToField(key);
      // Nicht-relevante XML-Tags verwerfen
      if (field === 'ignore') continue;
      // Mehrere E-Mail-, Telefon- und Skalarfelder passend einsammeln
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
    // XML-Container ohne erkannte Kontaktdaten ignorieren
    if (!hasAny) continue;

    const addresses: ContactAddress[] = [];
    // Geschäftsadresse erzeugen, sobald mindestens ein Adressteil im XML stand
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
          emails: extraEmails,
          phones: extraPhones,
          addresses,
          website: mapped.website,
          photoUrl: mapped.photoUrl,
          birthday: mapped.birthday,
          notes: mapped.notes,
          // Kategorien aus Semikolon-/Kommaliste extrahieren und bereinigen
          categories: mapped.categories
            ? mapped.categories
                .split(/[;,]/)
                .map((cat) => cat.trim())
                .filter(Boolean)
            : [],
        },
        sourceFile,
        defaultCountryCode,
      ),
    );
  }

  // Wenn strukturierte XML-Kontakt-Tags gefunden wurden, diese direkt zurückgeben
  if (contacts.length > 0) {
    return contacts;
  }

  // Fallback für freie XML-Strukturen: erst Tags strippen, danach Entities dekodieren
  const plain = xmlText
    .replace(/<\/[^>]+>/g, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/\n{3,}/g, '\n\n');
  return parseUnstructuredTextHeuristic(decodeHtmlEntities(plain), sourceFile, defaultCountryCode);
}

/**
 * Dekodiert RFC-2047-Header-Tokens (`=?UTF-8?Q?...?=` oder `=?UTF-8?B?...?=`).
 * @param raw Roher E-Mail-Header-Wert.
 * @returns Dekodierter Unicode-Text.
 */
function decodeRfc2047(raw: string): string {
  return raw.replace(
    /=\?([^?]+)\?([QB])\?([^?]*)\?=/gi,
    (_m, charset: string, enc: string, data: string) => {
      // Base64- oder Q-kodierte Header-Blöcke geschützt gegen ungültige Zeichensätze dekodieren
      try {
        // 'B' steht gemäß RFC 2047 für Base64-Kodierung
        if (enc.toUpperCase() === 'B') {
          const bin = atob(data);
          const bytes = Uint8Array.from(bin, (ch) => ch.charCodeAt(0));
          return new TextDecoder(charset).decode(bytes);
        }
        // 'Q'-Kodierung ersetzt '_' durch Leerzeichen und '=HH' durch Rohbytes
        const qp = data
          .replace(/_/g, ' ')
          .replace(/=([0-9A-F]{2})/gi, (_h, hex: string) =>
            String.fromCharCode(parseInt(hex, 16)),
          );
        const bytes = Uint8Array.from(qp, (ch) => ch.charCodeAt(0));
        return new TextDecoder(charset).decode(bytes);
      } catch {
        // Bei unbekanntem Charset im Header unveränderten Token-Inhalt belassen
        return data;
      }
    },
  );
}

/**
 * Dekodiert einen MIME-Body-Abschnitt anhand seiner `Content-Transfer-Encoding` und `charset`-Angabe.
 * Vermeidet heuristische QP-Dekodierung auf normalen URLs (wie `?ref=AB`).
 * @param rawBody Roher Abschnittsinhalt.
 * @param cte Deklariertes `Content-Transfer-Encoding`.
 * @param charset Erkannter Zeichensatz.
 * @returns Dekodierter Text.
 */
function decodeMimePartBody(rawBody: string, cte: string, charset: string): string {
  const cleanCte = cte.toLowerCase();
  // Explizite Quoted-Printable-Teile dekodieren
  if (cleanCte.includes('quoted-printable')) {
    return decodeQuotedPrintable(rawBody, charset);
  }
  // Explizite Base64-Teile mit Zeichensatz-Dekodierung entpacken
  if (cleanCte.includes('base64')) {
    try {
      const bin = atob(rawBody.replace(/\s+/g, ''));
      const bytes = Uint8Array.from(bin, (ch) => ch.charCodeAt(0));
      return new TextDecoder(charset).decode(bytes);
    } catch {
      // Fehlerhaftes Base64 unverändert weiterreichen
      return rawBody;
    }
  }
  // Ohne explizites CTE nur bei eindeutigem Soft-Linebreak (`=\n`) oder `=3D` dekodieren, niemals bei URLs wie `?ref=AB`
  if (/=[ \t]*\n/.test(rawBody) && /=3D|=[C-F][0-9A-F]=[8-B][0-9A-F]/i.test(rawBody)) {
    return decodeQuotedPrintable(rawBody, charset);
  }
  return rawBody;
}

/**
 * Zerlegt einen MIME-Part (inklusive verschachteltem `multipart/*`) rekursiv in Klartext-
 * und HTML-Textsegmente unter Beachtung der jeweiligen Sub-Header.
 * @param rawHeaders Entfaltete Header des aktuellen Parts.
 * @param rawBody Roher Body des aktuellen Parts.
 * @returns Gesammelte Text- und HTML-Extrakte.
 */
function extractEmlPartTexts(
  rawHeaders: string,
  rawBody: string,
): { plainParts: string[]; htmlParts: string[]; vcardParts: string[] } {
  const unfolded = rawHeaders.replace(/\n[ \t]+/g, ' ');
  const contentType = unfolded.match(/^Content-Type:\s*(.+)$/im)?.[1] || 'text/plain';
  const transferEnc = unfolded.match(/^Content-Transfer-Encoding:\s*(.+)$/im)?.[1] || '';
  const disposition = unfolded.match(/^Content-Disposition:\s*(.+)$/im)?.[1] || '';

  // Reine binäre Dateianhänge (z. B. angehängte PDFs/Bilder) ignorieren, Text-/HTML-/vCard-Parts jedoch zulassen
  if (
    /^attachment\b/i.test(disposition.trim()) &&
    !/text\/(?:plain|html|(?:x-)?vcard)/i.test(contentType)
  ) {
    return { plainParts: [], htmlParts: [], vcardParts: [] };
  }

  const boundaryMatch = contentType.match(/boundary=(?:"([^"]+)"|([^;\s]+))/i);
  // Multipart-Container rekursiv anhand der Boundary-Markierung zerlegen
  if (/multipart\//i.test(contentType) && boundaryMatch) {
    const boundary = boundaryMatch[1] || boundaryMatch[2];
    const escapedBoundary = boundary.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const segments = rawBody.split(new RegExp(`--${escapedBoundary}(?:--)?[ \\t]*(?:\\n|$)`));
    const plainParts: string[] = [];
    const htmlParts: string[] = [];
    const vcardParts: string[] = [];

    // Präambel (Index 0) überspringen und alle echten Sub-Parts auswerten
    for (let i = 1; i < segments.length; i++) {
      const seg = segments[i];
      // Leere Boundary-Abschnitte (z. B. nach Abschluss-Boundary `--`) überspringen
      if (!seg.trim()) continue;
      const splitAt = seg.indexOf('\n\n');
      // Segmente ohne Header/Body-Trennung überspringen
      if (splitAt === -1) continue;
      const subHeaders = seg.slice(0, splitAt);
      const subBody = seg.slice(splitAt + 2);
      const sub = extractEmlPartTexts(subHeaders, subBody);
      plainParts.push(...sub.plainParts);
      htmlParts.push(...sub.htmlParts);
      vcardParts.push(...sub.vcardParts);
    }

    return { plainParts, htmlParts, vcardParts };
  }

  const charset =
    contentType.match(/charset=(?:"([^"]+)"|([^;\s]+))/i)?.[1] ||
    contentType.match(/charset=(?:"([^"]+)"|([^;\s]+))/i)?.[2] ||
    'utf-8';
  const decoded = decodeMimePartBody(rawBody, transferEnc, charset);

  // Eingebettete oder angehängte vCards gesondert sammeln, damit parseVCardText sie exakt verarbeitet
  if (/text\/(?:x-)?vcard/i.test(contentType) || /BEGIN:VCARD/i.test(decoded)) {
    return { plainParts: [], htmlParts: [], vcardParts: [decoded] };
  }
  // HTML-Parts von Tags befreien und für den optionalen HTML-Fallback bereithalten
  if (/text\/html/i.test(contentType) || (!/text\/plain/i.test(contentType) && /<html|<div|<p>/i.test(decoded))) {
    return { plainParts: [], htmlParts: [stripHtmlToText(decoded)], vcardParts: [] };
  }
  // Klartext-Parts direkt für die Signatur- und Kontakterkennung vormerken
  if (/text\/plain/i.test(contentType) || !contentType.includes('/')) {
    return { plainParts: [decoded], htmlParts: [], vcardParts: [] };
  }
  return { plainParts: [], htmlParts: [], vcardParts: [] };
}

/**
 * Parst E-Mail-Dateien (.eml / RFC 822): zerlegt MIME-Multipart-Grenzen samt Sub-Headern,
 * dekodiert Quoted-Printable/Base64/RFC-2047 und liest Signaturen, vCard-Parts sowie den From-Header aus.
 * @param emlText Roher `.eml`-Text.
 * @param sourceFile Quelldateiname.
 * @param defaultCountryCode Optionale Standard-Landesvorwahl.
 * @returns Liste normalisierter Kontakte.
 */
export function parseEmlText(
  emlText: string,
  sourceFile: string,
  defaultCountryCode?: string,
): Contact[] {
  const normalized = emlText.replace(/\r\n/g, '\n');
  const splitIdx = normalized.indexOf('\n\n');
  const rawHeaders = splitIdx >= 0 ? normalized.slice(0, splitIdx) : normalized;
  const rawBody = splitIdx >= 0 ? normalized.slice(splitIdx + 2) : '';

  const unfoldedHeaders = rawHeaders.replace(/\n[ \t]+/g, ' ');
  const fromMatch = unfoldedHeaders.match(/^From:\s*(.+)$/im);

  const { plainParts, htmlParts, vcardParts } = extractEmlPartTexts(rawHeaders, rawBody);
  const vcardContacts: Contact[] = [];
  // Gefundene vCard-Anhangsteile strukturiert parsen
  for (const vp of vcardParts) {
    vcardContacts.push(...parseVCardText(vp, sourceFile, defaultCountryCode));
  }

  // Klartext bevorzugen und HTML nur als Fallback nutzen, wenn kein text/plain vorliegt
  const combinedBody =
    plainParts.length > 0 ? plainParts.join('\n\n') : htmlParts.join('\n\n');

  const fromContacts: Contact[] = [];
  // Absender aus dem `From:`-Header als Fallback-Kontakt extrahieren (RFC-2047 dekodiert)
  if (fromMatch?.[1]) {
    const fromDecoded = decodeRfc2047(fromMatch[1]);
    const angle = fromDecoded.match(/^(?:"?([^"<]+)"?\s*)?<([^>\s]+@[^>\s]+)>/);
    const bare = fromDecoded.match(/([^\s<>]+@[^\s<>]+)/);
    const email = angle?.[2] || bare?.[1];
    const name = angle?.[1]?.trim();
    // Nur bei gültiger E-Mail-Adresse im From-Header einen Fallback-Kontakt anlegen
    if (email) {
      fromContacts.push(
        normalizeContact(
          {
            fullName: name,
            emails: [{ address: email }],
          },
          sourceFile,
          defaultCountryCode,
        ),
      );
    }
  }

  const bodyContacts = parseUnstructuredTextHeuristic(combinedBody, sourceFile, defaultCountryCode);
  const merged = [...vcardContacts, ...bodyContacts];
  // Gefundene vCard-/Signatur-Kontakte haben Vorrang vor dem reinen Absender-Fallback
  if (merged.length > 0) {
    return merged;
  }

  return fromContacts;
}

/**
 * Prüft, ob eine Textzeile als Personenname ungeeignet ist (z. B. Grußformeln, E-Mail, Telefon oder URL).
 * @param line Einzelne getrimmte Textzeile.
 * @returns `true`, falls die Zeile als Name infrage kommt.
 */
function isPlausibleNameLine(line: string): boolean {
  const trimmed = line.trim();
  // Leere oder unplausibel lange Zeilen ausschließen
  if (!trimmed || trimmed.length > 60) return false;
  // Grußformeln wie "Viele Grüße" niemals als Namen interpretieren
  if (GREETING_LINE_REGEX.test(trimmed)) return false;
  // Sätze mit abschließendem Komma, Doppelpunkt oder Ausrufezeichen ausschließen
  if (/[,:!]$/.test(trimmed)) return false;
  // Zeilen mit E-Mail-Adressen nicht als reine Namenszeile wählen
  if (trimmed.includes('@')) return false;
  // Zeilen mit Feldbezeichnern (Tel, Fax, Web, IBAN) ausschließen
  if (/(?:tel|fax|mobil|mobile|phone|http|www\.|iban|bic)/i.test(trimmed)) return false;
  // Reine Ziffern-/Telefonnummern-Zeilen ausschließen
  if (/^\+?\d[\d \t()/.-]{5,}$/.test(trimmed)) return false;
  return true;
}

/**
 * Extrahiert einen einzelnen Kontakt aus einem zusammenhängenden Textblock (z. B. E-Mail-Signatur).
 * Begrenzt Telefon- und PLZ/Stadt-Muster streng auf horizontale Leerzeichen, damit keine
 * Zeilenumbrüche versehentlich verschluckt werden, und schließt IBANs sowie Daten aus.
 * @param block Zusammenhängender Textblock.
 * @param sourceFile Quelldateiname.
 * @param defaultCountryCode Optionale Standard-Landesvorwahl.
 * @returns Normalisierter `Contact` oder `null`, falls keine E-Mail/Rufnummer erkannt wurde.
 */
function parseSingleBlockToContact(
  block: string,
  sourceFile: string,
  defaultCountryCode?: string,
): Contact | null {
  const emailMatches = block.match(/[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/g) ?? [];
  // Nur horizontale Trennzeichen `[ \t()/.-]` erlauben, damit Telefonnummern niemals über \n matchen
  const rawPhoneCandidates = block.match(/(?:\+|00)?\d[\d \t()/.-]{6,}\d/g) ?? [];
  // Gefundene Nummern-Kandidaten von IBANs, Datumsangaben, Beträgen und zu kurzen/langen Ziffern bereinigen
  const phoneMatches = rawPhoneCandidates.filter((m) => {
    const clean = m.trim();
    if (isIbanValue(clean) || isDateLikeValue(clean) || isCurrencyOrNumericCodeValue(clean)) {
      return false;
    }
    const digits = clean.replace(/\D/g, '');
    return digits.length >= 7 && digits.length <= 15;
  });
  const urlMatch = block.match(/(?:https?:\/\/|www\.)[^\s,;<>]+/i)?.[0];

  // Ohne mindestens eine E-Mail-Adresse oder Telefonnummer keinen Kontakt erzeugen
  if (emailMatches.length === 0 && phoneMatches.length === 0) {
    return null;
  }

  // Block in getrimmte nicht-leere Einzelzeilen zerlegen
  const lines = block
    .split('\n')
    .map((l) => l.trim())
    .filter(Boolean);

  // Strukturierte "Label: Wert"-Blöcke (z. B. aus PDF/Word/E-Mail) vor der freien Heuristik auswerten
  const kvPairs: Array<[string, unknown]> = [];
  const unmatchedLines: string[] = [];
  let matchedKvCount = 0;
  let hasKvName = false;
  let hasKvCompany = false;
  // Jede Zeile darauf prüfen, ob sie einem bekannten "Label: Wert"-Muster entspricht
  for (const line of lines) {
    const kvMatch = line.match(
      /^([A-Za-zÄÖÜäöüß][A-Za-zÄÖÜäöüß0-9 .()/&-]{1,35})\s*:\s*(.+)$/,
    );
    // Zeilen ohne "Label: Wert"-Struktur für spätere Name-/Firmen-Rettung sammeln
    if (!kvMatch) {
      unmatchedLines.push(line);
      continue;
    }
    const rawLabel = kvMatch[1].trim();
    const rawVal = kvMatch[2].trim();
    // Echte URL-Schemata wie "https:" oder "mailto:" überspringen; "Tel:" bleibt ein gültiges Feldlabel
    if (/^(?:https?|ftp|mailto)$/i.test(rawLabel) || !rawVal) {
      unmatchedLines.push(line);
      continue;
    }
    const matchedField = matchHeaderToField(rawLabel);
    // Nur bekannte Kontakt-Labels als strukturierte Paare übernehmen, sonst für den Fallback aufheben
    if (matchedField !== 'ignore') {
      kvPairs.push([rawLabel, rawVal]);
      matchedKvCount++;
      // Merken, ob Name oder Firma bereits explizit beschriftet vorhanden sind
      if (
        matchedField === 'firstName' ||
        matchedField === 'lastName' ||
        matchedField === 'fullName'
      ) {
        hasKvName = true;
      } else if (matchedField === 'company') {
        hasKvCompany = true;
      }
    } else {
      unmatchedLines.push(line);
    }
  }
  // Ab mindestens zwei erkannten Feldlabels den Block strukturiert auswerten
  if (matchedKvCount >= 2) {
    // Unbeschriftete Name-/Firmenzeilen oberhalb von "E-Mail: / Tel:" (z. B. in E-Mail-Signaturen) ergänzen
    let pickedNameLine: string | undefined;
    // Fehlt ein beschriftetes Namensfeld, die erste plausible Namenszeile aus den Restzeilen übernehmen
    if (!hasKvName) {
      pickedNameLine = unmatchedLines.find((l) => isPlausibleNameLine(l));
      if (pickedNameLine) {
        kvPairs.push(['Vollständiger Name', pickedNameLine]);
      }
    }
    // Fehlt eine beschriftete Firma, eine Restzeile mit typischer Rechtsform ergänzen
    if (!hasKvCompany) {
      const pickedCompanyLine = unmatchedLines.find(
        (l) =>
          l !== pickedNameLine &&
          /(?:gmbh|ag\b|kg\b|ohg|ug\b|inc\.|ltd\.|llc|corp\.|e\.v\.|mbh|gbr|se\b|co\.)/i.test(l),
      );
      if (pickedCompanyLine) {
        kvPairs.push(['Firma', pickedCompanyLine]);
      }
    }
    // Eventuelle E-Mails ohne explizites Label zusätzlich sichern, damit keine Adresse verloren geht
    const kvTextLower = kvPairs.map(([, v]) => String(v).toLowerCase()).join(' ');
    for (const em of emailMatches) {
      // Nur noch nicht erfasste E-Mail-Adressen ergänzen
      if (!kvTextLower.includes(em.toLowerCase())) {
        kvPairs.push(['E-Mail', em]);
      }
    }
    // Eventuelle Telefonnummern ohne explizites Label über Ziffernvergleich ebenfalls verlustfrei ergänzen
    const kvDigits = kvPairs.map(([, v]) => String(v).replace(/\D/g, '')).filter(Boolean).join('|');
    for (const ph of phoneMatches) {
      const digits = ph.replace(/\D/g, '');
      // Nummer nur anhängen, wenn ihre Ziffernfolge noch nicht in einem beschrifteten Feld steckt
      if (digits && !kvDigits.includes(digits)) {
        const isMob = /^(?:\+49|0049|0)\s*1[567]/.test(ph.trim());
        kvPairs.push([isMob ? 'Mobil' : 'Telefon', ph]);
      }
    }
    const kvContact = entriesToContact(kvPairs, sourceFile, defaultCountryCode);
    // Strukturierten Kontakt nur zurückgeben, wenn mindestens ein verwertbares Feld erzeugt wurde
    if (kvContact) {
      return kvContact;
    }
  }

  // Wenn es eine einzeilige kompakte Tabellenzeile ist (z. B. "Max Mustermann | Firma GmbH | max@test.de | +49...")
  if (lines.length === 1) {
    let remainder = lines[0];
    // Bereits extrahierte E-Mails aus der Zeile entfernen, um Namen/Firma sauber herauszulösen
    for (const em of emailMatches) remainder = remainder.replace(em, ' ');
    // Bereits extrahierte Telefonnummern aus dem Resttext streichen
    for (const ph of phoneMatches) remainder = remainder.replace(ph, ' ');
    // Gefundene URL ebenfalls aus dem Resttext entfernen
    if (urlMatch) remainder = remainder.replace(urlMatch, ' ');

    // Verbleibende Textteile an typischen Spaltentrennern aufspalten und zu kurze Fragmente filtern
    const segments = remainder
      .split(/[|;\t]+|\s+-\s+|,\s*/)
      .map((s) => s.trim())
      .filter((s) => s.length >= 2);

    // Rechtsformen als Firmen-Indikator nutzen
    const companySeg = segments.find((s) =>
      /(?:gmbh|ag\b|kg\b|ohg|ug\b|inc\.|ltd\.|llc|corp\.|e\.v\.|mbh|gbr|se\b|co\.)/i.test(s),
    );
    // Erstes verbleibendes Segment ohne PLZ/Grußformel als Name annehmen
    const nameSeg = segments.find(
      (s) => s !== companySeg && !/^\d{5}/.test(s) && !GREETING_LINE_REGEX.test(s),
    );
    // Weiteres kurzes Segment als Jobtitel heranziehen
    const jobSeg = segments.find(
      (s) =>
        s !== companySeg &&
        s !== nameSeg &&
        !/^\d{5}/.test(s) &&
        !GREETING_LINE_REGEX.test(s) &&
        s.length <= 50,
    );

    // Deutsche Mobilvorwahlen (015x/016x/017x) als Mobilnummer klassifizieren
    const phones: ContactPhone[] = phoneMatches.map((raw) => ({
      number: raw,
      type: /^(?:\+49|0049|0)\s*1[567]/.test(raw.trim()) ? 'mobile' : 'business',
    }));

    return normalizeContact(
      {
        fullName: nameSeg,
        company: companySeg,
        jobTitle: jobSeg,
        emails: emailMatches.map((address) => ({ address })),
        phones,
        website: urlMatch,
      },
      sourceFile,
      defaultCountryCode,
    );
  }

  // Erste plausible Zeile als Namen bestimmen
  const nameLine = lines.find((l) => isPlausibleNameLine(l));

  // Zeile mit typischer Unternehmensrechtsform als Firma erkennen
  const companyLine = lines.find(
    (l) =>
      l !== nameLine &&
      /(?:gmbh|ag\b|kg\b|ohg|ug\b|inc\.|ltd\.|llc|corp\.|e\.v\.|mbh|gbr|se\b|co\.)/i.test(l),
  );

  // Verbleibende kurze Zeile ohne Kontakt-/Adressmarker als Position interpretieren
  const jobLine = lines.find(
    (l) =>
      l !== nameLine &&
      l !== companyLine &&
      !GREETING_LINE_REGEX.test(l) &&
      !l.includes('@') &&
      !/(?:tel|fax|mobil|mobile|phone|http|www\.|str\.|straße|strasse|\d{5}|iban|bic)/i.test(l) &&
      l.length <= 60,
  );

  // Stadtname nur mit horizontalem Whitespace `[ \t-]` erfassen, damit kein Zeilenumbruch in city landet
  const addrMatch = block.match(/\b(\d{5})[ \t]+([A-ZÄÖÜ][a-zäöüßA-ZÄÖÜ \t-]{1,30})/);
  // Straßenzeile anhand typischer deutscher Straßensuffixe + Hausnummer suchen
  const streetLine = lines.find((l) => /(?:str\.|straße|strasse|weg|allee|platz|ring)\s+\d+/i.test(l));
  const bdayMatch = block.match(
    /(?:geburtstag|geb\.|birthday|dob)\s*:?\s*(\d{1,2}\.\d{1,2}\.\d{4}|\d{4}-\d{2}-\d{2})/i,
  );

  // Anhand des vorangehenden Kontextes (20 Zeichen) oder der Vorwahl zwischen Mobil und Geschäft unterscheiden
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
  // Geschäftsadresse anlegen, sofern Straße oder PLZ/Ort erkannt wurden
  if (streetLine || addrMatch) {
    addresses.push({
      type: 'business',
      street: streetLine,
      postalCode: addrMatch?.[1],
      city: addrMatch?.[2]?.trim(),
    });
  }

  return normalizeContact(
    {
      fullName: nameLine,
      company: companyLine,
      jobTitle: jobLine,
      // Rohe E-Mail-Strings in ContactEmail-Objekte verpacken
      emails: emailMatches.map((address) => ({ address })),
      phones,
      addresses,
      website: urlMatch,
      birthday: bdayMatch?.[1],
    },
    sourceFile,
    defaultCountryCode,
  );
}

/**
 * Lokaler Heuristik-Parser für unstrukturierten Text (Signaturen, PDFs, Word, PowerPoint, Copy & Paste).
 * Erkennt sowohl mehrzeilige Kontaktblöcke als auch kompakte Zeilen-Listen (z. B. PDF-Tabellen).
 * @param text Roher oder vorab extrahierter Text.
 * @param sourceFile Quelldateiname oder "Zwischenablage".
 * @param defaultCountryCode Optionale Standard-Landesvorwahl.
 * @returns Liste erkannter normalisierter Kontakte.
 */
export function parseUnstructuredTextHeuristic(
  text: string,
  sourceFile: string,
  defaultCountryCode?: string,
): Contact[] {
  const normalized = text.replace(/\r\n/g, '\n').trim();
  // Leeren Rohtext sofort mit leerem Ergebnis beantworten
  if (!normalized) return [];

  // Text an Trennlinien (`---`, `***`, `===`) oder Leerzeilen in logische Blöcke aufteilen
  const blocks = normalized
    .split(/\n\s*(?:---+|\*\*\*+|===+)\s*\n|\n{2,}/)
    .map((b) => b.trim())
    .filter(Boolean);

  const contacts: Contact[] = [];

  // Jeden durch Trennlinie oder Leerzeilen abgetrennten Textblock analysieren
  for (const block of blocks) {
    // Blockzeilen normalisieren und leere Zeilen herausfiltern
    const lines = block
      .split('\n')
      .map((l) => l.trim())
      .filter(Boolean);

    // Prüfen, ob der Block aus kompakten Einzelzeilen mit jeweils vollständigen Kontaktdaten besteht
    const standaloneContactLines = lines.filter((l) => {
      const hasEmail = /[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/.test(l);
      const hasPhone = /(?:\+|00)?\d[\d \t()/.-]{6,}\d/.test(l);
      // Zeile muss mindestens E-Mail oder Telefonnummer enthalten
      if (!hasEmail && !hasPhone) return false;
      const stripped = l
        .replace(/[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/g, ' ')
        .replace(/(?:\+|00)?\d[\d \t()/.-]{6,}\d/g, ' ')
        .replace(/(?:https?:\/\/|www\.)[^\s,;<>]+/gi, ' ')
        .replace(/\b(?:tel(?:efon)?|mobil(?:e)?|handy|fax|telefax|phone|e-?mail|mail|web(?:site)?)\b:?/gi, ' ')
        .replace(/[^a-zA-ZäöüßÄÖÜ]/g, '');
      return stripped.length >= 3;
    });

    // Prüfen, ob alle Zeilen ausschließlich reine E-Mail-Adressen enthalten
    const linesWithOnlyEmail = lines.filter(
      (l) => /^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$/.test(l),
    );

    // Kompakte Mehrzeilen-Liste (z. B. aus PDF/Word/PPTX-Tabelle ohne Leerzeilen) zeilenweise verarbeiten
    if (
      standaloneContactLines.length >= 2 ||
      (linesWithOnlyEmail.length >= 2 && linesWithOnlyEmail.length === lines.length)
    ) {
      // Jede einzelne Zeile als eigenständigen Kontakt parsen
      for (const line of lines) {
        const c = parseSingleBlockToContact(line, sourceFile, defaultCountryCode);
        // Nur erfolgreich erkannte Kontakte anhängen
        if (c) contacts.push(c);
      }
      continue;
    }

    // Standardfall: gesamten Absatz als einen zusammenhängenden Signatur-/Kontaktblock parsen
    const c = parseSingleBlockToContact(block, sourceFile, defaultCountryCode);
    if (c) contacts.push(c);
  }

  return contacts;
}
