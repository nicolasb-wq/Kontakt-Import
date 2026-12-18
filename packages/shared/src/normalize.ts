/**
 * @file normalize.ts
 * @description Zentrale Normalisierungs-, Validierungs- und Bereinigungslogik für Kontakte,
 * Telefonnummern, E-Mail-Adressen, Namen und Geburtsdaten.
 * Wichtig für einheitliche Datenqualität, Schutz vor E-Mail-Header-Injection sowie robuste
 * Verarbeitung unsauberer Importdaten (z. B. Excel-Seriennummern oder fehlerhafte KI-Antworten).
 * Wird von sämtlichen Parsern (`parsers.ts`, `tableInspector.ts`), der Dublettenprüfung (`dedupe.ts`),
 * dem KI-Extraktor (`apps/backend/src/aiExtractor.ts`), den Backend-Endpunkten (`apps/backend/src/app.ts`)
 * sowie dem Desktop-Frontend (`apps/desktop/src/App.tsx`, `EditDrawer.tsx`, `ReviewStep.tsx`, `fileProcessor.ts`) genutzt.
 */

import type {
  AddressType,
  Contact,
  ContactAddress,
  ContactEmail,
  ContactPhone,
  PhoneType,
} from './types.js';

/** Bekannte Anreden und akademische Titel in absteigender Längenreihenfolge für `splitFullName`. */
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

/**
 * Wandelt beliebige unbekannte Werte (z. B. aus KI-JSON-Antworten) sicher in einen
 * getrimmten String oder `undefined` um, ohne bei Zahlen oder Objekten abzustürzen.
 * @param val Eingabewert unbekannten Typs.
 * @returns Bereinigter nicht-leerer String oder `undefined`.
 */
function asCleanString(val: unknown): string | undefined {
  // Strings direkt trimmen und leere Zeichenketten auf undefined abbilden
  if (typeof val === 'string') {
    const trimmed = val.trim();
    return trimmed || undefined;
  }
  // Zahlen als Text übernehmen, solange sie endlich sind (kein NaN/Infinity)
  if (typeof val === 'number') {
    return Number.isFinite(val) ? String(val).trim() : undefined;
  }
  // Boolesche Werte defensiv in Text überführen (vermeidet Abstürze bei unerwarteten JSON-Typen)
  if (typeof val === 'boolean') {
    return String(val);
  }
  return undefined;
}

/**
 * Erzeugt eine eindeutige Kontakt-ID (bevorzugt UUID v4 über WebCrypto).
 * @returns Eindeutige Zeichenkette als interne Kontakt-ID.
 */
export function generateId(): string {
  // Standard-UUID nutzen, sofern die Laufzeitumgebung crypto.randomUUID bereitstellt
  if (typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function') {
    return crypto.randomUUID();
  }
  // Fallback-ID aus Zeitstempel und Zufallswert für ältere Umgebungen ohne WebCrypto
  return `c_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 10)}`;
}

/**
 * Formatiert Telefonnummern sauber (z. B. "0049 (0) 30 / 123456-78" -> "+49 30 123456-78").
 * Wenn `defaultCountryCode` (z. B. "+49") angegeben ist, werden führende Orts-/Mobilnullen
 * wie "0170 123456" automatisch in "+49 170 123456" umgewandelt.
 * @param raw Rohe Telefonnummer aus Importdatei oder Formular.
 * @param defaultCountryCode Optionale Standard-Landesvorwahl (z. B. "+49").
 * @returns Bereinigte und normierte Telefonnummer.
 */
export function normalizePhone(raw: string, defaultCountryCode?: string): string {
  // Nicht-Strings defensiv als leere Rufnummer behandeln
  if (typeof raw !== 'string') return '';
  const trimmed = raw.trim();
  // Leere Eingaben sofort abbrechen
  if (!trimmed) return '';
  let cleaned = trimmed.replace(/[^\d+()\s/-]/g, '');
  // Internationale Verkehrsausscheidungsziffer "00" auf "+" vereinheitlichen
  if (cleaned.startsWith('00')) {
    cleaned = '+' + cleaned.slice(2);
  }
  // Optionale Auslands-Null in Klammern nach Landesvorwahl wie "+49 (0) 30 ..." entfernen
  cleaned = cleaned.replace(/^(\+\d{1,3})\s*\(\s*0\s*\)\s*/, '$1 ');
  // Doppelte führende Null direkt nach +49/+43/+41 bereinigen (z. B. "+49 0170" -> "+49 170")
  cleaned = cleaned.replace(/^(\+(?:49|43|41|44))\s+0(?=[1-9])/, '$1 ');
  // Mehrfache Trennzeichen und Klammern zu einzelnen Leerzeichen vereinheitlichen
  cleaned = cleaned.replace(/[()/]+/g, ' ').replace(/\s+/g, ' ').trim();

  // Nationale Nummern mit führender 0 bei gesetzter Standard-Landesvorwahl erweitern (nur ab 7 Ziffern)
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
 * Entfernt dabei auch "(0)" nach Landesvorwahlen, damit "+49 (0) 170 123" und "0170 123"
 * denselben Vergleichsschlüssel ergeben.
 * @param raw Rohe oder normalisierte Telefonnummer.
 * @returns Normierte Ziffernfolge für den Abgleich in `dedupe.ts`.
 */
export function phoneComparisonKey(raw: string): string {
  // Ungültige Typen direkt auf leeren Schlüssel abbilden
  if (typeof raw !== 'string') return '';
  // Eingeklammerte Ortsnetz-Null "(0)" nach Landesvorwahl vor dem Entfernen aller Nicht-Ziffern streichen
  const withoutTrunkZero = raw
    .trim()
    .replace(/^((?:\+|00)\s*\d{1,3})\s*\(\s*0\s*\)/, '$1');
  let digits = withoutTrunkZero.replace(/\D/g, '');
  // Internationale "00"-Vorwahl abschneiden
  if (digits.startsWith('00')) {
    digits = digits.slice(2);
  }
  // Verschluckte Ortsnetz-Null nach DACH-Landesvorwahl ohne Klammern (z. B. +49 0170...) bereinigen
  if (/^(?:49|43|41)0[1-9]/.test(digits)) {
    digits = digits.slice(0, 2) + digits.slice(3);
  }
  // Deutsche Orts-/Mobilnummer auf 49...-Format normieren (0170... -> 49170...)
  if (digits.startsWith('0') && !digits.startsWith('00') && digits.length >= 7) {
    digits = '49' + digits.slice(1);
  }
  return digits;
}

/**
 * Zerlegt einen vollständigen Namen in Titel, Vorname, Zweitname und Nachname.
 * Entfernt führende Titel auch bei Mehrfachkombinationen (z. B. "Herr Dr. Max Mustermann")
 * und unterstützt das Format "Nachname, Vorname".
 * @param fullName Vollständiger Name als Rohstring.
 * @returns Strukturierte Namensbestandteile.
 */
export function splitFullName(fullName: string): {
  title?: string;
  firstName: string;
  middleName?: string;
  lastName: string;
} {
  // Nicht-Strings mit leeren Namensfeldern beantworten
  if (typeof fullName !== 'string') {
    return { firstName: '', lastName: '' };
  }
  let working = fullName.trim().replace(/\s+/g, ' ');
  // Leere Namenszeile ohne Fehlerabruch zurückgeben
  if (!working) {
    return { firstName: '', lastName: '' };
  }

  // Mehrere vorangestellte Anreden/Titel nacheinander ablösen (z. B. "Herr" + "Dr.")
  const extractedTitles: string[] = [];
  let matchedHonorific = true;
  // Schleife läuft so lange, bis kein bekannter Titel mehr am Wortanfang steht
  while (matchedHonorific) {
    matchedHonorific = false;
    const lower = working.toLowerCase();
    // Alle bekannten Titelpräfixe in absteigender Länge durchprobieren
    for (const h of HONORIFICS) {
      // Nur vollständige Token mit nachfolgendem Leerzeichen als Titel abtrennen
      if (lower.startsWith(h + ' ')) {
        extractedTitles.push(working.slice(0, h.length).trim());
        working = working.slice(h.length).trim();
        matchedHonorific = true;
        break;
      }
    }
  }
  const title = extractedTitles.length > 0 ? extractedTitles.join(' ') : undefined;

  // Format: "Mustermann, Max" bzw. "Mustermann, Anna Maria"
  if (working.includes(',')) {
    // Nach- und Vornamensteil am Komma trennen und jeweils trimmen
    const [lastPart, restPart] = working.split(',').map((s) => s.trim());
    // Vornamensanteil in einzelne Wörter zerlegen und leere Tokens herausfiltern
    const restTokens = (restPart ?? '').split(/\s+/).filter(Boolean);
    return {
      title,
      firstName: restTokens[0] ?? '',
      middleName: restTokens.length > 1 ? restTokens.slice(1).join(' ') : undefined,
      lastName: lastPart ?? '',
    };
  }

  // Leerzeichen-getrennte Namensbestandteile aufteilen und leere Segmente verwerfen
  const parts = working.split(/\s+/).filter(Boolean);
  // Einzelwort wird als Vorname behandelt
  if (parts.length === 1) {
    return { title, firstName: parts[0], lastName: '' };
  }
  // Zweiteiliger Name entspricht Vorname + Nachname
  if (parts.length === 2) {
    return { title, firstName: parts[0], lastName: parts[1] };
  }
  // Bei drei oder mehr Wörtern bilden mittlere Tokens den Zweitnamen
  return {
    title,
    firstName: parts[0],
    middleName: parts.slice(1, -1).join(' '),
    lastName: parts[parts.length - 1],
  };
}

/**
 * Prüft ein Datum auf reale kalendarische Gültigkeit inklusive Schaltjahrregeln.
 * Lehnt ungültige Daten wie den 30.02.1990 oder 99.99.9999 zuverlässig ab.
 * @param year Vierstelliges Jahr.
 * @param month Monat (1–12).
 * @param day Tag (1–31).
 * @returns Normiertes ISO-Datum "YYYY-MM-DD" oder `undefined` bei ungültigem Datum.
 */
function formatValidatedIsoDate(year: number, month: number, day: number): string | undefined {
  // Plausiblen Jahres-, Monats- und Tagesbereich vorab prüfen
  if (
    !Number.isInteger(year) ||
    !Number.isInteger(month) ||
    !Number.isInteger(day) ||
    year < 1850 ||
    year > 2100 ||
    month < 1 ||
    month > 12 ||
    day < 1 ||
    day > 31
  ) {
    return undefined;
  }

  // UTC-Datum erzeugen und auf exakten Rücklauf prüfen (verhindert Überlauf wie 30. Feb -> 2. März)
  const check = new Date(Date.UTC(year, month - 1, day));
  if (
    check.getUTCFullYear() !== year ||
    check.getUTCMonth() !== month - 1 ||
    check.getUTCDate() !== day
  ) {
    return undefined;
  }

  return `${String(year).padStart(4, '0')}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
}

/**
 * Wandelt ein zweistelliges Jahr anhand eines gleitenden Fensters sinnvoll in ein vierstelliges um.
 * Jahre oberhalb des aktuellen zweistelligen Jahres + 1 werden ins 20. Jahrhundert (19xx) gelegt,
 * da es sich bei Kontakten meist um Geburtsdaten handelt.
 * @param twoDigitYear Zweistellige Jahreszahl (0–99).
 * @returns Vierstelliges Kalenderjahr.
 */
function expandTwoDigitYear(twoDigitYear: number): number {
  const currentTwoDigit = new Date().getUTCFullYear() % 100;
  return twoDigitYear > currentTwoDigit + 1 ? 1900 + twoDigitYear : 2000 + twoDigitYear;
}

/**
 * Normalisiert Datumsangaben (z. B. "15.04.1988", "1988/04/15", "15.04.1988 00:00:00",
 * eindeutige US-Kurzdaten "5/14/85" oder Excel-Seriennummern) auf kalendarisch validiertes ISO "YYYY-MM-DD".
 * @param raw Roher Datumswert als String oder Excel-Zahl.
 * @returns Gültiges ISO-Datum "YYYY-MM-DD" oder `undefined`.
 */
export function normalizeBirthday(raw?: string | number | null): string | undefined {
  // Fehlende Werte sofort ohne Verarbeitung zurückgeben
  if (raw === null || raw === undefined) return undefined;

  // Numerische Excel-Seriennummern (Tage seit 30.12.1899) direkt umrechnen
  if (typeof raw === 'number') {
    // Nur plausible Excel-Tageszahlen innerhalb sinnvoller Geburts-/Kalenderdaten zulassen
    if (!Number.isFinite(raw) || raw < 1 || raw > 100000) return undefined;
    const wholeDays = Math.floor(raw);
    const dt = new Date(Date.UTC(1899, 11, 30) + wholeDays * 86_400_000);
    return formatValidatedIsoDate(dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate());
  }

  // Alle übrigen Nicht-String-Typen verwerfen
  if (typeof raw !== 'string') return undefined;
  const s = raw.trim();
  // Leeren Datumsstring ablehnen
  if (!s) return undefined;

  // 5-stellige Excel-Seriennummer als String (z. B. "31181" für ~1985) erkennen
  if (/^\d{5}$/.test(s)) {
    const serial = Number(s);
    // Bereich 15000..60000 entspricht ca. Jahren 1941–2064 und verhindert Verwechslung mit PLZ
    if (serial >= 15000 && serial <= 60000) {
      const dt = new Date(Date.UTC(1899, 11, 30) + serial * 86_400_000);
      return formatValidatedIsoDate(dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate());
    }
  }

  // ISO-Format mit Bindestrich oder Schrägstrich: YYYY-MM-DD oder YYYY/MM/DD (optional mit Uhrzeit)
  const iso = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[T\s].*)?$/);
  // Bei Treffer Jahr, Monat und Tag direkt kalendarisch validieren
  if (iso) {
    return formatValidatedIsoDate(Number(iso[1]), Number(iso[2]), Number(iso[3]));
  }

  // Deutsches Punktformat mit optionaler Uhrzeit: DD.MM.YYYY (HH:mm:ss)
  const dmyDot = s.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})(?:\s+\d{1,2}:\d{2}(?::\d{2})?)?$/);
  // Bei Treffer von Tag.Monat.Jahr auf ISO (Jahr, Monat, Tag) umstellen
  if (dmyDot) {
    return formatValidatedIsoDate(Number(dmyDot[3]), Number(dmyDot[2]), Number(dmyDot[1]));
  }

  // Schrägstrich- oder Bindestrich-Format mit 4-stelligem Jahr: DD/MM/YYYY oder eindeutiges US M/D/YYYY
  const slash4 = s.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})(?:\s+\d{1,2}:\d{2}(?::\d{2})?)?$/);
  if (slash4) {
    const a = Number(slash4[1]);
    const b = Number(slash4[2]);
    const y = Number(slash4[3]);
    // Falls zweiter Teil > 12 ist (z. B. 12/25/1990), liegt eindeutig US-Format M/D/YYYY vor
    if (b > 12 && a >= 1 && a <= 12) {
      return formatValidatedIsoDate(y, a, b);
    }
    return formatValidatedIsoDate(y, b, a);
  }

  // Deutsches Kurzjahr-Format: DD.MM.YY
  const dmyShort = s.match(/^(\d{1,2})\.(\d{1,2})\.(\d{2})$/);
  // Zweistelliges Jahr über gleitendes Fenster auflösen und kalendarisch prüfen
  if (dmyShort) {
    return formatValidatedIsoDate(
      expandTwoDigitYear(Number(dmyShort[3])),
      Number(dmyShort[2]),
      Number(dmyShort[1]),
    );
  }

  // Eindeutiges Kurzjahr mit Schrägstrich (z. B. SheetJS US "5/14/85" oder "14/05/85")
  const slashShort = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2})$/);
  if (slashShort) {
    const a = Number(slashShort[1]);
    const b = Number(slashShort[2]);
    const y = expandTwoDigitYear(Number(slashShort[3]));
    // Nur auflösen, wenn Tag/Monat anhand > 12 eindeutig unterscheidbar ist (US M/D/YY)
    if (b > 12 && a >= 1 && a <= 12) {
      return formatValidatedIsoDate(y, a, b);
    }
    // Eindeutiges europäisches Format D/M/YY (erster Teil > 12)
    if (a > 12 && b >= 1 && b <= 12) {
      return formatValidatedIsoDate(y, b, a);
    }
    return undefined;
  }

  // Kompaktes vCard-Format YYYYMMDD
  const compact = s.match(/^(\d{4})(\d{2})(\d{2})$/);
  // Bei 8-stelligem Datumsblock Jahr, Monat und Tag validieren
  if (compact) {
    return formatValidatedIsoDate(Number(compact[1]), Number(compact[2]), Number(compact[3]));
  }

  return undefined;
}

/**
 * Validiert eine einzelne E-Mail-Adresse und blockiert Header-/Multi-Recipient-Injection-Zeichen
 * wie Komma, Semikolon, Spitzklammern oder Zeilenumbrüche strikt.
 * @param email Zu prüfende E-Mail-Adresse.
 * @returns `true`, wenn es sich um genau eine gültige, sichere E-Mail-Adresse handelt.
 */
export function isValidEmail(email: string): boolean {
  // Nicht-Strings ablehnen
  if (typeof email !== 'string') return false;
  // Zeilenumbrüche, Mehrfachempfänger-Trennzeichen und Spitzklammern niemals zulassen
  if (/[\r\n,;<>]/.test(email)) return false;
  const trimmed = email.trim();
  // Leere Werte und Adressen oberhalb der RFC-Maximallänge von 254 Zeichen ablehnen
  if (!trimmed || trimmed.length > 254) return false;
  return /^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]{2,}$/.test(trimmed);
}

/**
 * Extrahiert alle gültigen E-Mail-Adressen aus einer Tabellenzelle.
 * Bereinigt Microsoft-Access-Hyperlinks (`max@web.de#mailto:max@web.de#`), `mailto:`-Präfixe,
 * das Format `Name <user@domain.de>` sowie mehrfach belegte Zellen (`a@b.de; c@d.de`).
 * @param raw Roher Zellwert.
 * @returns Deduplizierte Liste gültiger `ContactEmail`-Objekte.
 */
export function extractEmailsFromCell(raw: string): ContactEmail[] {
  // Nicht-Strings oder leere Zellen sofort mit leerer Liste beantworten
  if (typeof raw !== 'string') return [];
  const trimmed = raw.trim();
  if (!trimmed) return [];

  const results: ContactEmail[] = [];
  const seen = new Set<string>();

  /** Fügt eine Kandidatenadresse nach `mailto:`-Bereinigung, Validierung und Deduplizierung hinzu. */
  const addCandidate = (candidateAddr: string, candidateName?: string) => {
    const cleanAddr = candidateAddr
      .trim()
      .replace(/^mailto:\s*/i, '')
      .replace(/^<|>$/g, '')
      .trim()
      .toLowerCase();
    // Nur gültige und innerhalb dieser Zelle noch nicht erfasste E-Mails aufnehmen
    if (!cleanAddr || seen.has(cleanAddr) || !isValidEmail(cleanAddr)) return;
    seen.add(cleanAddr);
    const cleanName = candidateName?.trim() || undefined;
    results.push({ address: cleanAddr, name: cleanName });
  };

  // Zuerst Access-Hyperlink-Segmente an `#` zerlegen (z. B. "Anzeige#mailto:max@web.de#")
  const hashSegments = trimmed.includes('#') ? trimmed.split('#') : [trimmed];
  // Alle `#`-Abschnitte durchgehen und nach potenziellen Trennzeichen weiter aufteilen
  for (const hashPart of hashSegments) {
    const cleanPart = hashPart.trim();
    if (!cleanPart) continue;
    // Mehrfache E-Mail-Adressen an Semikolon, Komma, Zeilenumbruch, Pipe oder " / " trennen
    const tokens = cleanPart.split(/[;,\r\n|]+|\s+\/\s+/);
    // Jedes einzelne Token auf `Name <mail>` oder nackte E-Mail-Adressen prüfen
    for (const token of tokens) {
      const part = token.trim().replace(/^mailto:\s*/i, '').trim();
      if (!part) continue;

      // Struktur `Max Mustermann <max@firma.de>` vor nacktem Regex auswerten, um Anzeigenamen zu retten
      const angleMatch = part.match(/^(?:"?([^"<]+?)"?\s*)?<([^>\s]+@[^>\s]+)>$/);
      if (angleMatch) {
        addCandidate(angleMatch[2], angleMatch[1]);
        continue;
      }

      // Alle eingebetteten E-Mail-Adressen innerhalb des Tokens auslesen
      const bareMatches = part.match(/[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/g) ?? [];
      // Jede gefundene Einzeladresse validiert übernehmen
      for (const m of bareMatches) {
        addCandidate(m);
      }
    }
  }

  return results;
}

/**
 * Bereinigt Webseiten-Zellen inklusive Microsoft-Access-Hyperlinks
 * (z. B. `"Firma#https://firma.de#"` oder `"#https://firma.de#"` -> `"https://firma.de"`).
 * @param raw Roher URL-Zellwert.
 * @returns Bereinigte URL oder `undefined`, falls leer.
 */
export function cleanUrlCell(raw: string): string | undefined {
  // Nicht-Strings oder leere Werte ignorieren
  if (typeof raw !== 'string') return undefined;
  const trimmed = raw.trim();
  if (!trimmed) return undefined;

  // Bei Access-Hyperlinks (`Anzeige#URL#`) bevorzugt den echten URL-Bestandteil herausgreifen
  if (trimmed.includes('#')) {
    const parts = trimmed
      .split('#')
      .map((p) => p.trim())
      .filter(Boolean);
    // Erstes Segment mit erkennbarem Web-Präfix wählen
    const urlPart = parts.find((p) => /^(?:https?:\/\/|www\.)/i.test(p));
    if (urlPart) return urlPart;
    // Fallback auf erstes nicht-leeres Segment nach Entfernen der `#`-Trennzeichen
    return parts[0] || undefined;
  }

  return trimmed;
}

/**
 * Berechnet einen sinnvollen Anzeigenamen aus Vor-/Nachname, Firma oder Fallback-E-Mail.
 * @param firstName Vorname.
 * @param lastName Nachname.
 * @param company Firmenname (optional).
 * @param fallbackEmail E-Mail-Fallback (optional).
 * @returns Lesbarer Anzeigename für Tabellen, Karten und Outlook.
 */
export function computeDisplayName(
  firstName: string,
  lastName: string,
  company?: string,
  fallbackEmail?: string,
): string {
  // Vor- und Nachname bereinigen, leere Bestandteile ausblenden und per Leerzeichen verbinden
  const full = [firstName, lastName].map((s) => s.trim()).filter(Boolean).join(' ');
  // Priorität 1: Vollständiger Personenname
  if (full) return full;
  // Priorität 2: Firmenname bei reinen Organisationskontakten
  if (company?.trim()) return company.trim();
  // Priorität 3: Primäre E-Mail-Adresse als letzter identifizierbarer Name
  if (fallbackEmail?.trim()) return fallbackEmail.trim();
  return 'Unbenannter Kontakt';
}

/**
 * Prüft einen Kontakt auf fehlende Kerninformationen oder ungültige E-Mail-Adressen.
 * @param contact Normalisierter Kontakt.
 * @returns Liste von Warnungsschlüsseln für die Prüf-UI.
 */
export function validateContact(contact: Contact): string[] {
  const warnings: string[] = [];
  // Mindestens Name oder Firma sollte für einen brauchbaren Outlook-Eintrag vorhanden sein
  if (!contact.firstName.trim() && !contact.lastName.trim() && !contact.company?.trim()) {
    warnings.push('missing_name');
  }
  // Mindestens ein Kommunikationskanal (E-Mail oder Telefon) prüfen
  if (contact.emails.length === 0 && contact.phones.length === 0) {
    warnings.push('missing_contact_info');
  }
  // Jede hinterlegte E-Mail-Adresse einzeln validieren
  for (const e of contact.emails) {
    // Ungültige Adressen einzeln melden, damit die Prüf-UI sie hervorheben kann
    if (e.address && !isValidEmail(e.address)) {
      warnings.push(`invalid_email:${e.address}`);
    }
  }
  return warnings;
}

/**
 * Erkennt unvollständige "Junk"-Kontakte (ohne Name/Firma, ohne E-Mail/Telefon
 * oder nur ungültige E-Mail ohne weitere Kontaktdaten).
 * @param contact Normalisierter Kontakt.
 * @returns `true`, wenn der Kontakt als unvollständiger Junk eingestuft wird.
 */
export function isJunkContact(contact: Contact): boolean {
  const hasNameOrCompany = Boolean(
    contact.firstName.trim() || contact.lastName.trim() || contact.company?.trim(),
  );
  // Ohne jeglichen Namen oder Firmenbezug gilt der Datensatz als nicht verwertbar
  if (!hasNameOrCompany) return true;
  // Ohne E-Mail und ohne Telefonnummer ist kein erreichbarer Kontakt vorhanden
  if (contact.emails.length === 0 && contact.phones.length === 0) return true;
  // Mindestens eine syntaktisch gültige E-Mail oder eine Telefonnummer muss existieren
  const hasValidChannel =
    contact.emails.some((e) => isValidEmail(e.address)) || contact.phones.length > 0;
  return !hasValidChannel;
}

/**
 * Normalisiert beliebige (auch fehlerhafte oder unvollständige) Teil-Kontaktdaten aus Parsern,
 * KI-Antworten oder API-Payloads in ein konsistentes, typsicheres `Contact`-Objekt.
 * @param partial Rohe/partielle Kontaktdaten.
 * @param sourceFile Name der Quelldatei bzw. Herkunft.
 * @param defaultCountryCode Optionale Standard-Landesvorwahl für nationale Telefonnummern.
 * @returns Vollständig normalisierter Kontakt inklusive berechneter Warnungen.
 */
export function normalizeContact(
  partial: Partial<Contact> & { fullName?: string },
  sourceFile: string,
  defaultCountryCode?: string,
): Contact {
  // Defensive Typprüfung auf der Wurzel, falls ein kaputtes JSON-Element übergeben wird
  const safePartial: Record<string, unknown> =
    partial && typeof partial === 'object' ? (partial as Record<string, unknown>) : {};

  let title = asCleanString(safePartial.title);
  let firstName = asCleanString(safePartial.firstName) ?? '';
  let middleName = asCleanString(safePartial.middleName);
  let lastName = asCleanString(safePartial.lastName) ?? '';

  const fallbackFullName = asCleanString(safePartial.fullName) ?? asCleanString(safePartial.displayName);
  // Vollständigen Namen in Vor-/Nachname/Titel aufteilen, falls Einzelnamen fehlen
  if (!firstName && !lastName && fallbackFullName) {
    const split = splitFullName(fallbackFullName);
    title = title || split.title;
    firstName = split.firstName;
    middleName = middleName || split.middleName;
    lastName = split.lastName;
  } else if (firstName && !lastName && fallbackFullName) {
    // Vorname vorhanden, Nachname fehlt: aus `fullName` (z. B. "Name = Bauer" oder "Bauer, Nicolas") retten
    if (fallbackFullName.includes(',')) {
      const split = splitFullName(fallbackFullName);
      title = title || split.title;
      middleName = middleName || split.middleName;
      lastName = split.lastName || lastName;
    } else if (fallbackFullName.toLowerCase().startsWith(firstName.toLowerCase() + ' ')) {
      lastName = fallbackFullName.slice(firstName.length).trim();
    } else if (fallbackFullName.toLowerCase() !== firstName.toLowerCase()) {
      lastName = fallbackFullName;
    }
  } else if (!firstName && lastName && fallbackFullName) {
    // Nachname vorhanden, Vorname fehlt: symmetrisch aus `fullName` ergänzen
    if (fallbackFullName.includes(',')) {
      const split = splitFullName(fallbackFullName);
      title = title || split.title;
      middleName = middleName || split.middleName;
      firstName = split.firstName || firstName;
    } else if (fallbackFullName.toLowerCase().endsWith(' ' + lastName.toLowerCase())) {
      firstName = fallbackFullName.slice(0, fallbackFullName.length - lastName.length).trim();
    } else if (fallbackFullName.toLowerCase() !== lastName.toLowerCase()) {
      firstName = fallbackFullName;
    }
  }

  // E-Mails robust aus Arrays, Einzelstrings oder Objekten extrahieren und deduplizieren
  const rawEmailsList: unknown[] = Array.isArray(safePartial.emails)
    ? safePartial.emails
    : typeof safePartial.emails === 'string'
      ? [safePartial.emails]
      : safePartial.emails && typeof safePartial.emails === 'object'
        ? [safePartial.emails]
        : [];
  const seenEmails = new Set<string>();
  const emails: ContactEmail[] = [];
  // Alle E-Mail-Kandidaten vereinheitlichen, Hyperlinks/Mehrfachzellen bereinigen und deduplizieren
  for (const entry of rawEmailsList) {
    // Leere oder null-Elemente im Array überspringen
    if (!entry) continue;
    const rawAddr =
      typeof entry === 'string'
        ? asCleanString(entry)
        : typeof entry === 'object'
          ? asCleanString((entry as { address?: unknown }).address)
          : undefined;
    const explicitName =
      typeof entry === 'object' ? asCleanString((entry as { name?: unknown }).name) : undefined;
    // Leere Adressangaben direkt überspringen
    if (!rawAddr) continue;

    // Enthalten Einträge Access-Hyperlinks (`#`), `mailto:`, Trennzeichen oder Leerzeichen, gezielt zerlegen
    if (/[#,;<>|\s]|mailto:/i.test(rawAddr)) {
      const extracted = extractEmailsFromCell(rawAddr);
      // Falls mindestens eine gültige Adresse extrahiert wurde, alle gefundenen übernehmen
      if (extracted.length > 0) {
        for (const item of extracted) {
          // Bereits in diesem Kontakt enthaltene E-Mails überspringen
          if (seenEmails.has(item.address)) continue;
          seenEmails.add(item.address);
          const resolvedName =
            item.name || (extracted.length === 1 ? explicitName : undefined);
          emails.push({ address: item.address, name: resolvedName });
        }
        continue;
      }
    }

    const addr = rawAddr.toLowerCase();
    // Bereits erfasste E-Mails auslassen; ungültige Einzelwerte bleiben für `validateContact` erhalten
    if (!addr || seenEmails.has(addr)) continue;
    seenEmails.add(addr);
    emails.push({ address: addr, name: explicitName });
  }

  // Telefonnummern robust aus Arrays oder Einzelstrings extrahieren, normieren und deduplizieren
  const rawPhonesList: unknown[] = Array.isArray(safePartial.phones)
    ? safePartial.phones
    : typeof safePartial.phones === 'string'
      ? [safePartial.phones]
      : safePartial.phones && typeof safePartial.phones === 'object'
        ? [safePartial.phones]
        : [];
  const seenPhones = new Set<string>();
  const phones: ContactPhone[] = [];
  // Alle Telefon-Kandidaten normieren und anhand des Vergleichsschlüssels deduplizieren
  for (const entry of rawPhonesList) {
    // Null-/Undefined-Einträge überspringen
    if (!entry) continue;
    const rawNumber =
      typeof entry === 'string'
        ? asCleanString(entry)
        : typeof entry === 'object'
          ? asCleanString((entry as { number?: unknown }).number)
          : undefined;
    // Ohne erkennbare Nummer keinen leeren Eintrag erzeugen
    if (!rawNumber) continue;
    const num = normalizePhone(rawNumber, defaultCountryCode);
    const key = phoneComparisonKey(num);
    // Ungültige/leere Nummern sowie Duplikate derselben Rufnummer überspringen
    if (!num || !key || seenPhones.has(key)) continue;
    seenPhones.add(key);
    const rawType = typeof entry === 'object' ? (entry as { type?: unknown }).type : undefined;
    const type: PhoneType =
      rawType === 'mobile' || rawType === 'business' || rawType === 'home' || rawType === 'other'
        ? rawType
        : 'business';
    phones.push({ number: num, type });
  }

  // Adressen robust aus Arrays oder Einzelobjekten bereinigen und leere Einträge verwerfen
  const rawAddressesList: unknown[] = Array.isArray(safePartial.addresses)
    ? safePartial.addresses
    : safePartial.addresses && typeof safePartial.addresses === 'object'
      ? [safePartial.addresses]
      : [];
  const addresses: ContactAddress[] = [];
  // Jede Adresse bereinigen und nur übernehmen, wenn mindestens ein Adressfeld befüllt ist
  for (const entry of rawAddressesList) {
    // Nicht-Objekte (z. B. `[null]` aus fehlerhaften JSONs) sicher ignorieren
    if (!entry || typeof entry !== 'object') continue;
    const rawAddrObj = entry as Record<string, unknown>;
    const rawAddrType = rawAddrObj.type;
    const type: AddressType =
      rawAddrType === 'business' || rawAddrType === 'home' || rawAddrType === 'other'
        ? rawAddrType
        : 'business';
    const cleanedAddr: ContactAddress = {
      type,
      street: asCleanString(rawAddrObj.street),
      postalCode: asCleanString(rawAddrObj.postalCode),
      city: asCleanString(rawAddrObj.city),
      state: asCleanString(rawAddrObj.state),
      country: asCleanString(rawAddrObj.country),
    };
    // Komplett leere Adressblöcke verwerfen, damit Outlook keine leeren Adressen erhält
    if (
      cleanedAddr.street ||
      cleanedAddr.postalCode ||
      cleanedAddr.city ||
      cleanedAddr.state ||
      cleanedAddr.country
    ) {
      addresses.push(cleanedAddr);
    }
  }

  // Kategorien sicher aus Array oder kommagetrenntem String aufbauen
  const rawCategoriesList: unknown[] = Array.isArray(safePartial.categories)
    ? safePartial.categories
    : typeof safePartial.categories === 'string'
      ? safePartial.categories.split(/[;,]/)
      : [];
  // Jedes Kategorie-Token bereinigen und leere Einträge herausfiltern
  const categories = rawCategoriesList
    .map((c) => asCleanString(c))
    .filter((c): c is string => Boolean(c));

  const company = asCleanString(safePartial.company);
  const displayName =
    asCleanString(safePartial.displayName) ||
    computeDisplayName(firstName, lastName, company, emails[0]?.address);

  const rawBirthday =
    typeof safePartial.birthday === 'number'
      ? safePartial.birthday
      : asCleanString(safePartial.birthday);
  const rawWebsite = asCleanString(safePartial.website);

  const dupAction = safePartial.duplicateAction;
  const duplicateAction =
    dupAction === 'skip' || dupAction === 'update' || dupAction === 'create' ? dupAction : 'create';

  const contact: Contact = {
    id: asCleanString(safePartial.id) || generateId(),
    sourceFile: asCleanString(safePartial.sourceFile) || sourceFile,
    selected: typeof safePartial.selected === 'boolean' ? safePartial.selected : true,
    title,
    firstName,
    middleName,
    lastName,
    displayName,
    nickName: asCleanString(safePartial.nickName),
    company,
    department: asCleanString(safePartial.department),
    jobTitle: asCleanString(safePartial.jobTitle),
    profession: asCleanString(safePartial.profession),
    officeLocation: asCleanString(safePartial.officeLocation),
    emails,
    phones,
    addresses,
    website: rawWebsite ? cleanUrlCell(rawWebsite) : undefined,
    photoUrl: asCleanString(safePartial.photoUrl),
    photoBase64: asCleanString(safePartial.photoBase64),
    spouseName: asCleanString(safePartial.spouseName),
    birthday: normalizeBirthday(rawBirthday),
    notes: asCleanString(safePartial.notes),
    categories,
    warnings: [],
    duplicate:
      safePartial.duplicate && typeof safePartial.duplicate === 'object'
        ? (safePartial.duplicate as Contact['duplicate'])
        : undefined,
    duplicateAction,
  };

  // Abschließende Validierung ausführen, damit die Prüf-UI Warnungen sofort anzeigen kann
  contact.warnings = validateContact(contact);
  return contact;
}

/**
 * Wendet eine Standard-Landesvorwahl nachträglich auf alle Telefonnummern einer Kontaktliste an.
 * @param contacts Bestehende Kontaktliste im Prüfschritt.
 * @param defaultCountryCode Gewählte Landesvorwahl (z. B. "+49").
 * @returns Neue Kontaktliste mit aktualisierten Telefonnummern.
 */
export function reapplyCountryCode(contacts: Contact[], defaultCountryCode: string): Contact[] {
  // Ohne gesetzte Landesvorwahl unveränderte Liste zurückgeben
  if (!defaultCountryCode) return contacts;
  // Jeden Kontakt mit neu formatierten Rufnummern klonen
  return contacts.map((c) => ({
    ...c,
    // Jede Rufnummer des Kontakts einzeln auf die gewählte Standard-Landesvorwahl normieren
    phones: c.phones.map((p) => ({
      ...p,
      number: normalizePhone(p.number, defaultCountryCode),
    })),
  }));
}
