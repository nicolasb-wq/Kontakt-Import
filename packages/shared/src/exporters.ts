/**
 * @file exporters.ts
 * @description Export-Konverter für sämtliche Ausgabeformate: vCard (2.1, 3.0, 4.0),
 * Einzel-vCard-ZIP-Archive, Outlook-CSV, Google-CSV, Excel (.xlsx), Thunderbird-LDIF,
 * druckbares HTML für PDF sowie das Microsoft Graph API Kontakt-Payload.
 * Wichtig für verlustfreien Rückexport, Sicherheits-Escaping (Schutz vor vCard-/LDIF-Injection
 * und HTML-XSS) sowie korrekte Formatierung je Zielsystem (z. B. UTF-8-BOM für Excel/Outlook).
 * Wird zentral in `apps/desktop/src/services/graphClient.ts` (alle Export- und Sync-Pfade)
 * sowie in `apps/backend/src/app.ts` (`contactsToVCard` für vCard-Export-Endpunkte) genutzt.
 */

import JSZip from 'jszip';
import * as XLSX from 'xlsx';
import type { Contact, VCardVersion } from './types.js';

/**
 * Maskiert vCard-Sonderzeichen (`\`, `\r\n`, `\n`, `,`, `;`) und verhindert rohe Zeilenumbrüche
 * (Schutz gegen vCard-Zeilenumbruch-Injection).
 * @param val Roher Feldwert.
 * @returns vCard-konform maskierter String ohne rohe Steuerzeichen.
 */
function escapeVCard(val: string): string {
  return val
    .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '')
    .replace(/\\/g, '\\\\')
    .replace(/\r\n|\r|\n/g, '\\n')
    .replace(/,/g, '\\,')
    .replace(/;/g, '\\;');
}

/**
 * Entfernt jegliche Zeilenumbrüche und Steuerzeichen aus einzeiligen vCard-Feldern
 * wie `BDAY` oder `PHOTO`-URIs, damit keine zusätzlichen vCard-Properties injiziert werden können.
 * @param val Roher einzeiliger Feldwert.
 * @returns Bereinigter einzeiliger String.
 */
function sanitizeSingleLineVCardField(val: string): string {
  return val.replace(/[\r\n\x00-\x1f]+/g, '').trim();
}

/**
 * Erzeugt einen einzelnen vCard-Block (2.1, 3.0 oder 4.0) aus einem normalisierten Kontakt.
 * @param c Normalisierter Kontakt.
 * @param version Ziel-vCard-Version (`2.1`, `3.0` oder `4.0`).
 * @returns Fertiger vCard-Textblock mit CRLF-Zeilenenden.
 */
function buildSingleVCard(c: Contact, version: VCardVersion = '3.0'): string {
  const lines: string[] = ['BEGIN:VCARD', `VERSION:${version}`];
  const utf8Param = version === '2.1' ? ';CHARSET=UTF-8' : '';

  // Namensfelder (in vCard 2.1 explizit mit CHARSET=UTF-8 für Umlaute)
  lines.push(
    `N${utf8Param}:${escapeVCard(c.lastName)};${escapeVCard(c.firstName)};${escapeVCard(c.middleName ?? '')};${escapeVCard(c.title ?? '')};`,
    `FN${utf8Param}:${escapeVCard(c.displayName)}`,
  );
  // Spitzname in vCard schreiben, sofern vorhanden
  if (c.nickName) {
    lines.push(`NICKNAME${utf8Param}:${escapeVCard(c.nickName)}`);
  }

  // Firma & Abteilung nur schreiben, wenn mindestens eines der beiden Felder gesetzt ist
  if (c.company || c.department) {
    lines.push(
      `ORG${utf8Param}:${escapeVCard(c.company ?? '')};${escapeVCard(c.department ?? '')}`,
    );
  }
  // Position / Titel schreiben, sofern vorhanden
  if (c.jobTitle) {
    lines.push(`TITLE${utf8Param}:${escapeVCard(c.jobTitle)}`);
  }
  // Beruf / Beschäftigung als ROLE-Property ergänzen
  if (c.profession) {
    lines.push(`ROLE${utf8Param}:${escapeVCard(c.profession)}`);
  }
  // Ehepartner / Partner über Outlook-kompatibles X-MS-SPOUSE-Feld ausgeben
  if (c.spouseName) {
    lines.push(`X-MS-SPOUSE${utf8Param}:${escapeVCard(c.spouseName)}`);
  }

  // Alle E-Mail-Adressen anhängen; erste Adresse explizit als PREF (Standard-E-Mail) markieren
  c.emails.forEach((e, idx) => {
    const isPref = idx === 0;
    // Versionsspezifisches Parameterformat für EMAIL wählen
    if (version === '2.1') {
      lines.push(`EMAIL;${isPref ? 'PREF;' : ''}INTERNET:${escapeVCard(e.address)}`);
    } else {
      lines.push(`EMAIL;TYPE=${isPref ? 'PREF,' : ''}INTERNET:${escapeVCard(e.address)}`);
    }
  });

  // Alle Telefonnummern mit passendem vCard-Typ-Tag schreiben
  for (const p of c.phones) {
    // vCard 2.1 erwartet unbenannte Parameter wie TEL;CELL statt TEL;TYPE=...
    if (version === '2.1') {
      const tag = p.type === 'mobile' ? 'CELL' : p.type === 'home' ? 'HOME;VOICE' : 'WORK;VOICE';
      lines.push(`TEL;${tag}:${escapeVCard(p.number)}`);
    } else if (version === '4.0') {
      // vCard 4.0 verwendet kleingeschriebene TYPE-Werte nach RFC 6350
      const tag = p.type === 'mobile' ? 'cell' : p.type === 'home' ? 'home,voice' : 'work,voice';
      lines.push(`TEL;TYPE=${tag}:${escapeVCard(p.number)}`);
    } else {
      // vCard 3.0 unterscheidet zusätzlich generische VOICE-Nummern (other)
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

  // Adressen typgenau (HOME / WORK / POSTAL) und mit optionalem CHARSET=UTF-8 schreiben
  for (const a of c.addresses) {
    const typeTag = a.type === 'home' ? 'HOME' : a.type === 'other' ? 'POSTAL' : 'WORK';
    const prefix = version === '2.1' ? `ADR;${typeTag};CHARSET=UTF-8` : `ADR;TYPE=${typeTag}`;
    lines.push(
      `${prefix}:;;${escapeVCard(a.street ?? '')};${escapeVCard(a.city ?? '')};${escapeVCard(a.state ?? '')};${escapeVCard(a.postalCode ?? '')};${escapeVCard(a.country ?? '')}`,
    );
  }

  // Website ausgeben, falls vorhanden
  if (c.website) {
    lines.push(`URL${utf8Param}:${escapeVCard(c.website)}`);
  }
  // Geburtstag einzeilig und injectionsicher ausgeben
  if (c.birthday) {
    const safeBday = sanitizeSingleLineVCardField(c.birthday);
    // Nur nicht-leeren bereinigten Wert übernehmen (vCard 4.0 erwartet kompaktes YYYYMMDD ohne Bindestriche)
    if (safeBday) {
      lines.push(`BDAY:${version === '4.0' ? safeBday.replace(/-/g, '') : safeBday}`);
    }
  }
  // Notizen ausgeben, sofern hinterlegt
  if (c.notes) {
    lines.push(`NOTE${utf8Param}:${escapeVCard(c.notes)}`);
  }
  // Kategorien mit Escape-Funktion je Tag kommagetrennt schreiben
  if (c.categories.length > 0) {
    lines.push(`CATEGORIES${utf8Param}:${c.categories.map(escapeVCard).join(',')}`);
  }
  // Profilfoto (URI oder Base64) strikt von Zeilenumbrüchen bereinigen
  if (c.photoUrl) {
    const safeUrl = sanitizeSingleLineVCardField(c.photoUrl);
    // Nur gültige nicht-leere URL einbinden; vCard 4.0 schreibt PHOTO direkt ohne VALUE=URI
    if (safeUrl) {
      if (version === '4.0') {
        lines.push(`PHOTO:${safeUrl}`);
      } else {
        lines.push(`PHOTO;VALUE=URI:${safeUrl}`);
      }
    }
  } else if (c.photoBase64) {
    // Alternativ eingebettete Data-URI-Fotos auf zulässiges Base64-Bildformat prüfen
    const safePhoto = sanitizeSingleLineVCardField(c.photoBase64);
    const match = safePhoto.match(/^data:image\/([a-z0-9]+);base64,([A-Za-z0-9+/=]+)$/i);
    // Nur wohlgeformte Bild-Data-URIs ausgeben; vCard 4.0 nutzt die vollständige Data-URI
    if (match) {
      const fmt = match[1].toUpperCase();
      if (version === '4.0') {
        lines.push(`PHOTO:${safePhoto}`);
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
 * @param contacts Liste der zu exportierenden Kontakte.
 * @param version Ziel-vCard-Version (Standard: `'3.0'`).
 * @returns Komplette Multi-vCard als String.
 */
export function contactsToVCard(contacts: Contact[], version: VCardVersion = '3.0'): string {
  // Jeden Kontakt in einen vCard-Block überführen und mit CRLF verketten
  return contacts.map((c) => buildSingleVCard(c, version)).join('\r\n');
}

/**
 * Bereinigt einen Anzeigenamen in einen gültigen, plattformübergreifend sicheren Dateinamen.
 * @param raw Roher Basisname.
 * @returns Bereinigter Dateiname ohne Sonder- oder Steuerzeichen.
 */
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
 * @param contacts Kontakte für den Export.
 * @param version Ziel-vCard-Version.
 * @param naming Dateinamenschema innerhalb des ZIP-Archivs.
 * @returns Binäres ZIP-Archiv als `Uint8Array`.
 */
export async function contactsToIndividualVCardZip(
  contacts: Contact[],
  version: VCardVersion = '3.0',
  naming: 'fullname' | 'lastname_first' | 'company_name' = 'fullname',
): Promise<Uint8Array> {
  const zip = new JSZip();
  const usedNames = new Map<string, number>();

  // Jeden Kontakt eindeutig benennen und als eigene .vcf-Datei im Archiv ablegen
  for (const c of contacts) {
    let base = '';
    // Basis-Dateinamen entsprechend dem vom Nutzer gewählten Namensschema zusammensetzen
    if (naming === 'lastname_first') {
      base = [c.lastName, c.firstName].filter(Boolean).join('_') || c.displayName;
    } else if (naming === 'company_name') {
      base = [c.company, c.displayName].filter(Boolean).join('_') || c.displayName;
    } else {
      base = c.displayName;
    }

    const clean = sanitizeFileName(base) || 'Kontakt';
    // Gleichnamige Dateien hochzählen (z. B. Max_Mustermann_2.vcf), um Überschreiben im ZIP zu verhindern
    const count = (usedNames.get(clean.toLowerCase()) ?? 0) + 1;
    usedNames.set(clean.toLowerCase(), count);
    const fileName = count === 1 ? `${clean}.vcf` : `${clean}_${count}.vcf`;

    zip.file(fileName, buildSingleVCard(c, version));
  }

  return zip.generateAsync({ type: 'uint8array' });
}

/**
 * Maskiert eine einzelne CSV-Zelle gemäß RFC 4180, sobald Trennzeichen oder Zeilenumbrüche vorkommen.
 * @param val Zellinhalt.
 * @returns CSV-konform maskierte Zelle.
 */
function escapeCsvCell(val: string): string {
  // Werte mit Anführungszeichen, Trennzeichen oder Zeilenumbrüchen in doppelte Quotes einschließen
  if (/[",;\r\n]/.test(val)) {
    return `"${val.replace(/"/g, '""')}"`;
  }
  return val;
}

/**
 * Erzeugt eine Outlook-kompatible CSV-Datei (UTF-8 mit BOM).
 * @param contacts Liste der Kontakte.
 * @returns Fertiger CSV-Text mit UTF-8-BOM für Outlook Desktop.
 */
export function contactsToOutlookCsv(contacts: Contact[]): string {
  const headers = [
    'Title',
    'First Name',
    'Middle Name',
    'Last Name',
    'Nickname',
    'Company',
    'Department',
    'Job Title',
    'Profession',
    'Office Location',
    'Spouse',
    'E-mail Address',
    'E-mail 2 Address',
    'E-mail 3 Address',
    'Mobile Phone',
    'Business Phone',
    'Home Phone',
    'Business Street',
    'Business Postal Code',
    'Business City',
    'Business State',
    'Business Country/Region',
    'Home Street',
    'Home Postal Code',
    'Home City',
    'Home State',
    'Home Country/Region',
    'Web Page',
    'Birthday',
    'Categories',
    'Notes',
  ];

  // Jeden Kontakt auf die festen Outlook-CSV-Spalten abbilden
  const rows = contacts.map((c) => {
    // Passende Telefonnummern je Typ sowie Geschäfts-/Sonstige- und Privatadresse heraussuchen
    const mobile = c.phones.find((p) => p.type === 'mobile')?.number ?? '';
    const business = c.phones.find((p) => p.type === 'business')?.number ?? '';
    const home = c.phones.find((p) => p.type === 'home')?.number ?? '';
    const bizAddr =
      c.addresses.find((a) => a.type === 'business') ??
      c.addresses.find((a) => a.type === 'other');
    const homeAddr = c.addresses.find((a) => a.type === 'home');

    // Alle Spaltenwerte der Zeile RFC-4180-konform maskieren und mit Komma verketten
    return [
      c.title ?? '',
      c.firstName,
      c.middleName ?? '',
      c.lastName,
      c.nickName ?? '',
      c.company ?? '',
      c.department ?? '',
      c.jobTitle ?? '',
      c.profession ?? '',
      c.officeLocation ?? '',
      c.spouseName ?? '',
      c.emails[0]?.address ?? '',
      c.emails[1]?.address ?? '',
      c.emails[2]?.address ?? '',
      mobile,
      business,
      home,
      bizAddr?.street ?? '',
      bizAddr?.postalCode ?? '',
      bizAddr?.city ?? '',
      bizAddr?.state ?? '',
      bizAddr?.country ?? '',
      homeAddr?.street ?? '',
      homeAddr?.postalCode ?? '',
      homeAddr?.city ?? '',
      homeAddr?.state ?? '',
      homeAddr?.country ?? '',
      c.website ?? '',
      c.birthday ?? '',
      c.categories.join(';'),
      c.notes ?? '',
    ]
      .map(escapeCsvCell)
      .join(',');
  });

  // UTF-8 BOM voranstellen, damit deutsches Excel/Outlook Umlaute beim Öffnen fehlerfrei erkennt
  return '\uFEFF' + [headers.join(','), ...rows].join('\r\n');
}

/**
 * Erzeugt eine Google-Kontakte-kompatible CSV-Datei.
 * @param contacts Liste der Kontakte.
 * @returns CSV-Text im Google-Contacts-Schema.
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

  // Übersetzt interne Telefontypen in die englischen Google-Contacts-Bezeichner
  const phoneLabel = (t?: Contact['phones'][number]['type']) =>
    t === 'mobile' ? 'Mobile' : t === 'home' ? 'Home' : 'Work';

  // Jeden Kontakt in das Google-Contacts-Format umsetzen
  const rows = contacts.map((c) => {
    const addr = c.addresses[0];
    // Spaltenwerte in fester Google-CSV-Reihenfolge maskieren und verbinden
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
 * @param contacts Liste der Kontakte.
 * @returns Binäre `.xlsx`-Datei als `Uint8Array`.
 */
export function contactsToExcelBuffer(contacts: Contact[]): Uint8Array {
  // Kontakte in deutschsprachige Spaltenobjekte für die Excel-Ausgabe umwandeln
  const data = contacts.map((c) => {
    // Primäre Rufnummer je Kategorie sowie Geschäfts-/Sonstige- und Privatadresse für die Tabellenzeile wählen
    const mobile = c.phones.find((p) => p.type === 'mobile')?.number ?? '';
    const business = c.phones.find((p) => p.type === 'business')?.number ?? '';
    const home = c.phones.find((p) => p.type === 'home')?.number ?? '';
    const bizAddr =
      c.addresses.find((a) => a.type === 'business') ??
      c.addresses.find((a) => a.type === 'other');
    const homeAddr = c.addresses.find((a) => a.type === 'home');
    return {
      Anrede: c.title ?? '',
      Vorname: c.firstName,
      Zweitname: c.middleName ?? '',
      Nachname: c.lastName,
      Spitzname: c.nickName ?? '',
      Firma: c.company ?? '',
      Abteilung: c.department ?? '',
      Position: c.jobTitle ?? '',
      'Beruf / Beschäftigung': c.profession ?? '',
      'Büro / Standort': c.officeLocation ?? '',
      'Ehepartner / Partner': c.spouseName ?? '',
      'E-Mail': c.emails[0]?.address ?? '',
      'E-Mail 2': c.emails[1]?.address ?? '',
      'E-Mail 3': c.emails[2]?.address ?? '',
      Mobil: mobile,
      'Telefon Geschäftlich': business,
      'Telefon Privat': home,
      Straße: bizAddr?.street ?? '',
      PLZ: bizAddr?.postalCode ?? '',
      Stadt: bizAddr?.city ?? '',
      Bundesland: bizAddr?.state ?? '',
      Land: bizAddr?.country ?? '',
      'Privatstraße': homeAddr?.street ?? '',
      'PLZ privat': homeAddr?.postalCode ?? '',
      'Ort privat': homeAddr?.city ?? '',
      'Bundesland privat': homeAddr?.state ?? '',
      'Land privat': homeAddr?.country ?? '',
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
 * Kodiert einen UTF-8-String plattformunabhängig (Browser & Node) in Base64 für RFC-2849-LDIF.
 * @param value Zu kodierender Text.
 * @returns Base64-Zeichenkette.
 */
function encodeUtf8Base64(value: string): string {
  const bytes = new TextEncoder().encode(value);
  let binary = '';
  // Bytes zeichenweise für btoa aufbauen
  for (let i = 0; i < bytes.length; i++) {
    binary += String.fromCharCode(bytes[i]);
  }
  return btoa(binary);
}

/**
 * Formatiert ein LDIF-Attribut injectionsicher und RFC-2849-konform:
 * Rohe Zeilenumbrüche werden entfernt, und Werte mit Nicht-ASCII-Zeichen (z. B. Umlaute),
 * Steuerzeichen oder unsicheren Startzeichen (`:`, `<`, Leerzeichen) werden mit `attr:: <base64>` kodiert.
 * @param attr LDIF-Attributname (z. B. `cn`, `mail`, `dn`).
 * @param rawValue Roher Attributwert.
 * @returns Sichere LDIF-Attributzeile ohne Injection-Möglichkeit.
 */
function formatLdifAttr(attr: string, rawValue: string): string {
  // Zeilenumbrüche und Steuerzeichen normalisieren, damit niemals neue LDIF-Zeilen injiziert werden
  const sanitized = rawValue.replace(/[\r\n]+/g, ' ').replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '');
  const needsBase64 =
    /[^\x20-\x7e]/.test(sanitized) ||
    sanitized.startsWith(' ') ||
    sanitized.startsWith(':') ||
    sanitized.startsWith('<');
  // Bei Sonder-/Nicht-ASCII-Zeichen doppelten Doppelpunkt (attr:: base64) gemäß RFC 2849 verwenden
  if (needsBase64) {
    return `${attr}:: ${encodeUtf8Base64(sanitized)}`;
  }
  return `${attr}: ${sanitized}`;
}

/**
 * Maskiert Sonderzeichen in einem LDIF-Distinguished-Name-Wert und entfernt Zeilenumbrüche.
 * @param raw Roher DN-Bestandteil (z. B. Name oder Mail).
 * @returns Bereinigter DN-Wert.
 */
function sanitizeDnComponent(raw: string): string {
  return raw
    .replace(/[\r\n\x00-\x1f]+/g, ' ')
    .replace(/([,=+<>#;\\"])/g, '\\$1')
    .trim();
}

/**
 * Erzeugt eine Thunderbird LDIF-Datei (.ldif) nach RFC 2849 inklusive Injection-Schutz
 * und Base64-Kodierung für Umlaute/Nicht-ASCII-Werte.
 * @param contacts Liste der Kontakte.
 * @returns Fertiger LDIF-Exporttext.
 */
export function contactsToLdif(contacts: Contact[]): string {
  // Jeden Kontakt als separaten LDIF-Verzeichniseintrag mit Pflicht-Objectclasses erzeugen
  return contacts
    .map((c, idx) => {
      const uid = c.emails[0]?.address || `kontakt_${idx + 1}`;
      const dnValue = `cn=${sanitizeDnComponent(c.displayName)},mail=${sanitizeDnComponent(uid)}`;
      const lines = [
        formatLdifAttr('dn', dnValue),
        'objectclass: top',
        'objectclass: person',
        'objectclass: organizationalPerson',
        'objectclass: inetOrgPerson',
        'objectclass: mozillaAbPersonAlpha',
        formatLdifAttr('cn', c.displayName),
      ];
      // Optionale Personen- und E-Mail-Attribute nur bei vorhandenem Wert ergänzen
      if (c.firstName) lines.push(formatLdifAttr('givenName', c.firstName));
      if (c.lastName) lines.push(formatLdifAttr('sn', c.lastName));
      if (c.emails[0]) lines.push(formatLdifAttr('mail', c.emails[0].address));
      if (c.emails[1]) lines.push(formatLdifAttr('mozillaSecondEmail', c.emails[1].address));
      // Erste Telefonnummer je Kategorie heraussuchen und als LDIF-Attribut schreiben
      const mobile = c.phones.find((p) => p.type === 'mobile')?.number;
      const biz = c.phones.find((p) => p.type === 'business')?.number;
      const home = c.phones.find((p) => p.type === 'home')?.number;
      if (mobile) lines.push(formatLdifAttr('mobile', mobile));
      if (biz) lines.push(formatLdifAttr('telephoneNumber', biz));
      if (home) lines.push(formatLdifAttr('homePhone', home));
      // Organisations-, Adress- und Zusatzattribute nur bei Belegung schreiben
      if (c.company) lines.push(formatLdifAttr('o', c.company));
      if (c.department) lines.push(formatLdifAttr('ou', c.department));
      if (c.jobTitle) lines.push(formatLdifAttr('title', c.jobTitle));
      const addr = c.addresses[0];
      if (addr?.street) lines.push(formatLdifAttr('street', addr.street));
      if (addr?.postalCode) lines.push(formatLdifAttr('postalCode', addr.postalCode));
      if (addr?.city) lines.push(formatLdifAttr('l', addr.city));
      if (addr?.country) lines.push(formatLdifAttr('c', addr.country));
      if (c.website) lines.push(formatLdifAttr('mozillaWorkUrl', c.website));
      if (c.notes) lines.push(formatLdifAttr('description', c.notes));
      return lines.join('\n');
    })
    .join('\n\n');
}

/**
 * Maskiert HTML-Sonderzeichen für den druckbaren PDF-Export.
 * @param raw Roher Text.
 * @returns HTML-sicher maskierter String.
 */
function escapeHtml(raw: string): string {
  return raw
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/**
 * Erzeugt ein druckfertiges HTML-Dokument für den PDF-Export.
 * @param contacts Kontakte für die Drucktabelle.
 * @param title Dokumenttitel im Druckkopf.
 * @returns Vollständiges HTML5-Dokument mit Druck-Stylesheet.
 */
export function contactsToPrintableHtml(
  contacts: Contact[],
  title = 'Kontakt-Import — Kontaktliste',
): string {
  // Jeden Kontakt als sichere HTML-Tabellenzeile rendern (E-Mails/Telefone/Adresse einzeln maskiert)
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
 * @param contact Normalisierter interner Kontakt.
 * @param extraCategories Zusätzliche Sammelkategorien aus dem Export-Dialog.
 * @returns Bereinigtes Payload-Objekt ohne `undefined`-Felder.
 */
export function toGraphContactPayload(
  contact: Contact,
  extraCategories: string[] = [],
): Record<string, unknown> {
  // Kontakt- und Zusatzkategorien trimmen, leere Tags entfernen und deduplizieren
  const categories = Array.from(
    new Set([...contact.categories, ...extraCategories].map((c) => c.trim()).filter(Boolean)),
  );

  // Alle Mobil-, Geschäfts- und Privatnummern nach Typ sortiert einsammeln
  const allMobiles = contact.phones
    .filter((p) => p.type === 'mobile')
    .map((p) => p.number);
  const rawBusiness = contact.phones
    .filter((p) => p.type === 'business' || p.type === 'other')
    .map((p) => p.number);
  const rawHome = contact.phones
    .filter((p) => p.type === 'home')
    .map((p) => p.number);

  // Erste Mobilnummer belegt das primäre mobilePhone-Feld, weitere wandern in freie Graph-Slots
  const mobilePhone = allMobiles[0];
  const businessPhones = rawBusiness.slice(0, 2);
  const homePhones = rawHome.slice(0, 2);
  const overflowPhones: string[] = [...rawBusiness.slice(2), ...rawHome.slice(2)];

  // Zusätzliche Mobilnummern verlustfrei in freie Privat-/Geschäfts-Slots (max. 2 je Liste) oder Notizen einordnen
  for (const extraMobile of allMobiles.slice(1)) {
    // Freien Platz zuerst im Privat-Array nutzen, danach im Geschäfts-Array, sonst in den Überlauf aufnehmen
    if (homePhones.length < 2) {
      homePhones.push(extraMobile);
    } else if (businessPhones.length < 2) {
      businessPhones.push(extraMobile);
    } else {
      overflowPhones.push(extraMobile);
    }
  }

  // Überzählige E-Mail-Adressen ab der 4. Adresse sichern, da Microsoft Graph maximal 3 speichert
  const overflowEmails = contact.emails.slice(3).map((e) => e.address);

  // Vorhandene Notizen um nicht direkt in Graph abbildbare Überlauf-Nummern und -Adressen ergänzen
  const noteLines: string[] = [];
  // Bestehenden Notiztext als erste Zeile beibehalten
  if (contact.notes) {
    noteLines.push(contact.notes);
  }
  // Zusätzliche Rufnummern oberhalb der Graph-Slotgrenzen anhängen
  if (overflowPhones.length > 0) {
    noteLines.push(`Weitere Rufnummern: ${overflowPhones.join(', ')}`);
  }
  // Zusätzliche E-Mail-Adressen ab der 4. Adresse in den Notizen sichern
  if (overflowEmails.length > 0) {
    noteLines.push(`Weitere E-Mail-Adressen: ${overflowEmails.join(', ')}`);
  }
  const personalNotes = noteLines.length > 0 ? noteLines.join('\n') : undefined;

  // Erste Adresse pro Adresstyp auswählen
  const businessAddress = contact.addresses.find((a) => a.type === 'business');
  const homeAddress = contact.addresses.find((a) => a.type === 'home');
  const otherAddress = contact.addresses.find((a) => a.type === 'other');

  // Hilfsfunktion zur Umwandlung einer internen Adresse in das Microsoft-Graph-Adressschema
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

  // Vollständigen Namen ("Vorname Nachname") explizit bilden, damit Outlook ihn sofort in der Kontaktliste anzeigt
  const fullDisplayName =
    [contact.firstName, contact.middleName, contact.lastName]
      .map((part) => part?.trim())
      .filter(Boolean)
      .join(' ') || contact.displayName;

  const payload: Record<string, unknown> = {
    title: contact.title || undefined,
    givenName: contact.firstName || undefined,
    middleName: contact.middleName || undefined,
    surname: contact.lastName || undefined,
    nickName: contact.nickName || undefined,
    displayName: fullDisplayName,
    fileAs: fullDisplayName,
    companyName: contact.company || undefined,
    department: contact.department || undefined,
    jobTitle: contact.jobTitle || undefined,
    profession: contact.profession || undefined,
    officeLocation: contact.officeLocation || undefined,
    spouseName: contact.spouseName || undefined,
    // Maximal 3 E-Mail-Adressen an Microsoft Graph übergeben (API-Limit); weitere stehen in personalNotes
    emailAddresses: contact.emails.slice(0, 3).map((e) => ({
      address: e.address,
      name: e.name || fullDisplayName,
    })),
    mobilePhone: mobilePhone || undefined,
    businessPhones,
    homePhones,
    businessAddress: formatAddr(businessAddress),
    homeAddress: formatAddr(homeAddress),
    otherAddress: formatAddr(otherAddress),
    businessHomePage: contact.website || undefined,
    birthday: contact.birthday ? `${contact.birthday}T00:00:00Z` : undefined,
    personalNotes,
    categories,
  };

  // Unbelegte Felder (`undefined`) herausfiltern, um saubere JSON-Payloads an Graph/COM zu senden
  return Object.fromEntries(Object.entries(payload).filter(([, v]) => v !== undefined));
}
