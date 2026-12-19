/**
 * @file shared.test.ts
 * @description Umfassende Unit- und Regressionstests für das Kernpaket `@kontakt-import/shared`.
 *
 * Zweck & Architektur:
 * Diese Testdatei sichert sämtliche gemeinsam genutzten Kernfunktionen ab, auf denen sowohl
 * die Electron-Desktop-App (`apps/desktop`) als auch das Express-Backend (`apps/backend`) aufbauen:
 * - Normalisierung (`normalize.ts`): Namen, Telefonnummern, Kalender-/Excel-Geburtstage, E-Mail-Sicherheit
 * - Encoding-Reparatur (`encoding.ts`): UTF-8-Mojibake, doppeltes NBSP, Windows-1252-Umlaute
 * - Tabellen- & Abkürzungs-Erkennung (`tableInspector.ts`): Multi-Personen-Zeilen, strikte Blacklists
 * - Kontaktparser (`parsers.ts`): CSV, Google-CSV, vCard 2.1/3.0/4.0, MECARD, LDIF, EML, XML, RTF, HTML, Heuristik
 * - Duplikaterkennung, Smart-Merge & Exporter (`dedupe.ts`, `merge.ts`, `exporters.ts`)
 *
 * Wichtigkeit:
 * Da alle Parser und Sicherheitsfilter hier deterministisch geprüft werden, verhindern diese Tests
 * Datenverlust, Fehlzuordnungen (z. B. IBAN als Telefonnummer) und Injection-Lücken bei künftigen Änderungen.
 */

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import {
  buildContactsFromTable,
  classifyFile,
  cleanUrlCell,
  contactsToExcelBuffer,
  contactsToGoogleCsv,
  contactsToIndividualVCardZip,
  contactsToLdif,
  contactsToOutlookCsv,
  contactsToPrintableHtml,
  contactsToVCard,
  decodeTextBuffer,
  detectDuplicates,
  extractEmailsFromCell,
  extractPhonesFromCell,
  groupContactsByCompany,
  inspectRawSheets,
  inspectTabularBuffer,
  isJunkContact,
  isValidEmail,
  mergeContactWithOutlook,
  normalizeBirthday,
  normalizeContact,
  normalizePhone,
  parseCsvText,
  parseEmlText,
  parseLdifText,
  parseMeCardText,
  parseUnstructuredTextHeuristic,
  parseVCardText,
  parseXmlContacts,
  phoneComparisonKey,
  repairMojibake,
  splitCombinedPlzCity,
  splitFullName,
  stripHtmlToText,
  stripRtfToText,
  suggestColumnMapping,
  toGraphContactPayload,
} from './index.js';

// Testgruppe für Basis-Normalisierung (Namen, Telefonnummern, Geburtstage, Junk-Erkennung)
describe('normalize utilities', () => {
  // Prüft die Aufteilung vollständiger Namen inkl. Titel und Komma-Schreibweise ("Nachname, Vorname Zweitname")
  it('splits full names with honorifics and comma format', () => {
    expect(splitFullName('Dr. Max Mustermann')).toEqual({
      title: 'Dr.',
      firstName: 'Max',
      lastName: 'Mustermann',
    });
    expect(splitFullName('Müller, Anna Maria')).toEqual({
      title: undefined,
      firstName: 'Anna',
      middleName: 'Maria',
      lastName: 'Müller',
    });
  });

  // Prüft deutsche Telefon-Normalisierung (inkl. Standard-Ländervorwahl) sowie gängige Datumsformate
  it('normalizes German phone numbers with optional defaultCountryCode and birthdays', () => {
    expect(normalizePhone('0049 (170) / 1234567')).toBe('+49 170 1234567');
    expect(normalizePhone('0170 1234567', '+49')).toBe('+49 170 1234567');
    expect(normalizeBirthday('15.04.1988')).toBe('1988-04-15');
    expect(normalizeBirthday('19900201')).toBe('1990-02-01');
  });

  // Stellt sicher, dass unvollständige Datensätze ohne Kontaktdaten zuverlässig als "Junk" markiert werden
  it('detects junk contacts lacking reachable info or names', () => {
    const valid = normalizeContact(
      { firstName: 'Max', lastName: 'Mustermann', emails: [{ address: 'max@example.de' }] },
      'test.csv',
    );
    const junk = normalizeContact({ firstName: 'Unbekannt' }, 'test.csv');
    expect(isJunkContact(valid)).toBe(false);
    expect(isJunkContact(junk)).toBe(true);
  });
});

// Testgruppe für Zeichensatz-Reparatur (`encoding.ts`) und automatische Tabellenerkennung (`tableInspector.ts`)
describe('encoding repair & table inspector', () => {
  // Prüft, dass fehlkodiertes UTF-8 (Mojibake) und echte Windows-1252-Bytepuffer korrekt repariert werden
  it('repairs UTF-8 mojibake and Windows-1252 umlaut buffers', () => {
    expect(repairMojibake('MÃ¼ller StraÃŸe 5')).toEqual({
      text: 'Müller Straße 5',
      repaired: true,
    });

    // Windows-1252-Bytes für "Müller;München" (0xFC entspricht 'ü')
    const bytes = new Uint8Array([
      0x4d, 0xfc, 0x6c, 0x6c, 0x65, 0x72, 0x3b, 0x4d, 0xfc, 0x6e, 0x63, 0x68, 0x65, 0x6e,
    ]);
    const decoded = decodeTextBuffer(bytes);
    expect(decoded.encoding).toBe('windows-1252');
    expect(decoded.repaired).toBe(true);
    expect(decoded.text).toBe('Müller;München');
  });

  // Prüft den Import einer CSV ohne Kopfzeile über reine Beispielwert-Heuristik (`hasHeaderRow = false`)
  it('inspects headerless CSV and infers columns automatically', () => {
    const csv = [
      'Anna Weber,anna@nordwind.de,+49 170 4455661,Nordwind GmbH',
      'Markus Hoffmann,m.hoffmann@muster.de,0171 9988223,Muster AG',
    ].join('\n');
    const bytes = new TextEncoder().encode(csv);
    const inspection = inspectTabularBuffer(bytes, 'ohne_kopfzeile.csv');

    expect(inspection.fileKind).toBe('csv');
    expect(inspection.sheets).toHaveLength(1);

    const rows = inspection.sheets[0].rows;
    const mapping = suggestColumnMapping([], rows, false);
    expect(Object.values(mapping)).toContain('email');
    expect(Object.values(mapping)).toContain('fullName');
    expect(Object.values(mapping)).toContain('company');

    const built = buildContactsFromTable(rows, mapping, false, 'ohne_kopfzeile.csv', '+49');
    expect(built).toHaveLength(2);
    expect(built[0].emails[0].address).toBe('anna@nordwind.de');
    expect(built[1].phones[0].number).toBe('+49 171 9988223');
  });
});

// Testgruppe für sämtliche Struktur- und Dokumenten-Parser sowie die Multi-Personen-Zuordnung
describe('parsers (CSV, Google, vCard, MECARD QR, LDIF)', () => {
  // Prüft die hybride Dateiklassifizierung (`structured` vs. `image` vs. `unstructured`)
  it('classifies files for hybrid processing', () => {
    expect(classifyFile('liste.xlsx')).toBe('structured');
    expect(classifyFile('kontakte.csv')).toBe('structured');
    expect(classifyFile('thunderbird.ldif')).toBe('structured');
    expect(classifyFile('visitenkarte.jpg')).toBe('image');
    expect(classifyFile('auszug.pdf')).toBe('unstructured');
    expect(classifyFile('liste.docx')).toBe('unstructured');
  });

  // Prüft deutsches Semikolon-CSV und englische Google-Contacts-CSV-Kopfzeilen
  it('parses German semicolon CSV and Google Contacts CSV headers', () => {
    const csv = [
      'Vorname;Nachname;Firma;Position;E-Mail;Mobil;Straße;PLZ;Stadt;Geburtstag;Kategorien',
      'Anna;Schmidt;Acme GmbH;CTO;anna@acme.de;0170 1234567;Hauptstr. 12;10115;Berlin;12.05.1985;Messe 2026;VIP',
    ].join('\n');

    const contacts = parseCsvText(csv, 'test.csv');
    expect(contacts).toHaveLength(1);
    expect(contacts[0].firstName).toBe('Anna');
    expect(contacts[0].emails[0].address).toBe('anna@acme.de');

    const googleCsv = [
      'Given Name,Family Name,Organization 1 - Name,Organization 1 - Title,E-mail 1 - Value,Phone 1 - Value',
      'Lukas,Bauer,Alpen AG,CEO,lukas@alpen.at,+43 664 112233',
    ].join('\n');
    const gContacts = parseCsvText(googleCsv, 'google.csv');
    expect(gContacts).toHaveLength(1);
    expect(gContacts[0].company).toBe('Alpen AG');
    expect(gContacts[0].jobTitle).toBe('CEO');
    expect(gContacts[0].emails[0].address).toBe('lukas@alpen.at');
  });

  // Prüft vCard-Import inkl. PHOTO-URI und den Export-Roundtrip über vCard 2.1, 3.0 und 4.0
  it('parses multi-vCard with PHOTO and round-trips across vCard 2.1, 3.0 and 4.0', () => {
    const vcf = [
      'BEGIN:VCARD',
      'VERSION:3.0',
      'N:Weber;Lukas;;;',
      'FN:Lukas Weber',
      'ORG:Nordic Tech AG;Vertrieb',
      'EMAIL;TYPE=INTERNET:lukas@nordic.de',
      'TEL;TYPE=CELL:+49 171 999888',
      'BDAY:1992-08-20',
      'PHOTO;VALUE=URI:https://example.com/lukas.jpg',
      'END:VCARD',
    ].join('\r\n');

    const parsed = parseVCardText(vcf, 'cards.vcf');
    expect(parsed).toHaveLength(1);
    expect(parsed[0].photoUrl).toBe('https://example.com/lukas.jpg');

    expect(contactsToVCard(parsed, '2.1')).toContain('VERSION:2.1');
    expect(contactsToVCard(parsed, '3.0')).toContain('PHOTO;VALUE=URI:https://example.com/lukas.jpg');
    expect(contactsToVCard(parsed, '4.0')).toContain('BDAY:19920820');
  });

  // Prüft MECARD-QR-Daten und Thunderbird-LDIF-Import/-Export
  it('parses MECARD QR payloads and Thunderbird LDIF files', () => {
    const mecard = parseMeCardText(
      'MECARD:N:Klein,Sabine;ORG:MediaLab GmbH;TEL:+49170112233;EMAIL:sabine@medialab.de;URL:https://medialab.de;;',
      'qr.png',
    );
    expect(mecard).toHaveLength(1);
    expect(mecard[0].firstName).toBe('Sabine');
    expect(mecard[0].lastName).toBe('Klein');
    expect(mecard[0].company).toBe('MediaLab GmbH');

    const ldif = [
      'dn: cn=Karl Heinz,mail=karl@example.de',
      'givenName: Karl',
      'sn: Heinz',
      'cn: Karl Heinz',
      'mail: karl@example.de',
      'mobile: +49 175 111222',
      'o: Heinz Bau GmbH',
    ].join('\n');
    const parsedLdif = parseLdifText(ldif, 'thunderbird.ldif');
    expect(parsedLdif).toHaveLength(1);
    expect(parsedLdif[0].company).toBe('Heinz Bau GmbH');
    expect(contactsToLdif(parsedLdif)).toContain('mail: karl@example.de');
  });

  // Prüft die heuristische Erkennung klassischer deutscher E-Mail-Signaturen
  it('extracts email signature heuristically', () => {
    const sig = `
      Julia Becker
      Leiterin Einkauf
      Musterwerk GmbH
      Bahnhofstraße 8
      80335 München
      Tel: +49 89 123456
      Mobil: 0172 9876543
      julia.becker@musterwerk.de
      https://musterwerk.de
    `;
    const contacts = parseUnstructuredTextHeuristic(sig, 'Zwischenablage');
    expect(contacts).toHaveLength(1);
    expect(contacts[0].firstName).toBe('Julia');
    expect(contacts[0].company).toBe('Musterwerk GmbH');
  });

  // Prüft rohe Tabellen (z. B. aus Access `.accdb`), RTF-, XML-, EML- und kompakte Einzeiler-Listen
  it('inspects raw sheets like ACCDB tables and parses RTF, XML, EML, and compact lists', () => {
    const accdbInspection = inspectRawSheets(
      'kunden.accdb',
      [
        {
          name: 'Kundenliste',
          rows: [
            ['Kontaktperson', 'Firmenname', 'Mailadresse', 'Handynummer', 'Anschrift'],
            ['Lukas Meyer', 'Meyer Technik GmbH', 'lukas@meyer-technik.de', '0171 554433', 'Hauptstr. 12'],
          ],
        },
      ],
      'accdb',
    );
    expect(accdbInspection.fileKind).toBe('accdb');
    expect(accdbInspection.sheets[0].suggestedMapping[0]).toBe('fullName');
    expect(accdbInspection.sheets[0].suggestedMapping[1]).toBe('company');
    expect(accdbInspection.sheets[0].suggestedMapping[2]).toBe('email');

    const rtf =
      "{\\rtf1\\ansi{\\fonttbl{\\f0 Arial;}}Hans M\\'fcller\\par Gro\\'dfe Stra\\'dfe 4\\par +49 40 778899\\par hans@mueller.de}";
    const rtfPlain = stripRtfToText(rtf);
    expect(rtfPlain).toContain('Müller');
    expect(rtfPlain).toContain('Große');
    const rtfContacts = parseUnstructuredTextHeuristic(rtfPlain, 'brief.rtf');
    expect(rtfContacts).toHaveLength(1);
    expect(rtfContacts[0].lastName).toBe('Müller');

    const xml = `
      <contacts>
        <contact>
          <Vorname>Clara</Vorname>
          <Nachname>Sommer</Nachname>
          <Firma>Sommer Consulting AG</Firma>
          <Email>clara@sommer.de</Email>
          <Telefon>+49 30 998877</Telefon>
        </contact>
      </contacts>
    `;
    const xmlContacts = parseXmlContacts(xml, 'export.xml');
    expect(xmlContacts).toHaveLength(1);
    expect(xmlContacts[0].company).toBe('Sommer Consulting AG');

    const eml = [
      'From: =?UTF-8?Q?Stefan_K=C3=B6nig?= <stefan@koenig.de>',
      'Content-Type: text/plain; charset=utf-8',
      '',
      'Viele Grüße,',
      'Stefan König',
      'König Bau GmbH',
      'Tel: +49 221 665544',
      'stefan@koenig.de',
    ].join('\r\n');
    const emlContacts = parseEmlText(eml, 'anfrage.eml');
    expect(emlContacts).toHaveLength(1);
    expect(emlContacts[0].emails[0].address).toBe('stefan@koenig.de');

    const compactList = [
      'Anna Berger - anna@alpha.de - +49 170 1112233',
      'Bernd Schulz - bernd@beta.de - +49 171 3344556',
      'Carla Hoffmann - carla@gamma.de - +49 172 6677889',
    ].join('\n');
    const listContacts = parseUnstructuredTextHeuristic(compactList, 'liste.txt');
    expect(listContacts).toHaveLength(3);
    // Extrahiert die jeweils erste E-Mail-Adresse je erkanntem Kontakt für den Reihenfolgen-Vergleich
    expect(listContacts.map((c) => c.emails[0]?.address)).toEqual([
      'anna@alpha.de',
      'bernd@beta.de',
      'carla@gamma.de',
    ]);
  });

  // Prüft deutsche Abkürzungen (`Vname`, `Nname`, `geb`, `Beruf`, `Mob`, `Str`+`Hnr`, `Fa`, `KdNr`)
  // sowie die automatische Aufspaltung nummerierter Personen-Spalten (Person 1 / Person 2) in eigene Kontakte
  it('maps German abbreviations and splits numbered multi-person rows (Vname 1/2, geb 1/2, Beruf 1/2) into separate contacts', () => {
    const rows = [
      [
        'Vname 1',
        'Nname 1',
        'geb 1',
        'Beruf 1',
        'Mob 1',
        'Vname 2',
        'Nname 2',
        'geb 2',
        'Beruf 2',
        'Str',
        'Hnr',
        'PLZ',
        'Ort',
        'Fa',
        'KdNr',
      ],
      [
        'Thomas',
        'Bauer',
        '12.03.1980',
        'Architekt',
        '0171 111222',
        'Sabine',
        'Bauer',
        '05.11.1982',
        'Ärztin',
        'Lindenweg',
        '14a',
        '80331',
        'München',
        'Bauer & Partner',
        'K-4711',
      ],
      [
        'Klaus',
        'Richter',
        '01.07.1975',
        'Ingenieur',
        '0172 333444',
        '',
        '',
        '',
        '',
        'Bergstr.',
        '9',
        '50667',
        'Köln',
        'Richter GmbH',
        'K-4712',
      ],
    ];

    const inspection = inspectRawSheets('mandanten.accdb', [{ name: 'Mandanten', rows }], 'accdb');
    const map = inspection.sheets[0].suggestedMapping;
    expect(map[0]).toBe('firstName');
    expect(map[1]).toBe('lastName');
    expect(map[2]).toBe('birthday');
    expect(map[3]).toBe('jobTitle');
    expect(map[4]).toBe('mobile');
    expect(map[5]).toBe('firstName');
    expect(map[6]).toBe('lastName');
    expect(map[7]).toBe('birthday');
    expect(map[8]).toBe('jobTitle');
    expect(map[9]).toBe('street');
    expect(map[10]).toBe('street');
    expect(map[11]).toBe('postalCode');
    expect(map[12]).toBe('city');
    expect(map[13]).toBe('company');
    expect(map[14]).toBe('notes');

    const contacts = buildContactsFromTable(rows, map, true, 'mandanten.accdb');
    expect(contacts).toHaveLength(3);
    expect(contacts[0].firstName).toBe('Thomas');
    expect(contacts[0].birthday).toBe('1980-03-12');
    expect(contacts[0].jobTitle).toBe('Architekt');
    expect(contacts[0].addresses[0]?.street).toBe('Lindenweg 14a');
    expect(contacts[0].company).toBe('Bauer & Partner');
    expect(contacts[0].notes).toContain('KdNr: K-4711');

    expect(contacts[1].firstName).toBe('Sabine');
    expect(contacts[1].lastName).toBe('Bauer');
    expect(contacts[1].birthday).toBe('1982-11-05');
    expect(contacts[1].jobTitle).toBe('Ärztin');
    expect(contacts[1].addresses[0]?.street).toBe('Lindenweg 14a');
    expect(contacts[1].company).toBe('Bauer & Partner');

    expect(contacts[2].firstName).toBe('Klaus');
    expect(contacts[2].addresses[0]?.street).toBe('Bergstr. 9');
  });
});

// Testgruppe für Smart-Merge, Duplikaterkennung, Firmengruppierung, Exporter und strenge Filterung
describe('smart-merge, deduplication, grouping, and exporters', () => {
  // Prüft, dass Smart-Merge bestehende Outlook-Felder bewahrt und neue Infos/Kategorien/Notizen ergänzt
  it('merges incoming contact fields with existing Outlook contact without data loss', () => {
    const incoming = normalizeContact(
      {
        firstName: 'Anna',
        lastName: 'Weber',
        jobTitle: 'CEO',
        emails: [{ address: 'anna.weber@nordwind.de' }, { address: 'anna@privat.de' }],
        phones: [{ number: '+49 40 882210', type: 'business' }],
        notes: 'Messekontakt 2026',
        categories: ['VIP'],
      },
      'messe.xlsx',
    );

    const existing = {
      id: 'outlook-anna',
      displayName: 'Dr. Anna Weber',
      title: 'Dr.',
      givenName: 'Anna',
      surname: 'Weber',
      companyName: 'Nordwind Solutions GmbH',
      emailAddresses: [{ address: 'anna.weber@nordwind.de' }],
      mobilePhone: '+49 170 4455661',
      personalNotes: 'Bestandskundin seit 2024',
      categories: ['Bestand'],
    };

    const { mergedPayload, diffs, previousPayload } = mergeContactWithOutlook(
      incoming,
      existing,
      ['Messe 2026'],
    );

    expect(mergedPayload.companyName).toBe('Nordwind Solutions GmbH');
    expect(mergedPayload.mobilePhone).toBe('+49 170 4455661');
    expect(mergedPayload.jobTitle).toBe('CEO');
    expect((mergedPayload.emailAddresses as Array<{ address: string }>).length).toBe(2);
    expect(mergedPayload.personalNotes).toContain('Bestandskundin seit 2024');
    expect(mergedPayload.personalNotes).toContain('Messekontakt 2026');
    expect(mergedPayload.categories).toEqual(['Bestand', 'VIP', 'Messe 2026']);
    expect(previousPayload.personalNotes).toBe('Bestandskundin seit 2024');
    // Prüft über `.some`, ob das neu hinzugekommene Feld `jobTitle` korrekt als `add` protokolliert wurde
    expect(diffs.some((d) => d.field === 'jobTitle' && d.action === 'add')).toBe(true);
  });

  // Prüft Datei-/Outlook-Duplikaterkennung sowie alle Exportformate (ZIP, Excel, Outlook-CSV, Google-CSV, HTML)
  it('detects duplicates and exports ZIP, Excel, Google CSV, and printable HTML', async () => {
    const csv = [
      'Vorname,Nachname,Firma,E-Mail,Mobil',
      'Max,Mustermann,Alpha GmbH,max@alpha.de,+49 170 111111',
      'Max,Mustermann,Alpha GmbH,max@alpha.de,+49 170 111111',
      'Erika,Muster,Beta AG,erika@beta.de,+49 171 222222',
    ].join('\n');

    const raw = parseCsvText(csv, 'list.csv');
    const result = detectDuplicates(raw, [
      {
        id: 'outlook-1',
        displayName: 'Erika Muster',
        emailAddresses: [{ address: 'erika@beta.de' }],
      },
    ]);

    expect(result[1].duplicate?.source).toBe('file');
    expect(result[2].duplicate?.source).toBe('outlook');

    const grouped = groupContactsByCompany(result);
    // Extrahiert nur die Firmennamen aus den erzeugten Firmengruppen für den Vergleich
    expect(grouped.map((g) => g.company)).toEqual(['Alpha GmbH', 'Beta AG']);

    const graphPayload = toGraphContactPayload(result[2], ['Messe 2026']);
    expect(graphPayload.categories).toContain('Messe 2026');

    expect(contactsToOutlookCsv(result)).toContain('erika@beta.de');
    expect(contactsToGoogleCsv(result)).toContain('E-mail 1 - Value');
    expect(contactsToPrintableHtml(result)).toContain('Erika Muster');

    const xlsxBuf = contactsToExcelBuffer(result);
    expect(xlsxBuf.byteLength).toBeGreaterThan(100);

    const zipBytes = await contactsToIndividualVCardZip(result, '3.0', 'fullname');
    const loadedZip = await JSZip.loadAsync(zipBytes);
    expect(Object.keys(loadedZip.files)).toEqual([
      'Max_Mustermann.vcf',
      'Max_Mustermann_2.vcf',
      'Erika_Muster.vcf',
    ]);
  });

  // Prüft die strenge Blacklist gegen IBAN, BIC, SF-Nr, Verträge, Gebühren und unbekannte Abkürzungen
  it('ignores IBAN, dates, SF-Nr, and unknown abbreviations instead of mapping them to mobile/phone/name', () => {
    const inspection = inspectRawSheets(
      'makler.accdb',
      [
        {
          name: 'Vertraege',
          rows: [
            [
              'Vname 1',
              'Nname 1',
              'geb 1',
              'Mob 1',
              'IBAN',
              'BIC',
              'SF-Nr',
              'Vertragsbeginn',
              'Datum',
              'Fonds-Nr',
              'Gebühr',
              'Kennwort',
              'XYZ-Code',
            ],
            [
              'Sabine',
              'Keller',
              '14.03.1981',
              '0171 5544332',
              'DE89 3704 0044 0532 0130 00',
              'COBADEFFXXX',
              'SF 12',
              '01.01.2024',
              '18.12.2026',
              '987654321',
              '49,90 €',
              'geheim123',
              '47110815',
            ],
          ],
        },
      ],
      'accdb',
    );

    const sheet = inspection.sheets[0];
    expect(sheet.suggestedMapping[0]).toBe('firstName');
    expect(sheet.suggestedMapping[1]).toBe('lastName');
    expect(sheet.suggestedMapping[2]).toBe('birthday');
    expect(sheet.suggestedMapping[3]).toBe('mobile');

    // Durchläuft sämtliche Nicht-Kontakt- und unbekannten Spalten (Index 4–12): jede MUSS 'ignore' sein
    for (let col = 4; col <= 12; col++) {
      expect(sheet.suggestedMapping[col]).toBe('ignore');
    }

    // Selbst wenn eine Spalte gemischte IBAN/Datum-Werte in ein Telefonfeld liefert, werden sie gefiltert
    const filtered = buildContactsFromTable(
      [
        ['Vorname', 'Mobil', 'Telefon'],
        ['Sabine', 'DE89370400440532013000', '01.01.2024'],
        ['Sabine', '0171 5544332', '+49 40 123456'],
      ],
      { 0: 'firstName', 1: 'mobile', 2: 'businessPhone' },
      true,
      'makler.accdb',
    );
    expect(filtered[0].phones).toHaveLength(0);
    expect(filtered[1].phones).toHaveLength(2);
  });
});

// Testgruppe für sämtliche QA-Regressionstests nach den beiden unabhängigen Prüf-Durchläufen
describe('QA regression fixes across shared modules', () => {
  // Prüft echte Kalender-Validierung (inkl. Schaltjahre), Excel-Seriennummern, US-/Kurzdaten und das Verwerfen ungültiger Daten
  it('validates real calendar dates, Excel serials, US short dates, and rejects invalid dates', () => {
    expect(normalizeBirthday('1988/04/15')).toBe('1988-04-15');
    expect(normalizeBirthday('15.04.1988 14:30:00')).toBe('1988-04-15');
    expect(normalizeBirthday('5/14/85')).toBe('1985-05-14');
    expect(normalizeBirthday('14/05/85')).toBe('1985-05-14');
    expect(normalizeBirthday(31181)).toBe('1985-05-14');
    expect(normalizeBirthday('31181')).toBe('1985-05-14');
    expect(normalizeBirthday('2024-02-29')).toBe('2024-02-29');

    // Ungültige Kalendertage (z. B. 30. Februar, Nicht-Schaltjahr, 99.99.9999) müssen verworfen werden
    expect(normalizeBirthday('1990-02-30')).toBeUndefined();
    expect(normalizeBirthday('2023-02-29')).toBeUndefined();
    expect(normalizeBirthday('99.99.9999')).toBeUndefined();
  });

  // Prüft Multi-Recipient-/Header-Injection-Schutz, `(0)`-Bereinigung bei Vorwahlen, Mehrfachtitel & kaputtes JSON
  it('hardens email validation, phone (0) cleanup, multi-honorifics, and broken JSON contact normalization', () => {
    expect(isValidEmail('max@firma.de')).toBe(true);
    expect(isValidEmail('a@b.de, c@d.de')).toBe(false);
    expect(isValidEmail('a@b.de; c@d.de')).toBe(false);
    expect(isValidEmail('Max <a@b.de>')).toBe(false);
    expect(isValidEmail('a@b.de\r\nBcc: evil@x.de')).toBe(false);

    expect(normalizePhone('+49 (0) 30 123456-78')).toBe('+49 30 123456-78');
    expect(phoneComparisonKey('+49 (0) 170 9876543')).toBe(
      phoneComparisonKey('0170 9876543', '+49'),
    );

    expect(splitFullName('Herr Dr. Prof. Max Mustermann')).toEqual({
      title: 'Herr Dr. Prof.',
      firstName: 'Max',
      lastName: 'Mustermann',
    });

    // Fehlerhafte Nicht-Array-/Nicht-String-Typen aus JSON/KI dürfen keinen TypeError werfen
    const safe = normalizeContact(
      {
        firstName: 123 as unknown as string,
        emails: 'anna@beispiel.de' as unknown as Contact['emails'],
        phones: null as unknown as Contact['phones'],
        addresses: [null] as unknown as Contact['addresses'],
        categories: 'Messe 2026' as unknown as string[],
      },
      'kaputt.json',
    );
    expect(safe.firstName).toBe('123');
    expect(safe.emails).toEqual([{ address: 'anna@beispiel.de', name: undefined }]);
    expect(safe.phones).toEqual([]);
    expect(safe.categories).toEqual(['Messe 2026']);
  });

  // Prüft die Reparatur doppelt kodierter geschützter Leerzeichen (NBSP `\u00c2\u00a0`)
  it('repairs double-encoded NBSP bytes cleanly', () => {
    expect(repairMojibake('Max\u00c2\u00a0Mustermann').text).toBe('Max Mustermann');
    expect(repairMojibake('M\u00c3\u00bcller\u00c2\u00a0GmbH').text).toBe('Müller GmbH');
  });

  // Prüft vCard-QP-Dekodierung inkl. Soft-Linebreaks, escape-bewusstes Splitten sowie vCard-/LDIF-Injection-Schutz
  it('parses vCard QP soft-linebreaks, escaped semicolons before splitting, and prevents vCard/LDIF injections', () => {
    const vcf = [
      'BEGIN:VCARD',
      'VERSION:2.1',
      'N;CHARSET=UTF-8;ENCODING=QUOTED-PRINTABLE:M=C3=BCller\\;Jr.;J=C3=BCrgen;=',
      ' ;;',
      'FN;CHARSET=UTF-8;ENCODING=QUOTED-PRINTABLE:J=C3=BCrgen M=C3=BCller\\;Jr.',
      'ORG:Muster\\;GmbH;Vertrieb',
      'EMAIL:mailto:juergen@muster.de',
      'TEL;TYPE=CELL:tel:+49 170 555666',
      'END:VCARD',
    ].join('\r\n');

    const parsed = parseVCardText(vcf, 'qp.vcf');
    expect(parsed).toHaveLength(1);
    expect(parsed[0].firstName).toBe('Jürgen');
    expect(parsed[0].lastName).toBe('Müller;Jr.');
    expect(parsed[0].company).toBe('Muster;GmbH');
    expect(parsed[0].department).toBe('Vertrieb');
    expect(parsed[0].emails[0].address).toBe('juergen@muster.de');
    expect(parsed[0].phones[0].number).toBe('+49 170 555666');

    // vCard-Export muss CRLF-Injection in einzeiligen Feldern (BDAY/PHOTO) verhindern und 2.1 UTF-8 kennzeichnen
    const injected = normalizeContact({
      firstName: 'Max',
      lastName: 'Müller',
      company: 'Büro Nord',
      birthday: '1990-05-12\r\nEMAIL:evil@attacker.de',
      photoUrl: 'https://example.com/p.jpg\nNOTE:evil',
      notes: 'Zeile 1\nZeile 2',
    });
    const out21 = contactsToVCard([injected], '2.1');
    expect(out21).toContain('ORG;CHARSET=UTF-8:');
    expect(out21).not.toContain('EMAIL:evil@attacker.de');
    expect(out21).not.toContain('\nNOTE:evil');

    // LDIF-Export muss Zeilenumbrüche blockieren und UTF-8 RFC-2849 Base64-kodieren
    const ldifOut = contactsToLdif([injected]);
    expect(ldifOut).toContain('cn:: ');
    expect(ldifOut).not.toContain('\nbday:');
    expect(ldifOut).not.toContain('\nEMAIL:evil@attacker.de');
  });

  // Prüft LDIF-Base64-Erkennung (`::` vor `.trim()`) sowie Multipart-EML ohne Verstümmelung von 7bit-URLs
  it('decodes LDIF base64 with leading whitespace preserved (:: before trim) and handles multipart EML without corrupting URLs', () => {
    // ' Jürgen' -> Base64 'IErDvHJnZW4=' (beginnt mit führendem Leerzeichen vor dem Namen)
    const ldif = [
      'dn: cn=test,mail=juergen@firma.de',
      'cn::IErDvHJnZW4gTcO8bGxlcg==',
      'givenName::IErDvHJnZW4=',
      'sn: Müller',
      'mail: juergen@firma.de',
    ].join('\n');
    const ldifContacts = parseLdifText(ldif, 'test.ldif');
    expect(ldifContacts).toHaveLength(1);
    expect(ldifContacts[0].firstName).toBe('Jürgen');

    const eml = [
      'From: Anna Weber <anna@nordwind.de>',
      'MIME-Version: 1.0',
      'Content-Type: multipart/mixed; boundary="BOUND42"',
      '',
      '--BOUND42',
      'Content-Type: text/plain; charset="utf-8"',
      'Content-Transfer-Encoding: 7bit',
      '',
      'Anna Weber',
      'Nordwind GmbH',
      'Web: https://nordwind.de/?ref=AB&code=CD',
      'E-Mail: anna@nordwind.de',
      'Tel: +49 40 882210',
      '',
      '--BOUND42',
      'Content-Type: text/vcard; charset="utf-8"',
      'Content-Transfer-Encoding: quoted-printable',
      '',
      'BEGIN:VCARD',
      'VERSION:3.0',
      'FN:Lukas B=C3=B6hm',
      'N:B=C3=B6hm;Lukas;;;',
      'EMAIL:lukas@nordwind.de',
      'END:VCARD',
      '--BOUND42--',
    ].join('\r\n');

    const emlContacts = parseEmlText(eml, 'mail.eml');
    // Prüft über `.some`, ob sowohl der angehängte vCard-Kontakt als auch die Textsignatur inkl. Telefon & Website erkannt wurden
    expect(emlContacts.some((c) => c.lastName === 'Böhm')).toBe(true);
    const weber = emlContacts.find((c) => c.lastName === 'Weber');
    expect(weber).toBeDefined();
    expect(weber?.phones.some((p) => p.number.includes('882210'))).toBe(true);
    expect(weber?.website).toContain('nordwind.de');
    // 7bit-URL darf niemals fälschlich als Quoted-Printable '=AB' verstümmelt werden
    const webEml = [
      'From: Info <info@firma.de>',
      'Content-Type: text/plain; charset="utf-8"',
      'Content-Transfer-Encoding: 7bit',
      '',
      'Anna Weber',
      'https://firma.de/kontakt?ref=AB&x=CD',
      'anna@firma.de',
    ].join('\r\n');
    const parsedWebEml = parseEmlText(webEml, 'url.eml');
    expect(parsedWebEml[0].website).toContain('ref=AB');
  });

  // Prüft RTF-Gruppen bei gerader Backslash-Anzahl, HTML-Tag-Stripping vor Entity-Dekodierung und wiederholte XML-Tags
  it('strips RTF with even-backslash group termination and escaped braces, strips HTML tags before decoding entities, and preserves repeated XML tags', () => {
    const rtf =
      '{\\rtf1{\\fonttbl{\\f0 Arial;}{\\f1 \\\\}}Hello \\{Max\\} \\par max@firma.de}';
    const plainRtf = stripRtfToText(rtf);
    expect(plainRtf).toContain('Hello {Max}');
    expect(plainRtf).toContain('max@firma.de');
    expect(plainRtf).not.toContain('Arial');

    const html =
      '<p>Dr. Lisa M&uuml;ller &lt;lisa@firma.de&gt; &#x20AC; &amp; Partner</p>';
    const plainHtml = stripHtmlToText(html);
    expect(plainHtml).toContain('Dr. Lisa Müller <lisa@firma.de> € & Partner');

    const xml = `<contacts><contact><firstName>Tim</firstName><lastName>Berg</lastName><email>tim@a.de</email><email>t.berg@b.de</email><phone>+49 30 111222</phone><phone>+49 170 333444</phone></contact></contacts>`;
    const xmlContacts = parseXmlContacts(xml, 'kontakte.xml');
    expect(xmlContacts).toHaveLength(1);
    // Extrahiert alle gesammelten E-Mail-Adressen, damit wiederholte `<email>`-Tags nicht verloren gehen
    expect(xmlContacts[0].emails.map((e) => e.address)).toEqual(['tim@a.de', 't.berg@b.de']);
    expect(xmlContacts[0].phones).toHaveLength(2);
  });

  // Prüft, dass die Text-Heuristik Grußformeln, IBANs und zeilenübergreifende Zahlen nicht als Namen/Telefon liest
  it('avoids heuristic false positives on greetings, IBANs, and cross-line phone matches', () => {
    const text = [
      'Viele Grüße',
      'IBAN: DE89 3704 0044 0532 0130 00',
      'Tel: +49 30 998877',
      '123456',
      'max@firma.de',
    ].join('\n');

    const contacts = parseUnstructuredTextHeuristic(text, 'sig.txt');
    expect(contacts).toHaveLength(1);
    expect(contacts[0].firstName).not.toBe('Viele');
    // Extrahiert nur die normalisierten Rufnummern für den exakten Vergleich ohne IBAN-/PLZ-Beifang
    expect(contacts[0].phones.map((p) => p.number)).toEqual(['+49 30 998877']);
  });

  // Prüft Wortgrenzen-Abgrenzungen in `tableInspector.ts` sowie Excel-Geburtstags-Roundtrip
  it('correctly distinguishes Immobilien/Branche/Jobtitel/Abgeschlossen/Fax/Telefon 2 and non-phone text in tableInspector', () => {
    const mapping = suggestColumnMapping(
      [
        'Immobilien',
        'Branche',
        'Jobtitel',
        'Abgeschlossen',
        'Fax',
        'Telefon 2',
        'Mobil',
        'Vorname',
      ],
      [['Wohnung', 'IT', 'Leiter Vertrieb', 'Ja', '+49 30 1', '+49 30 2', '0170 111', 'Paul']],
      true,
    );

    expect(mapping[0]).toBe('ignore'); // Immobilien != Mobil
    expect(mapping[1]).toBe('ignore'); // Branche != Branch/Company
    expect(mapping[2]).toBe('jobTitle'); // Jobtitel != Titel
    expect(mapping[3]).toBe('ignore'); // Abgeschlossen != Notizen
    expect(mapping[4]).toBe('businessPhone'); // Fax niemals auf mobile/homePhone umbiegen
    expect(mapping[5]).toBe('homePhone'); // Telefon 2 weicht auf homePhone aus (statt mobile), da Mobil weiter rechts existiert
    expect(mapping[5]).not.toBe('mobile');
    expect(mapping[6]).toBe('mobile');
    expect(mapping[7]).toBe('firstName');

    // Prüft den Filter gegen Text-Codes wie "Vertrag Nr. 1234567" in manuell gemappten Telefonspalten
    const built = buildContactsFromTable(
      [
        ['Vorname', 'Telefon'],
        ['Paul', 'Vertrag Nr. 1234567'],
        ['Paul', 'tel:+49 30 123456'],
      ],
      { 0: 'firstName', 1: 'businessPhone' },
      true,
      'test.csv',
    );
    expect(built[0].phones).toHaveLength(0);
    expect(built[1].phones[0].number).toBe('+49 30 123456');

    const roundtripXlsx = contactsToExcelBuffer([
      normalizeContact({
        firstName: 'Eva',
        lastName: 'König',
        birthday: '1985-05-14',
      }),
    ]);
    const inspected = inspectTabularBuffer(roundtripXlsx, 'geb.xlsx');
    const sheet = inspected.sheets[0];
    // Sucht über `.find` die Spalte, der `suggestColumnMapping` automatisch das Feld `birthday` zugewiesen hat
    const bdayCol = Object.entries(sheet.suggestedMapping).find(
      ([, field]) => field === 'birthday',
    )?.[0];
    expect(bdayCol).toBeDefined();
    const rebuilt = buildContactsFromTable(
      sheet.rows,
      sheet.suggestedMapping,
      true,
      'geb.xlsx',
    );
    expect(rebuilt[0].birthday).toBe('1985-05-14');
  });

  // Prüft, dass Smart-Merge Privat- (`homeAddress`) und Geschäftsadressen (`businessAddress`) sauber trennt
  it('routes home vs business addresses separately during Outlook smart merge', () => {
    const incoming = normalizeContact({
      firstName: 'Clara',
      lastName: 'Schulz',
      emails: [{ address: 'clara@schulz.de', type: 'business' }],
      addresses: [
        { type: 'home', street: 'Privatweg 3', postalCode: '10115', city: 'Berlin' },
        { type: 'business', street: 'Firmenallee 9', postalCode: '20095', city: 'Hamburg' },
      ],
    });

    const { mergedPayload, previousPayload } = mergeContactWithOutlook(incoming, {
      id: 'outlook-99',
      displayName: 'Clara Schulz',
      givenName: 'Clara',
      surname: 'Schulz',
      emailAddresses: [{ address: 'clara@schulz.de' }],
      otherAddress: { street: 'Altweg 1', city: 'Köln' },
    });

    expect((mergedPayload.homeAddress as { street?: string })?.street).toBe('Privatweg 3');
    expect((mergedPayload.businessAddress as { street?: string })?.street).toBe('Firmenallee 9');
    expect((previousPayload.otherAddress as { street?: string })?.street).toBe('Altweg 1');
  });
});

// Testgruppe für v1.3.0: vollständige E-Mail-, Nachnamen-, Rufnummern-, Privatadress- und Outlook-Feldabdeckung
describe('v1.3.0 complete Outlook mapping & extraction', () => {
  // Prüft, dass "Name" neben "Vorname" / "Vname 1" / "Vname 2" als Nachname erhalten bleibt
  it('preserves last names when Name appears beside Vorname or Vname 1/2', () => {
    const singleMap = suggestColumnMapping(
      ['Vorname', 'Name', 'Mail:'],
      [['Nicolas', 'Bauer', 'nicolas@example.de']],
      true,
    );
    expect(singleMap[0]).toBe('firstName');
    expect(singleMap[1]).toBe('lastName');
    expect(singleMap[2]).toBe('email');

    const singleContacts = buildContactsFromTable(
      [
        ['Vorname', 'Name', 'Mail:'],
        ['Nicolas', 'Bauer', 'nicolas@example.de'],
      ],
      singleMap,
      true,
      'kunden.xlsx',
    );
    expect(singleContacts).toHaveLength(1);
    expect(singleContacts[0].firstName).toBe('Nicolas');
    expect(singleContacts[0].lastName).toBe('Bauer');
    expect(singleContacts[0].emails[0].address).toBe('nicolas@example.de');

    // Prüft auch die Rückfallrettung in normalizeContact, wenn Vname 1 + Name manuell als fullName ankommen
    const rescued = normalizeContact({ firstName: 'Nicolas', fullName: 'Bauer' });
    expect(rescued.firstName).toBe('Nicolas');
    expect(rescued.lastName).toBe('Bauer');

    // Multi-Personen-Zeile mit Vname 1 / Name 1 / Vname 2 / Name 2
    const multiMap = suggestColumnMapping(
      ['Vname 1', 'Name 1', 'Beruf 1', 'Vname 2', 'Name 2', 'Beschäftigung 2'],
      [['Anna', 'Berger', 'Ärztin', 'Tim', 'Berger', 'Architekt']],
      true,
    );
    expect(multiMap[0]).toBe('firstName');
    expect(multiMap[1]).toBe('lastName');
    expect(multiMap[2]).toBe('jobTitle');
    expect(multiMap[3]).toBe('firstName');
    expect(multiMap[4]).toBe('lastName');
    expect(multiMap[5]).toBe('profession');

    const multiContacts = buildContactsFromTable(
      [
        ['Vname 1', 'Name 1', 'Beruf 1', 'Vname 2', 'Name 2', 'Beschäftigung 2'],
        ['Anna', 'Berger', 'Ärztin', 'Tim', 'Berger', 'Architekt'],
      ],
      multiMap,
      true,
      'haushalt.xlsx',
    );
    expect(multiContacts).toHaveLength(2);
    expect(multiContacts[0].lastName).toBe('Berger');
    expect(multiContacts[0].jobTitle).toBe('Ärztin');
    expect(multiContacts[1].lastName).toBe('Berger');
    expect(multiContacts[1].profession).toBe('Architekt');
  });

  // Prüft E-Mail-Varianten, Access-Hyperlinks, Mehrfach-E-Mails und sichere Inhaltsrettung
  it('recognizes email variants, Access hyperlinks, multi-emails and rescues unknown email columns', () => {
    const map = suggestColumnMapping(
      [
        'Mail privat',
        'Privatmail',
        'E-Mail (1)',
        'Geschäftsmail',
        'E-Mail 3',
        'Kontaktinfo',
        'SF-Nr',
        'XYZ-Code',
      ],
      [
        [
          'p1@web.de',
          'p2@web.de',
          'm1@firma.de',
          'g1@firma.de',
          'e3@firma.de',
          'rescue@domain.de',
          'SF 12',
          '47110815',
        ],
      ],
      true,
    );
    expect(map[0]).toBe('email');
    expect(map[1]).toBe('email2');
    expect(map[2]).toBe('email3');
    expect(map[3]).toBe('email3');
    expect(map[4]).toBe('email3');
    expect(map[5]).toBe('email3'); // Gerettet statt ignoriert
    expect(map[6]).toBe('ignore'); // SF-Nr bleibt ignoriert
    expect(map[7]).toBe('ignore'); // Unbekannter Zahlencode bleibt ignoriert

    // Einzeln: unbekannte Spalte ohne vorherige E-Mail-Spalte wird zu `email`
    const rescueSingle = suggestColumnMapping(
      ['Kontaktinfo'],
      [['max@web.de#mailto:max@web.de#']],
      true,
    );
    expect(rescueSingle[0]).toBe('email');

    // Hyperlink- und Mehrfachzellen sauber zerlegen
    expect(extractEmailsFromCell('max@web.de#mailto:max@web.de#').map((e) => e.address)).toEqual([
      'max@web.de',
    ]);
    expect(
      extractEmailsFromCell('a@b.de; c@d.de, Max Mustermann <e@f.de>').map((e) => e.address),
    ).toEqual(['a@b.de', 'c@d.de', 'e@f.de']);
    expect(cleanUrlCell('Firma#https://firma.de#')).toBe('https://firma.de');
  });

  // Prüft Telefon-Bereinigung mit Labels, Mehrfachnummern, Excel-Null-Reparatur und Nicht-Rufnummern-Filter
  it('extracts labeled/multi phones, restores Excel leading 0, and rejects IBAN/dates/contracts', () => {
    expect(extractPhonesFromCell('Handy: 0170 123456', 'business')).toEqual([
      { number: '0170 123456', type: 'mobile' },
    ]);
    expect(extractPhonesFromCell('0171 554433 (privat)', 'mobile')).toEqual([
      { number: '0171 554433', type: 'home' },
    ]);
    expect(extractPhonesFromCell('0170 111 / 0171 222', 'mobile')).toEqual([
      { number: '0170 111', type: 'mobile' },
      { number: '0171 222', type: 'mobile' },
    ]);
    // Vorwahl mit " / " darf nicht auseinandergerissen werden
    expect(extractPhonesFromCell('040 / 1234567', 'business')).toEqual([
      { number: '040 / 1234567', type: 'business' },
    ]);
    // Excel-abgeschnittene führende Null bei deutscher Mobilnummer wiederherstellen
    expect(extractPhonesFromCell('1701234567', 'mobile')).toEqual([
      { number: '01701234567', type: 'mobile' },
    ]);
    // Nicht-Rufnummern weiterhin konsequent abweisen
    expect(extractPhonesFromCell('DE89370400440532013000', 'business')).toHaveLength(0);
    expect(extractPhonesFromCell('14.05.1985', 'business')).toHaveLength(0);
    expect(extractPhonesFromCell('1.250,00 EUR', 'business')).toHaveLength(0);
    expect(extractPhonesFromCell('SF-Nr 1234567', 'business')).toHaveLength(0);
    expect(extractPhonesFromCell('Vertrag Nr. 1234567', 'business')).toHaveLength(0);
  });

  // Prüft Privatadressen (niemals homePhone!), Wohnort-Kontextregel, PLZ+Ort-Split und neue Outlook-Felder
  it('maps home addresses separately, splits combined PLZ/City, and maps extended Outlook fields', () => {
    const mapWithoutHomeAnchor = suggestColumnMapping(
      ['Straße', 'PLZ', 'Wohnort'],
      [['Hauptstr. 1', '10115', 'Berlin']],
      true,
    );
    expect(mapWithoutHomeAnchor[0]).toBe('street');
    expect(mapWithoutHomeAnchor[1]).toBe('postalCode');
    expect(mapWithoutHomeAnchor[2]).toBe('city');

    const mapWithHome = suggestColumnMapping(
      [
        'Vorname',
        'Nachname',
        'Spitzname',
        'Ehepartner',
        'Beschäftigung',
        'Bürostandort',
        'Privatadresse',
        'PLZ privat',
        'Ort privat',
        'Wohnadresse',
        'Privat-Telefon',
      ],
      [
        [
          'Max',
          'Muster',
          'Maxi',
          'Eva Muster',
          'Architekt',
          'Haus B / Raum 12',
          'Privatweg 5',
          '10115 Berlin',
          '',
          'Zweitweg 2',
          '030 998877',
        ],
      ],
      true,
    );
    expect(mapWithHome[2]).toBe('nickName');
    expect(mapWithHome[3]).toBe('spouseName');
    expect(mapWithHome[4]).toBe('profession');
    expect(mapWithHome[5]).toBe('officeLocation');
    expect(mapWithHome[6]).toBe('homeStreet');
    expect(mapWithHome[7]).toBe('homePostalCode');
    expect(mapWithHome[8]).toBe('homeCity');
    expect(mapWithHome[9]).toBe('homeStreet');
    expect(mapWithHome[10]).toBe('homePhone');

    // Kombiniertes "10115 Berlin" korrekt aufteilen
    expect(splitCombinedPlzCity('10115 Berlin', undefined)).toEqual({
      postalCode: '10115',
      city: 'Berlin',
    });
    expect(splitCombinedPlzCity(undefined, '80539 München')).toEqual({
      postalCode: '80539',
      city: 'München',
    });

    const built = buildContactsFromTable(
      [
        ['Vorname', 'Nachname', 'Privatadresse', 'PLZ privat', 'Wohnort'],
        ['Mia', 'Klein', 'Parkstr. 8', '20095 Hamburg', ''],
      ],
      suggestColumnMapping(
        ['Vorname', 'Nachname', 'Privatadresse', 'PLZ privat', 'Wohnort'],
        [['Mia', 'Klein', 'Parkstr. 8', '20095 Hamburg', '']],
        true,
      ),
      true,
      'privat.csv',
    );
    expect(built[0].addresses).toHaveLength(1);
    expect(built[0].addresses[0]).toMatchObject({
      type: 'home',
      street: 'Parkstr. 8',
      postalCode: '20095',
      city: 'Hamburg',
    });
  });

  // Prüft strukturierte "Label: Wert"-Blöcke im Textparser
  it('parses structured Label: Value blocks accurately', () => {
    const block = [
      'Vorname: Lukas',
      'Name: Weber',
      'E-Mail: lukas.weber@example.de',
      'Mobil: 0170 4455667',
      'Privatadresse: Lindenstr. 12',
      'PLZ privat: 50667',
      'Ort privat: Köln',
      'Beschäftigung: Softwareentwickler',
      'Ehepartner: Julia Weber',
    ].join('\n');
    const parsed = parseUnstructuredTextHeuristic(block, 'notiz.txt');
    expect(parsed).toHaveLength(1);
    expect(parsed[0].firstName).toBe('Lukas');
    expect(parsed[0].lastName).toBe('Weber');
    expect(parsed[0].emails[0].address).toBe('lukas.weber@example.de');
    expect(parsed[0].profession).toBe('Softwareentwickler');
    expect(parsed[0].spouseName).toBe('Julia Weber');
    expect(parsed[0].addresses[0]).toMatchObject({
      type: 'home',
      street: 'Lindenstr. 12',
      postalCode: '50667',
      city: 'Köln',
    });
  });

  // Prüft Export, Graph-Payload (inkl. Überlauf in personalNotes) und Smart-Merge mit neuen Outlook-Feldern
  it('exports and merges extended Outlook fields and preserves Graph phone/email overflow', () => {
    const contact = normalizeContact({
      firstName: 'Laura',
      lastName: 'Fischer',
      nickName: 'Lau',
      profession: 'Steuerberaterin',
      officeLocation: 'Etage 3',
      spouseName: 'Mark Fischer',
      emails: [
        { address: 'e1@test.de' },
        { address: 'e2@test.de' },
        { address: 'e3@test.de' },
        { address: 'e4@test.de' },
      ],
      phones: [
        { number: '+49 170 1111111', type: 'mobile' },
        { number: '+49 171 2222222', type: 'mobile' },
        { number: '+49 172 3333333', type: 'mobile' },
        { number: '+49 173 4444444', type: 'mobile' },
        { number: '+49 174 5555555', type: 'mobile' },
        { number: '+49 175 6666666', type: 'mobile' },
      ],
      addresses: [
        { type: 'home', street: 'Heimweg 1', postalCode: '10115', city: 'Berlin', country: 'DE' },
      ],
    });

    const payload = toGraphContactPayload(contact);
    expect(payload.nickName).toBe('Lau');
    expect(payload.profession).toBe('Steuerberaterin');
    expect(payload.officeLocation).toBe('Etage 3');
    expect(payload.spouseName).toBe('Mark Fischer');
    expect(payload.emailAddresses).toHaveLength(3);
    expect(payload.mobilePhone).toBe('+49 170 1111111');
    expect(payload.homePhones).toHaveLength(2);
    expect(payload.businessPhones).toHaveLength(2);
    expect(String(payload.personalNotes)).toContain('Weitere Rufnummern:');
    expect(String(payload.personalNotes)).toContain('+49 175 6666666');
    expect(String(payload.personalNotes)).toContain('Weitere E-Mail-Adressen: e4@test.de');

    const vcard = contactsToVCard([contact]);
    expect(vcard).toContain('NICKNAME:Lau');
    expect(vcard).toContain('ROLE:Steuerberaterin');
    expect(vcard).toContain('X-MS-SPOUSE:Mark Fischer');
    expect(vcard).toContain('PREF');

    const csv = contactsToOutlookCsv([contact]);
    expect(csv).toContain('Nickname');
    expect(csv).toContain('Profession');
    expect(csv).toContain('Office Location');
    expect(csv).toContain('Spouse');
    expect(csv).toContain('E-mail 3 Address');
    expect(csv).toContain('Home Street');

    const merged = mergeContactWithOutlook(contact, {
      id: 'oc-1',
      displayName: 'Laura Fischer',
      givenName: 'Laura',
      surname: 'Fischer',
    });
    expect(merged.mergedPayload.nickName).toBe('Lau');
    expect(merged.mergedPayload.profession).toBe('Steuerberaterin');
    expect(merged.mergedPayload.officeLocation).toBe('Etage 3');
    expect(merged.mergedPayload.spouseName).toBe('Mark Fischer');
  });

  // Prüft Haushalts-Tabellen mit gemeinsamem "Name", Outlook-CSV-Länderköpfe, "Tel:" im KV-Block und "other"-Adresse
  it('handles household shared Name, Country/Region headers, Tel: KV label, and other-only address export', () => {
    const hhHeaders = ['Name', 'Vname 1', 'geb 1', 'Vname 2', 'geb 2'];
    const hhRows = [
      hhHeaders,
      ['Bauer', 'Nicolas', '01.02.1995', 'Anna', '03.04.1996'],
    ];
    const hhMap = suggestColumnMapping(hhHeaders, hhRows.slice(1), true);
    expect(hhMap[0]).toBe('lastName');
    const hhContacts = buildContactsFromTable(hhRows, hhMap, true, 'haushalt2.xlsx');
    expect(hhContacts).toHaveLength(2);
    expect(hhContacts[0].lastName).toBe('Bauer');
    expect(hhContacts[1].lastName).toBe('Bauer');

    const countryMap = suggestColumnMapping(
      ['Business Country/Region', 'Home Country/Region', 'Land (Geschäftlich)'],
      [['Germany', 'Germany', 'Deutschland']],
      true,
    );
    expect(countryMap[0]).toBe('country');
    expect(countryMap[1]).toBe('homeCountry');
    expect(countryMap[2]).toBe('country');

    const kvTel = parseUnstructuredTextHeuristic(
      ['Vorname: Petra', 'Nachname: Wolf', 'Tel: +49 40 882210'].join('\n'),
      'kv.txt',
    );
    expect(kvTel).toHaveLength(1);
    expect(kvTel[0].phones).toEqual([{ number: '+49 40 882210', type: 'business' }]);

    const otherOnly = normalizeContact({
      firstName: 'Otto',
      lastName: 'Anders',
      addresses: [
        { type: 'other', street: 'Nebenweg 7', postalCode: '12345', city: 'Bonn', country: 'DE' },
      ],
    });
    const csvOther = contactsToOutlookCsv([otherOnly]);
    expect(csvOther).toContain('Nebenweg 7');
    expect(csvOther).toContain('Bonn');
  });

  // Prüft v1.4.0: Vollständiger Name ("Vorname Nachname") wird explizit in displayName & fileAs gesetzt
  it('sets explicit Vorname Nachname on displayName and fileAs for Outlook list display', () => {
    const contact = normalizeContact({
      firstName: 'Nicolas',
      lastName: 'Bauer',
      emails: [{ address: 'nicolas@example.de' }],
    });
    const payload = toGraphContactPayload(contact);
    expect(payload.displayName).toBe('Nicolas Bauer');
    expect(payload.fileAs).toBe('Nicolas Bauer');

    // Auch beim Smart-Merge gegen einen unvollständigen Outlook-Eintrag wird der volle Name hergestellt
    const merged = mergeContactWithOutlook(contact, {
      id: 'outlook-1',
      displayName: 'Nicolas',
      givenName: 'Nicolas',
    });
    expect(merged.mergedPayload.displayName).toBe('Nicolas Bauer');
    expect(merged.mergedPayload.fileAs).toBe('Nicolas Bauer');
  });
});



