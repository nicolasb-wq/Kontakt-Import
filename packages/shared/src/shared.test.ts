import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import {
  buildContactsFromTable,
  classifyFile,
  contactsToExcelBuffer,
  contactsToGoogleCsv,
  contactsToIndividualVCardZip,
  contactsToLdif,
  contactsToOutlookCsv,
  contactsToPrintableHtml,
  contactsToVCard,
  decodeTextBuffer,
  detectDuplicates,
  groupContactsByCompany,
  inspectRawSheets,
  inspectTabularBuffer,
  isJunkContact,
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
  repairMojibake,
  splitFullName,
  stripRtfToText,
  suggestColumnMapping,
  toGraphContactPayload,
} from './index.js';

describe('normalize utilities', () => {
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

  it('normalizes German phone numbers with optional defaultCountryCode and birthdays', () => {
    expect(normalizePhone('0049 (170) / 1234567')).toBe('+49 170 1234567');
    expect(normalizePhone('0170 1234567', '+49')).toBe('+49 170 1234567');
    expect(normalizeBirthday('15.04.1988')).toBe('1988-04-15');
    expect(normalizeBirthday('19900201')).toBe('1990-02-01');
  });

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

describe('encoding repair & table inspector', () => {
  it('repairs UTF-8 mojibake and Windows-1252 umlaut buffers', () => {
    expect(repairMojibake('MÃ¼ller StraÃŸe 5')).toEqual({
      text: 'Müller Straße 5',
      repaired: true,
    });

    // Windows-1252 bytes for "Müller;München" (0xFC = ü)
    const bytes = new Uint8Array([
      0x4d, 0xfc, 0x6c, 0x6c, 0x65, 0x72, 0x3b, 0x4d, 0xfc, 0x6e, 0x63, 0x68, 0x65, 0x6e,
    ]);
    const decoded = decodeTextBuffer(bytes);
    expect(decoded.encoding).toBe('windows-1252');
    expect(decoded.repaired).toBe(true);
    expect(decoded.text).toBe('Müller;München');
  });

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

describe('parsers (CSV, Google, vCard, MECARD QR, LDIF)', () => {
  it('classifies files for hybrid processing', () => {
    expect(classifyFile('liste.xlsx')).toBe('structured');
    expect(classifyFile('kontakte.csv')).toBe('structured');
    expect(classifyFile('thunderbird.ldif')).toBe('structured');
    expect(classifyFile('visitenkarte.jpg')).toBe('image');
    expect(classifyFile('auszug.pdf')).toBe('unstructured');
    expect(classifyFile('liste.docx')).toBe('unstructured');
  });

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
    expect(listContacts.map((c) => c.emails[0]?.address)).toEqual([
      'anna@alpha.de',
      'bernd@beta.de',
      'carla@gamma.de',
    ]);
  });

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

describe('smart-merge, deduplication, grouping, and exporters', () => {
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
    expect(diffs.some((d) => d.field === 'jobTitle' && d.action === 'add')).toBe(true);
  });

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

    // Alle Nicht-Kontakt- und unbekannten Spalten MÜSSEN 'ignore' sein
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
