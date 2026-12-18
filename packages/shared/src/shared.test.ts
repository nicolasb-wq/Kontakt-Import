import { describe, expect, it } from 'vitest';
import {
  classifyFile,
  contactsToOutlookCsv,
  contactsToVCard,
  detectDuplicates,
  groupContactsByCompany,
  normalizeBirthday,
  normalizePhone,
  parseCsvText,
  parseUnstructuredTextHeuristic,
  parseVCardText,
  splitFullName,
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

  it('normalizes German phone numbers and birthdays', () => {
    expect(normalizePhone('0049 (170) / 1234567')).toBe('+49 170 1234567');
    expect(normalizeBirthday('15.04.1988')).toBe('1988-04-15');
    expect(normalizeBirthday('19900201')).toBe('1990-02-01');
  });
});

describe('parsers', () => {
  it('classifies files for hybrid processing', () => {
    expect(classifyFile('liste.xlsx')).toBe('structured');
    expect(classifyFile('kontakte.csv')).toBe('structured');
    expect(classifyFile('visitenkarte.jpg')).toBe('image');
    expect(classifyFile('auszug.pdf')).toBe('unstructured');
    expect(classifyFile('liste.docx')).toBe('unstructured');
  });

  it('parses German semicolon CSV with extended fields', () => {
    const csv = [
      'Vorname;Nachname;Firma;Position;E-Mail;Mobil;Straße;PLZ;Stadt;Geburtstag;Kategorien',
      'Anna;Schmidt;Acme GmbH;CTO;anna@acme.de;0170 1234567;Hauptstr. 12;10115;Berlin;12.05.1985;Messe 2026;VIP',
    ].join('\n');

    const contacts = parseCsvText(csv, 'test.csv');
    expect(contacts).toHaveLength(1);
    expect(contacts[0].firstName).toBe('Anna');
    expect(contacts[0].lastName).toBe('Schmidt');
    expect(contacts[0].company).toBe('Acme GmbH');
    expect(contacts[0].emails[0].address).toBe('anna@acme.de');
    expect(contacts[0].phones[0]).toEqual({ number: '0170 1234567', type: 'mobile' });
    expect(contacts[0].addresses[0].city).toBe('Berlin');
    expect(contacts[0].birthday).toBe('1985-05-12');
  });

  it('parses multi-vCard and round-trips via contactsToVCard', () => {
    const vcf = [
      'BEGIN:VCARD',
      'VERSION:3.0',
      'N:Weber;Lukas;;;',
      'FN:Lukas Weber',
      'ORG:Nordic Tech AG;Vertrieb',
      'EMAIL;TYPE=INTERNET:lukas@nordic.de',
      'TEL;TYPE=CELL:+49 171 999888',
      'BDAY:1992-08-20',
      'END:VCARD',
    ].join('\r\n');

    const parsed = parseVCardText(vcf, 'cards.vcf');
    expect(parsed).toHaveLength(1);
    expect(parsed[0].company).toBe('Nordic Tech AG');
    expect(parsed[0].department).toBe('Vertrieb');

    const exported = contactsToVCard(parsed);
    expect(exported).toContain('FN:Lukas Weber');
    expect(exported).toContain('EMAIL;TYPE=INTERNET:lukas@nordic.de');
    expect(exported).toContain('BDAY:1992-08-20');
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
    expect(contacts[0].lastName).toBe('Becker');
    expect(contacts[0].company).toBe('Musterwerk GmbH');
    expect(contacts[0].emails[0].address).toBe('julia.becker@musterwerk.de');
    expect(contacts[0].phones).toHaveLength(2);
    expect(contacts[0].addresses[0].postalCode).toBe('80335');
  });
});

describe('deduplication, grouping, and exporters', () => {
  it('detects both Outlook duplicates and in-file duplicates', () => {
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

    expect(result[0].duplicate).toBeUndefined();
    expect(result[1].duplicate?.source).toBe('file');
    expect(result[1].duplicateAction).toBe('skip');
    expect(result[2].duplicate?.source).toBe('outlook');
    expect(result[2].duplicateAction).toBe('update');

    const grouped = groupContactsByCompany(result);
    expect(grouped.map((g) => g.company)).toEqual(['Alpha GmbH', 'Beta AG']);

    const graphPayload = toGraphContactPayload(result[2], ['Messe 2026']);
    expect(graphPayload.displayName).toBe('Erika Muster');
    expect(graphPayload.categories).toContain('Messe 2026');

    const outlookCsv = contactsToOutlookCsv(result);
    expect(outlookCsv).toContain('First Name,Middle Name,Last Name');
    expect(outlookCsv).toContain('erika@beta.de');
  });
});
