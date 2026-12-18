import Papa from 'papaparse';
import * as XLSX from 'xlsx';
import { decodeTextBuffer } from './encoding.js';
import { normalizeContact, splitFullName } from './normalize.js';
import { matchHeaderToField } from './tableInspector.js';
import type {
  Contact,
  ContactAddress,
  ContactEmail,
  ContactPhone,
  MappableField,
  SupportedInputKind,
} from './types.js';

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

function rowObjectToContact(
  row: Record<string, unknown>,
  sourceFile: string,
  defaultCountryCode?: string,
): Contact | null {
  const mapped: Partial<Record<Exclude<MappableField, 'ignore'>, string>> = {};
  const extraEmails: ContactEmail[] = [];
  const extraPhones: ContactPhone[] = [];

  for (const [col, rawVal] of Object.entries(row)) {
    const val = rawVal == null ? '' : String(rawVal).trim();
    if (!val) continue;
    const field = matchHeaderToField(col);
    if (field === 'ignore') continue;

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

export function parseCsvText(
  csvText: string,
  sourceFile: string,
  defaultCountryCode?: string,
): Contact[] {
  const cleaned = csvText.replace(/^\uFEFF/, '').trim();
  if (!cleaned) return [];

  const result = Papa.parse<Record<string, unknown>>(cleaned, {
    header: true,
    skipEmptyLines: true,
    delimitersToGuess: [';', ',', '\t', '|'],
  });

  const contacts: Contact[] = [];
  for (const row of result.data) {
    const c = rowObjectToContact(row, sourceFile, defaultCountryCode);
    if (c) contacts.push(c);
  }
  return contacts;
}

export function parseCsvBuffer(
  buffer: ArrayBuffer | Uint8Array,
  sourceFile: string,
  defaultCountryCode?: string,
): Contact[] {
  const decoded = decodeTextBuffer(buffer);
  return parseCsvText(decoded.text, sourceFile, defaultCountryCode);
}

export function parseExcelBuffer(
  buffer: ArrayBuffer | Uint8Array,
  sourceFile: string,
  defaultCountryCode?: string,
): Contact[] {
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
      const c = rowObjectToContact(row, sourceFile, defaultCountryCode);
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

export function parseVCardText(
  vcardText: string,
  sourceFile: string,
  defaultCountryCode?: string,
): Contact[] {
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
    let photoUrl: string | undefined;
    let photoBase64: string | undefined;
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
        case 'PHOTO': {
          const val = rawValue.trim();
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
 */
export function parseMeCardText(
  raw: string,
  sourceFile: string,
  defaultCountryCode?: string,
): Contact[] {
  const trimmed = raw.trim();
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

  for (const part of parts) {
    const colonIdx = part.indexOf(':');
    if (colonIdx === -1) continue;
    const key = part.slice(0, colonIdx).toUpperCase();
    const val = part.slice(colonIdx + 1).replace(/\\([;:,\\])/g, '$1').trim();
    if (!val) continue;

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
 * Parst Thunderbird LDIF-Adressbücher (.ldif).
 */
export function parseLdifText(
  ldifText: string,
  sourceFile: string,
  defaultCountryCode?: string,
): Contact[] {
  const unfolded = ldifText.replace(/\r\n/g, '\n').replace(/\n /g, '');
  const records = unfolded.split(/\n{2,}/).map((r) => r.trim()).filter(Boolean);
  const contacts: Contact[] = [];

  for (const record of records) {
    const lines = record.split('\n');
    const attrs = new Map<string, string[]>();

    for (const line of lines) {
      if (line.startsWith('#')) continue;
      const idx = line.indexOf(':');
      if (idx === -1) continue;
      const key = line.slice(0, idx).trim().toLowerCase();
      let val = line.slice(idx + 1).trim();
      if (val.startsWith(':')) {
        // Base64-encoded LDIF attribute (attr:: base64)
        const b64 = val.slice(1).trim();
        try {
          const bin = atob(b64);
          const bytes = Uint8Array.from(bin, (ch) => ch.charCodeAt(0));
          val = new TextDecoder('utf-8').decode(bytes);
        } catch {
          val = b64;
        }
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

    const emails: ContactEmail[] = [
      ...(attrs.get('mail') ?? []),
      ...(attrs.get('mozillasecondemail') ?? []),
    ].map((address) => ({ address }));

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
    if (street || postalCode || city || state || country) {
      addresses.push({ type: 'business', street, postalCode, city, state, country });
    }

    const website = first('mozillaworkurl') || first('labeleduri') || first('url');
    const notes = first('description');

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

export function parseJsonText(
  jsonText: string,
  sourceFile: string,
  defaultCountryCode?: string,
): Contact[] {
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
      contacts.push(normalizeContact(item as Partial<Contact>, sourceFile, defaultCountryCode));
    } else {
      const c = rowObjectToContact(item as Record<string, unknown>, sourceFile, defaultCountryCode);
      if (c) contacts.push(c);
    }
  }
  return contacts;
}

export function stripHtmlToText(html: string): string {
  return html
    .replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(?:p|div|li|tr|h[1-6])>/gi, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/[ \t]+/g, ' ')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

function stripRtfGroup(rtf: string, keyword: string): string {
  let result = rtf;
  const marker = `{\\${keyword}`;
  let idx = result.indexOf(marker);
  while (idx !== -1) {
    let depth = 0;
    let end = idx;
    for (; end < result.length; end++) {
      if (result[end] === '{' && result[end - 1] !== '\\') depth++;
      else if (result[end] === '}' && result[end - 1] !== '\\') {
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
 * Konvertiert RTF-Dokumente (.rtf) inkl. Windows-1252-Hex-Umlauten (\'fc -> ü) in Klartext.
 */
export function stripRtfToText(rtf: string): string {
  let text = rtf;
  for (const kw of ['fonttbl', 'colortbl', 'stylesheet', 'info', 'pict', 'object', '*']) {
    text = stripRtfGroup(text, kw);
  }
  text = text
    .replace(/\\par\b/g, '\n')
    .replace(/\\line\b/g, '\n')
    .replace(/\\tab\b/g, '\t');

  // Unicode-Sequenzen \uN?
  text = text.replace(/\\u(-?\d+)\??/g, (_m, codeStr: string) => {
    let code = Number(codeStr);
    if (code < 0) code += 65536;
    return String.fromCharCode(code);
  });

  // Zusammenhängende \'hh Hex-Sequenzen über Windows-1252 dekodieren
  text = text.replace(/(?:\\'[0-9a-fA-F]{2})+/g, (seq) => {
    const matches = seq.match(/[0-9a-fA-F]{2}/g) ?? [];
    const bytes = new Uint8Array(matches.map((h) => parseInt(h, 16)));
    return new TextDecoder('windows-1252').decode(bytes);
  });

  // Übrige RTF-Steuerwörter und Klammern entfernen
  text = text
    .replace(/\\[a-zA-Z]+-?\d* ?/g, '')
    .replace(/\\([{}\\])/g, '$1')
    .replace(/[{}]/g, '')
    .replace(/[ \t]+\n/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();

  return text;
}

function decodeXmlEntities(raw: string): string {
  return raw
    .replace(/<!\[CDATA\[([\s\S]*?)\]\]>/g, '$1')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .trim();
}

/**
 * Extrahiert Kontakte aus strukturierten XML-Dateien oder fällt auf Texterkennung zurück.
 */
export function parseXmlContacts(
  xmlText: string,
  sourceFile: string,
  defaultCountryCode?: string,
): Contact[] {
  const tagPattern =
    /<(contact|kontakt|person|row|entry|item|record|kunde|address)\b[^>]*>([\s\S]*?)<\/\1>/gi;
  const contacts: Contact[] = [];

  for (const match of xmlText.matchAll(tagPattern)) {
    const inner = match[2];
    const rowObj: Record<string, string> = {};
    const fieldPattern = /<([a-zA-Z0-9_:-]+)\b[^>]*>([^<]*(?:<!\[CDATA\[[\s\S]*?\]\]>[^<]*)*)<\/\1>/g;
    for (const f of inner.matchAll(fieldPattern)) {
      const key = f[1].includes(':') ? f[1].split(':').pop()! : f[1];
      const val = decodeXmlEntities(f[2]);
      if (val && !rowObj[key]) {
        rowObj[key] = val;
      }
    }
    const c = rowObjectToContact(rowObj, sourceFile, defaultCountryCode);
    if (c) contacts.push(c);
  }

  if (contacts.length > 0) {
    return contacts;
  }

  const plain = xmlText
    .replace(/<\/[^>]+>/g, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/\n{3,}/g, '\n\n');
  return parseUnstructuredTextHeuristic(decodeXmlEntities(plain), sourceFile, defaultCountryCode);
}

function decodeRfc2047(raw: string): string {
  return raw.replace(/=\?([^?]+)\?([QB])\?([^?]*)\?=/gi, (_m, charset: string, enc: string, data: string) => {
    try {
      if (enc.toUpperCase() === 'B') {
        const bin = atob(data);
        const bytes = Uint8Array.from(bin, (ch) => ch.charCodeAt(0));
        return new TextDecoder(charset).decode(bytes);
      }
      const qp = data.replace(/_/g, ' ').replace(/=([0-9A-F]{2})/gi, (_h, hex: string) =>
        String.fromCharCode(parseInt(hex, 16)),
      );
      const bytes = Uint8Array.from(qp, (ch) => ch.charCodeAt(0));
      return new TextDecoder(charset).decode(bytes);
    } catch {
      return data;
    }
  });
}

function decodeQuotedPrintable(input: string): string {
  const unfolded = input.replace(/=\r?\n/g, '');
  const bytes: number[] = [];
  for (let i = 0; i < unfolded.length; i++) {
    if (unfolded[i] === '=' && /^[0-9A-Fa-f]{2}$/.test(unfolded.slice(i + 1, i + 3))) {
      bytes.push(parseInt(unfolded.slice(i + 1, i + 3), 16));
      i += 2;
    } else {
      bytes.push(unfolded.charCodeAt(i) & 0xff);
    }
  }
  return new TextDecoder('utf-8').decode(new Uint8Array(bytes));
}

/**
 * Parst E-Mail-Dateien (.eml / RFC 822): liest Signatur im Text-/HTML-Body sowie From-Header aus.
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
  const transferEncMatch = unfoldedHeaders.match(/^Content-Transfer-Encoding:\s*(.+)$/im);
  const contentTypeMatch = unfoldedHeaders.match(/^Content-Type:\s*(.+)$/im);

  let decodedBody = rawBody;
  const cte = (transferEncMatch?.[1] || '').toLowerCase();
  if (cte.includes('quoted-printable')) {
    decodedBody = decodeQuotedPrintable(rawBody);
  } else if (cte.includes('base64')) {
    try {
      const bin = atob(rawBody.replace(/\s+/g, ''));
      const bytes = Uint8Array.from(bin, (ch) => ch.charCodeAt(0));
      decodedBody = new TextDecoder('utf-8').decode(bytes);
    } catch {
      decodedBody = rawBody;
    }
  } else if (/=3D|=\r?\n|=[A-F0-9]{2}/i.test(rawBody)) {
    decodedBody = decodeQuotedPrintable(rawBody);
  }

  // Bei multipart-E-Mails einzelne Text/HTML-Teile aufräumen
  const plainBody =
    contentTypeMatch?.[1]?.toLowerCase().includes('html') || /<html|<div|<p>/i.test(decodedBody)
      ? stripHtmlToText(decodedBody)
      : decodedBody;

  const fromContacts: Contact[] = [];
  if (fromMatch?.[1]) {
    const fromDecoded = decodeRfc2047(fromMatch[1]);
    const angle = fromDecoded.match(/^(?:"?([^"<]+)"?\s*)?<([^>\s]+@[^>\s]+)>/);
    const bare = fromDecoded.match(/([^\s<>]+@[^\s<>]+)/);
    const email = angle?.[2] || bare?.[1];
    const name = angle?.[1]?.trim();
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

  const bodyContacts = parseUnstructuredTextHeuristic(plainBody, sourceFile, defaultCountryCode);
  if (bodyContacts.length > 0) {
    return bodyContacts;
  }

  return fromContacts;
}

function parseSingleBlockToContact(
  block: string,
  sourceFile: string,
  defaultCountryCode?: string,
): Contact | null {
  const emailMatches = block.match(/[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/g) ?? [];
  const phoneMatches =
    block.match(/(?:\+|00)?\d[\d\s()/.-]{6,}\d/g)?.filter((m) => {
      const digits = m.replace(/\D/g, '');
      // Keine reinen Datumsangaben wie 15.04.1988 als Telefonnummer behandeln
      if (/^\d{1,2}\.\d{1,2}\.\d{4}$/.test(m.trim())) return false;
      return digits.length >= 7;
    }) ?? [];
  const urlMatch = block.match(/(?:https?:\/\/|www\.)[^\s,;<>]+/i)?.[0];

  if (emailMatches.length === 0 && phoneMatches.length === 0) {
    return null;
  }

  const lines = block
    .split('\n')
    .map((l) => l.trim())
    .filter(Boolean);

  // Wenn es eine einzeilige kompakte Tabellenzeile ist (z. B. "Max Mustermann | Firma GmbH | max@test.de | +49...")
  if (lines.length === 1) {
    let remainder = lines[0];
    for (const em of emailMatches) remainder = remainder.replace(em, ' ');
    for (const ph of phoneMatches) remainder = remainder.replace(ph, ' ');
    if (urlMatch) remainder = remainder.replace(urlMatch, ' ');

    const segments = remainder
      .split(/[|;\t]+|\s+-\s+|,\s*/)
      .map((s) => s.trim())
      .filter((s) => s.length >= 2);

    const companySeg = segments.find((s) =>
      /(?:gmbh|ag\b|kg\b|ohg|ug\b|inc\.|ltd\.|llc|corp\.|e\.v\.|mbh|gbr|se\b|co\.)/i.test(s),
    );
    const nameSeg = segments.find((s) => s !== companySeg && !/^\d{5}/.test(s));
    const jobSeg = segments.find(
      (s) => s !== companySeg && s !== nameSeg && !/^\d{5}/.test(s) && s.length <= 50,
    );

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

  const addrMatch = block.match(/\b(\d{5})\s+([A-ZÄÖÜ][a-zäöüßA-ZÄÖÜ\s-]{2,30})/);
  const streetLine = lines.find((l) => /(?:str\.|straße|strasse|weg|allee|platz|ring)\s+\d+/i.test(l));
  const bdayMatch = block.match(
    /(?:geburtstag|geb\.|birthday|dob)\s*:?\s*(\d{1,2}\.\d{1,2}\.\d{4}|\d{4}-\d{2}-\d{2})/i,
  );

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

  return normalizeContact(
    {
      fullName: nameLine,
      company: companyLine,
      jobTitle: jobLine,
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
 */
export function parseUnstructuredTextHeuristic(
  text: string,
  sourceFile: string,
  defaultCountryCode?: string,
): Contact[] {
  const normalized = text.replace(/\r\n/g, '\n').trim();
  if (!normalized) return [];

  const blocks = normalized
    .split(/\n\s*(?:---+|\*\*\*+|===+)\s*\n|\n{2,}/)
    .map((b) => b.trim())
    .filter(Boolean);

  const contacts: Contact[] = [];

  for (const block of blocks) {
    const lines = block
      .split('\n')
      .map((l) => l.trim())
      .filter(Boolean);

    const standaloneContactLines = lines.filter((l) => {
      const hasEmail = /[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/.test(l);
      const hasPhone = /(?:\+|00)?\d[\d\s()/.-]{6,}\d/.test(l);
      if (!hasEmail && !hasPhone) return false;
      const stripped = l
        .replace(/[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/g, ' ')
        .replace(/(?:\+|00)?\d[\d\s()/.-]{6,}\d/g, ' ')
        .replace(/(?:https?:\/\/|www\.)[^\s,;<>]+/gi, ' ')
        .replace(/\b(?:tel(?:efon)?|mobil(?:e)?|handy|fax|telefax|phone|e-?mail|mail|web(?:site)?)\b:?/gi, ' ')
        .replace(/[^a-zA-ZäöüßÄÖÜ]/g, '');
      return stripped.length >= 3;
    });

    const linesWithOnlyEmail = lines.filter(
      (l) => /^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$/.test(l),
    );

    // Kompakte Mehrzeilen-Liste (z. B. aus PDF/Word/PPTX-Tabelle ohne Leerzeilen)
    if (
      standaloneContactLines.length >= 2 ||
      (linesWithOnlyEmail.length >= 2 && linesWithOnlyEmail.length === lines.length)
    ) {
      for (const line of lines) {
        const c = parseSingleBlockToContact(line, sourceFile, defaultCountryCode);
        if (c) contacts.push(c);
      }
      continue;
    }

    const c = parseSingleBlockToContact(block, sourceFile, defaultCountryCode);
    if (c) contacts.push(c);
  }

  return contacts;
}
