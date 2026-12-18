import {
  classifyFile,
  getFileExtension,
  normalizeContact,
  parseCsvText,
  parseExcelBuffer,
  parseJsonText,
  parseUnstructuredTextHeuristic,
  parseVCardText,
  type Contact,
  type ExtractResponse,
} from '@kontakt-import/shared';

export const BACKEND_URL = (
  import.meta.env.VITE_BACKEND_URL || 'http://localhost:4000'
).replace(/\/$/, '');

export interface ProcessedBatch {
  contacts: Contact[];
  notices: string[];
  sources: Array<{ name: string; count: number; mode: 'local' | 'ai' | 'heuristic' }>;
}

export async function processUploadedFiles(files: File[]): Promise<ProcessedBatch> {
  const allContacts: Contact[] = [];
  const notices: string[] = [];
  const sources: ProcessedBatch['sources'] = [];

  for (const file of files) {
    const kind = classifyFile(file.name);
    const ext = getFileExtension(file.name);

    try {
      if (kind === 'structured') {
        let parsed: Contact[] = [];
        if (ext === 'xlsx' || ext === 'xls') {
          const buf = await file.arrayBuffer();
          parsed = parseExcelBuffer(buf, file.name);
        } else if (ext === 'vcf' || ext === 'vcard') {
          const text = await file.text();
          parsed = parseVCardText(text, file.name);
        } else if (ext === 'json') {
          const text = await file.text();
          parsed = parseJsonText(text, file.name);
        } else {
          const text = await file.text();
          parsed = parseCsvText(text, file.name);
        }
        allContacts.push(...parsed);
        sources.push({ name: file.name, count: parsed.length, mode: 'local' });
      } else {
        // Unstrukturierte Dateien (PDF, DOCX, TXT) & Bilder über das Backend senden
        const formData = new FormData();
        formData.append('file', file);

        try {
          const res = await fetch(`${BACKEND_URL}/api/extract/file`, {
            method: 'POST',
            body: formData,
          });
          if (!res.ok) {
            const err = (await res.json().catch(() => ({}))) as { error?: string };
            throw new Error(err.error || `Backend HTTP ${res.status}`);
          }
          const data = (await res.json()) as ExtractResponse;
          const normalized = (data.contacts ?? []).map((c) => normalizeContact(c, file.name));
          allContacts.push(...normalized);
          sources.push({ name: file.name, count: normalized.length, mode: data.mode });
          if (data.warnings?.length) {
            notices.push(...data.warnings);
          }
        } catch (backendErr) {
          // Falls Backend lokal nicht läuft und es eine Textdatei ist -> lokaler Fallback
          if (ext === 'txt' || ext === 'md' || ext === 'eml') {
            const text = await file.text();
            const fallback = parseUnstructuredTextHeuristic(text, file.name);
            allContacts.push(...fallback);
            sources.push({ name: file.name, count: fallback.length, mode: 'heuristic' });
            notices.push(
              `Backend nicht erreichbar – "${file.name}" wurde lokal per Heuristik verarbeitet.`,
            );
          } else {
            const msg = backendErr instanceof Error ? backendErr.message : String(backendErr);
            notices.push(`"${file.name}" konnte nicht verarbeitet werden: ${msg}`);
          }
        }
      }
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      notices.push(`Fehler bei "${file.name}": ${msg}`);
    }
  }

  return { contacts: allContacts, notices, sources };
}

export async function processPastedText(
  text: string,
  sourceLabel = 'Zwischenablage',
): Promise<ProcessedBatch> {
  try {
    const res = await fetch(`${BACKEND_URL}/api/extract/text`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ text, sourceFile: sourceLabel }),
    });
    if (res.ok) {
      const data = (await res.json()) as ExtractResponse;
      const normalized = (data.contacts ?? []).map((c) => normalizeContact(c, sourceLabel));
      return {
        contacts: normalized,
        notices: data.warnings ?? [],
        sources: [{ name: sourceLabel, count: normalized.length, mode: data.mode }],
      };
    }
  } catch {
    // Fallback auf lokale Heuristik, wenn Backend nicht läuft
  }

  const fallback = parseUnstructuredTextHeuristic(text, sourceLabel);
  return {
    contacts: fallback,
    notices:
      fallback.length === 0
        ? ['Keine eindeutigen Kontaktdaten im eingefügten Text gefunden.']
        : [],
    sources: [{ name: sourceLabel, count: fallback.length, mode: 'heuristic' }],
  };
}

export function createSampleContacts(): Contact[] {
  const rawSamples: Array<Partial<Contact>> = [
    {
      title: 'Dr.',
      firstName: 'Anna',
      lastName: 'Weber',
      company: 'Nordwind Solutions GmbH',
      department: 'Geschäftsführung',
      jobTitle: 'CEO',
      emails: [{ address: 'anna.weber@nordwind.de' }],
      phones: [
        { number: '+49 170 4455661', type: 'mobile' },
        { number: '+49 40 882210', type: 'business' },
      ],
      addresses: [
        {
          type: 'business',
          street: 'Elbchaussee 42',
          postalCode: '22765',
          city: 'Hamburg',
          country: 'Deutschland',
        },
      ],
      website: 'https://nordwind.de',
      birthday: '1984-06-14',
      notes: 'Kennengelernt auf der Digital-Messe Hamburg',
      categories: ['Messe 2026'],
    },
    {
      firstName: 'Markus',
      lastName: 'Hoffmann',
      company: 'Nordwind Solutions GmbH',
      department: 'Vertrieb',
      jobTitle: 'Key Account Manager',
      emails: [{ address: 'm.hoffmann@nordwind.de' }],
      phones: [{ number: '+49 171 9988223', type: 'mobile' }],
      addresses: [
        {
          type: 'business',
          street: 'Elbchaussee 42',
          postalCode: '22765',
          city: 'Hamburg',
          country: 'Deutschland',
        },
      ],
      categories: ['Messe 2026'],
    },
    {
      firstName: 'Julia',
      lastName: 'Becker',
      company: 'Musterwerk AG',
      department: 'Einkauf',
      jobTitle: 'Leiterin Einkauf',
      emails: [{ address: 'julia.becker@musterwerk.de' }],
      phones: [
        { number: '+49 89 3311220', type: 'business' },
        { number: '+49 172 5544332', type: 'mobile' },
      ],
      addresses: [
        {
          type: 'business',
          street: 'Maximilianstr. 18',
          postalCode: '80539',
          city: 'München',
          country: 'Deutschland',
        },
      ],
      birthday: '1990-11-03',
      notes: 'Interessiert an Angebot im Q2',
    },
    // Absichtliches Datei-Duplikat zum Demonstrieren der Duplikat-Ampel
    {
      firstName: 'Markus',
      lastName: 'Hoffmann',
      company: 'Nordwind Solutions GmbH',
      jobTitle: 'Sales',
      emails: [{ address: 'm.hoffmann@nordwind.de' }],
      phones: [{ number: '0171 9988223', type: 'mobile' }],
    },
    // Kontakt mit Hinweis (fehlende E-Mail/Telefon-Warnung demonstrierbar oder unvollständig)
    {
      firstName: 'Lukas',
      lastName: 'Richter',
      company: 'Alpenblick Consulting',
      jobTitle: 'Senior Berater',
      emails: [{ address: 'lukas.richter@alpenblick.at' }],
      phones: [{ number: '+43 664 1234567', type: 'mobile' }],
      addresses: [
        {
          type: 'business',
          street: 'Kärntner Ring 5',
          postalCode: '1010',
          city: 'Wien',
          country: 'Österreich',
        },
      ],
    },
  ];

  return rawSamples.map((s, idx) =>
    normalizeContact(s, idx === 2 ? 'Visitenkarte_Becker.jpg' : 'Messekontakte_2026.xlsx'),
  );
}
