import jsQR from 'jsqr';
import {
  classifyFile,
  decodeTextBuffer,
  getFileExtension,
  inspectRawSheets,
  inspectTabularBuffer,
  normalizeContact,
  parseEmlText,
  parseJsonText,
  parseLdifText,
  parseMeCardText,
  parseUnstructuredTextHeuristic,
  parseVCardText,
  parseXmlContacts,
  stripHtmlToText,
  stripRtfToText,
  type Contact,
  type ExtractResponse,
  type MappingPreset,
  type TabularInspection,
} from '@kontakt-import/shared';

export const BACKEND_URL = (
  import.meta.env.VITE_BACKEND_URL || 'http://localhost:4000'
).replace(/\/$/, '');

const PRESETS_KEY = 'kontakt_import_mapping_presets_v1';
const TABULAR_EXTENSIONS = new Set(['csv', 'tsv', 'xlsx', 'xls', 'xlsm', 'xlsb', 'ods']);
const ACCESS_EXTENSIONS = new Set(['accdb', 'mdb']);

export interface ScanProgress {
  current: number;
  total: number;
  currentFile: string;
}

export interface ProcessedBatch {
  contacts: Contact[];
  pendingTables: TabularInspection[];
  notices: string[];
  sources: Array<{ name: string; count: number; mode: 'local' | 'ai' | 'heuristic' }>;
  aborted?: boolean;
  processedCount: number;
}

export interface ProcessFilesOptions {
  signal?: AbortSignal;
  passwordsByFile?: Record<string, string>;
  onProgress?: (progress: ScanProgress) => void;
}

function isAbortError(err: unknown): boolean {
  return (
    (err instanceof DOMException && err.name === 'AbortError') ||
    (err instanceof Error && err.name === 'AbortError')
  );
}

/**
 * Dekodiert lokal auf einem Canvas einen QR-Code aus einem Bild (vCard / MECARD) – 100 % offline.
 */
export async function decodeQrFromImageFile(file: File): Promise<string | null> {
  if (typeof document === 'undefined' || typeof createImageBitmap !== 'function') {
    return null;
  }
  try {
    const bitmap = await createImageBitmap(file);
    const maxDim = 1600;
    const scale = Math.min(1, maxDim / Math.max(bitmap.width, bitmap.height));
    const width = Math.max(1, Math.round(bitmap.width * scale));
    const height = Math.max(1, Math.round(bitmap.height * scale));

    const canvas = document.createElement('canvas');
    canvas.width = width;
    canvas.height = height;
    const ctx = canvas.getContext('2d');
    if (!ctx) return null;
    ctx.drawImage(bitmap, 0, 0, width, height);
    const imageData = ctx.getImageData(0, 0, width, height);
    const code = jsQR(imageData.data, width, height, { inversionAttempts: 'attemptBoth' });
    return code?.data?.trim() || null;
  } catch {
    return null;
  }
}

export async function processUploadedFiles(
  files: File[],
  defaultCountryCode?: string,
  options?: ProcessFilesOptions,
): Promise<ProcessedBatch> {
  const allContacts: Contact[] = [];
  const pendingTables: TabularInspection[] = [];
  const notices: string[] = [];
  const sources: ProcessedBatch['sources'] = [];
  let aborted = false;
  let processedCount = 0;

  const { signal, passwordsByFile, onProgress } = options ?? {};

  for (let i = 0; i < files.length; i++) {
    if (signal?.aborted) {
      aborted = true;
      notices.push('Scan-Vorgang durch Nutzer gestoppt.');
      break;
    }

    const file = files[i];
    onProgress?.({ current: i + 1, total: files.length, currentFile: file.name });

    const kind = classifyFile(file.name);
    const ext = getFileExtension(file.name);

    try {
      if (ACCESS_EXTENSIONS.has(ext)) {
        const password = passwordsByFile?.[file.name]?.trim() || undefined;
        if (window.kontaktDesktop?.inspectAccdb) {
          const buf = new Uint8Array(await file.arrayBuffer());
          const extracted = await window.kontaktDesktop.inspectAccdb({
            fileName: file.name,
            bytes: buf,
            password,
          });
          const inspection = inspectRawSheets(file.name, extracted.sheets, 'accdb');
          if (inspection.sheets.length === 0) {
            notices.push(
              `In der Access-Datenbank "${file.name}" wurden keine Kontakttabellen gefunden.`,
            );
          } else {
            pendingTables.push(inspection);
          }
        } else {
          const formData = new FormData();
          formData.append('file', file);
          if (password) formData.append('password', password);
          const res = await fetch(`${BACKEND_URL}/api/extract/accdb`, {
            method: 'POST',
            body: formData,
            signal,
          });
          if (!res.ok) {
            const err = (await res.json().catch(() => ({}))) as { error?: string };
            throw new Error(err.error || `Backend HTTP ${res.status}`);
          }
          const inspection = (await res.json()) as TabularInspection;
          if (inspection.sheets.length === 0) {
            notices.push(
              `In der Access-Datenbank "${file.name}" wurden keine Kontakttabellen gefunden.`,
            );
          } else {
            pendingTables.push(inspection);
          }
        }
        processedCount++;
        continue;
      }

      if (TABULAR_EXTENSIONS.has(ext)) {
        const buf = await file.arrayBuffer();
        const inspection = inspectTabularBuffer(buf, file.name);
        if (inspection.sheets.length === 0) {
          notices.push(`In "${file.name}" wurden keine auslesbaren Zeilen gefunden.`);
        } else {
          pendingTables.push(inspection);
        }
        processedCount++;
        continue;
      }

      if (kind === 'structured' || ext === 'xml') {
        const buf = await file.arrayBuffer();
        const decoded = decodeTextBuffer(buf);
        let parsed: Contact[] = [];

        if (ext === 'vcf' || ext === 'vcard') {
          parsed = parseVCardText(decoded.text, file.name, defaultCountryCode);
        } else if (ext === 'ldif') {
          parsed = parseLdifText(decoded.text, file.name, defaultCountryCode);
        } else if (ext === 'json') {
          parsed = parseJsonText(decoded.text, file.name, defaultCountryCode);
        } else if (ext === 'xml') {
          parsed = parseXmlContacts(decoded.text, file.name, defaultCountryCode);
        }

        allContacts.push(...parsed);
        sources.push({ name: file.name, count: parsed.length, mode: 'local' });
        processedCount++;
        continue;
      }

      if (kind === 'image') {
        // 1. Zuerst lokal auf QR-Code prüfen (vCard / MECARD) — 100 % offline
        const qrPayload = await decodeQrFromImageFile(file);
        if (qrPayload) {
          const qrContacts = /^MECARD:/i.test(qrPayload)
            ? parseMeCardText(qrPayload, `${file.name} (QR)`, defaultCountryCode)
            : /BEGIN:VCARD/i.test(qrPayload)
              ? parseVCardText(qrPayload, `${file.name} (QR)`, defaultCountryCode)
              : [];
          if (qrContacts.length > 0) {
            allContacts.push(...qrContacts);
            sources.push({ name: `${file.name} (QR)`, count: qrContacts.length, mode: 'local' });
            processedCount++;
            continue;
          }
        }

        // 2. Kein QR-Code -> Backend KI-Vision für Foto/Visitenkarte
        const formData = new FormData();
        formData.append('file', file);
        try {
          const res = await fetch(`${BACKEND_URL}/api/extract/file`, {
            method: 'POST',
            body: formData,
            signal,
          });
          if (!res.ok) {
            const err = (await res.json().catch(() => ({}))) as { error?: string };
            throw new Error(err.error || `Backend HTTP ${res.status}`);
          }
          const data = (await res.json()) as ExtractResponse;
          const normalized = (data.contacts ?? []).map((c) =>
            normalizeContact(c, file.name, defaultCountryCode),
          );
          allContacts.push(...normalized);
          sources.push({ name: file.name, count: normalized.length, mode: data.mode });
          if (data.warnings?.length) notices.push(...data.warnings);
        } catch (err) {
          if (isAbortError(err)) throw err;
          const msg = err instanceof Error ? err.message : String(err);
          notices.push(
            `Foto "${file.name}" enthält keinen QR-Code und KI-Vision war nicht erreichbar (${msg}).`,
          );
        }
        processedCount++;
        continue;
      }

      if (ext === 'eml') {
        const buf = await file.arrayBuffer();
        const emlContacts = parseEmlText(decodeTextBuffer(buf).text, file.name, defaultCountryCode);
        if (emlContacts.length > 0) {
          allContacts.push(...emlContacts);
          sources.push({ name: file.name, count: emlContacts.length, mode: 'local' });
          processedCount++;
          continue;
        }
      }

      // Universelle Dokumenten-Extraktion: PDF, DOCX, ODT, PPTX, MSG, RTF, HTML, TXT, MD und alle Textformate
      let localText = '';
      if (ext === 'rtf') {
        const buf = await file.arrayBuffer();
        localText = stripRtfToText(new TextDecoder('latin1').decode(buf));
      } else if (ext === 'html' || ext === 'htm') {
        const buf = await file.arrayBuffer();
        localText = stripHtmlToText(decodeTextBuffer(buf).text);
      } else if (window.kontaktDesktop?.extractDocument) {
        const buf = new Uint8Array(await file.arrayBuffer());
        const extracted = await window.kontaktDesktop.extractDocument({
          fileName: file.name,
          bytes: buf,
        });
        localText = extracted.text ?? '';
      } else if (ext === 'txt' || ext === 'md' || ext === 'eml' || ext === 'log') {
        const buf = await file.arrayBuffer();
        localText = decodeTextBuffer(buf).text;
      }

      if (localText.trim()) {
        // Optional über Backend-KI verfeinern, sonst sofort 100 % offline über Heuristik
        try {
          const res = await fetch(`${BACKEND_URL}/api/extract/text`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ text: localText, sourceFile: file.name }),
            signal,
          });
          if (res.ok) {
            const data = (await res.json()) as ExtractResponse;
            const normalized = (data.contacts ?? []).map((c) =>
              normalizeContact(c, file.name, defaultCountryCode),
            );
            allContacts.push(...normalized);
            sources.push({ name: file.name, count: normalized.length, mode: data.mode });
            processedCount++;
            continue;
          }
        } catch (err) {
          if (isAbortError(err)) throw err;
          // Stiller Offline-Fallback ohne Fehler
        }

        const offline = parseUnstructuredTextHeuristic(localText, file.name, defaultCountryCode);
        allContacts.push(...offline);
        sources.push({ name: file.name, count: offline.length, mode: 'local' });
        processedCount++;
        continue;
      }

      // Letzter Fallback: Datei direkt ans Backend (z. B. Browser-Preview ohne Electron)
      const formData = new FormData();
      formData.append('file', file);
      const res = await fetch(`${BACKEND_URL}/api/extract/file`, {
        method: 'POST',
        body: formData,
        signal,
      });
      if (!res.ok) {
        const err = (await res.json().catch(() => ({}))) as { error?: string };
        throw new Error(err.error || `Backend HTTP ${res.status}`);
      }
      const data = (await res.json()) as ExtractResponse;
      const normalized = (data.contacts ?? []).map((c) =>
        normalizeContact(c, file.name, defaultCountryCode),
      );
      allContacts.push(...normalized);
      sources.push({ name: file.name, count: normalized.length, mode: data.mode });
      if (data.warnings?.length) notices.push(...data.warnings);
      processedCount++;
    } catch (err) {
      if (isAbortError(err)) {
        aborted = true;
        notices.push('Scan-Vorgang durch Nutzer gestoppt.');
        break;
      }
      const msg = err instanceof Error ? err.message : String(err);
      notices.push(`Fehler bei "${file.name}": ${msg}`);
      processedCount++;
    }
  }

  return {
    contacts: allContacts,
    pendingTables,
    notices,
    sources,
    aborted,
    processedCount,
  };
}

export async function processPastedText(
  text: string,
  sourceLabel = 'Zwischenablage',
  defaultCountryCode?: string,
  signal?: AbortSignal,
): Promise<ProcessedBatch> {
  try {
    const res = await fetch(`${BACKEND_URL}/api/extract/text`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ text, sourceFile: sourceLabel }),
      signal,
    });
    if (res.ok) {
      const data = (await res.json()) as ExtractResponse;
      const normalized = (data.contacts ?? []).map((c) =>
        normalizeContact(c, sourceLabel, defaultCountryCode),
      );
      return {
        contacts: normalized,
        pendingTables: [],
        notices: data.warnings ?? [],
        sources: [{ name: sourceLabel, count: normalized.length, mode: data.mode }],
        processedCount: 1,
      };
    }
  } catch (err) {
    if (isAbortError(err)) {
      return {
        contacts: [],
        pendingTables: [],
        notices: ['Text-Analyse durch Nutzer gestoppt.'],
        sources: [],
        aborted: true,
        processedCount: 0,
      };
    }
    // Offline-Fallback
  }

  const fallback = parseUnstructuredTextHeuristic(text, sourceLabel, defaultCountryCode);
  return {
    contacts: fallback,
    pendingTables: [],
    notices:
      fallback.length === 0
        ? ['Keine eindeutigen Kontaktdaten im eingefügten Text gefunden.']
        : [],
    sources: [{ name: sourceLabel, count: fallback.length, mode: 'heuristic' }],
    processedCount: 1,
  };
}

export function loadMappingPresets(): MappingPreset[] {
  try {
    const raw = localStorage.getItem(PRESETS_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? (parsed as MappingPreset[]) : [];
  } catch {
    return [];
  }
}

export function saveMappingPreset(preset: MappingPreset): MappingPreset[] {
  const existing = loadMappingPresets().filter((p) => p.name !== preset.name);
  const next = [preset, ...existing].slice(0, 25);
  localStorage.setItem(PRESETS_KEY, JSON.stringify(next));
  return next;
}

export function deleteMappingPreset(id: string): MappingPreset[] {
  const next = loadMappingPresets().filter((p) => p.id !== id);
  localStorage.setItem(PRESETS_KEY, JSON.stringify(next));
  return next;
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
    {
      firstName: 'Markus',
      lastName: 'Hoffmann',
      company: 'Nordwind Solutions GmbH',
      jobTitle: 'Sales',
      emails: [{ address: 'm.hoffmann@nordwind.de' }],
      phones: [{ number: '0171 9988223', type: 'mobile' }],
    },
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
