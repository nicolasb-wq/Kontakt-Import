/**
 * @file fileProcessor.ts
 * @description Zentraler Frontend-Dateiverarbeitungs-Service der Desktop- und Web-App.
 * Führt strukturierte Parser (CSV/XLSX/ODS/VCF/LDIF/JSON/XML/EML), lokale QR-Dekodierung (jsQR),
 * lokale Dokumentauslese über Electron-IPC (`window.kontaktDesktop.extractDocument` / `inspectAccdb`)
 * sowie Offline-Heuristiken aus `@kontakt-import/shared` konsequent zuerst 100 % offline aus.
 * Nur wenn lokal keine Kontakte erkannt wurden und (bei Dokumenten) explizit ein Backend via
 * `VITE_BACKEND_URL` konfiguriert ist bzw. bei Bild-Visitenkarten ohne QR-Code, wird das Backend
 * als Fallback angefragt. Verknüpft `UploadStep.tsx`/`App.tsx` mit `@kontakt-import/shared` und `electron/main.ts`.
 */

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

/** Konfigurierte oder lokale Standard-URL des optionalen KI-/OCR-Backends (ohne abschließenden Slash). */
export const BACKEND_URL = (
  import.meta.env.VITE_BACKEND_URL || 'http://localhost:4000'
).replace(/\/$/, '');

/** Gibt an, ob explizit ein Backend via `VITE_BACKEND_URL` für Text-Nachanalyse konfiguriert wurde. */
const HAS_EXPLICIT_BACKEND = Boolean(import.meta.env.VITE_BACKEND_URL?.trim());

/** `localStorage`-Schlüssel zum Persistieren benutzerdefinierter Spalten-Mapping-Vorlagen. */
const PRESETS_KEY = 'kontakt_import_mapping_presets_v1';
/** Dateiendungen tabellarischer Formate, die lokal geparst und im Mapping-Dialog geprüft werden. */
const TABULAR_EXTENSIONS = new Set(['csv', 'tsv', 'xlsx', 'xls', 'xlsm', 'xlsb', 'ods']);
/** Microsoft-Access-Endungen, die über `inspectAccdb` (Electron-IPC oder Backend) gelesen werden. */
const ACCESS_EXTENSIONS = new Set(['accdb', 'mdb']);

/** Fortschrittszustand für die Dateiscan-Fortschrittsanzeige in `UploadStep.tsx`. */
export interface ScanProgress {
  /** 1-basierter Index der aktuell verarbeiteten Datei. */
  current: number;
  /** Gesamtzahl aller Dateien in diesem Scan-Batch. */
  total: number;
  /** Dateiname der gerade geprüften Datei. */
  currentFile: string;
}

/** Ergebnis eines gesamten Datei- oder Zwischenablage-Scanlaufs für `App.tsx`. */
export interface ProcessedBatch {
  /** Direkt aus strukturierten Formaten oder Heuristiken gewonnene Kontakte. */
  contacts: Contact[];
  /** Tabellen und Access-Blätter, die noch eine interaktive Spaltenzuordnung benötigen. */
  pendingTables: TabularInspection[];
  /** Benutzerhinweise und Fehlerbeschreibungen zu einzelnen Dateien. */
  notices: string[];
  /** Herkunftsnachweise je verarbeiteter Datei inklusive verwendeter Erkennungsmethode. */
  sources: Array<{ name: string; count: number; mode: 'local' | 'ai' | 'heuristic' }>;
  /** `true`, falls der Nutzer den Vorgang über das `AbortSignal` abgebrochen hat. */
  aborted?: boolean;
  /** Anzahl der bis zum Abschluss oder Abbruch bereits abgearbeiteten Dateien. */
  processedCount: number;
}

/** Optionale Steuerungsparameter für `processUploadedFiles` (Abbruchsignal, Passwörter, Fortschritt). */
export interface ProcessFilesOptions {
  /** Signal eines `AbortController` zum sofortigen Abbrechen laufender Scans. */
  signal?: AbortSignal;
  /** Optionale Access-Datenbankpasswörter, geschlüsselt über `name::size` oder Dateiname. */
  passwordsByFile?: Record<string, string>;
  /** Callback zur Aktualisierung des Fortschrittsbalkens vor jeder Datei. */
  onProgress?: (progress: ScanProgress) => void;
}

/**
 * Prüft plattformübergreifend, ob ein Fehler durch einen bewussten Nutzerabbruch (`AbortController`) entstand.
 * @param err Abgefangenes Fehlerobjekt.
 * @returns `true`, wenn es sich um ein `AbortError` (Browser-`DOMException` oder Node/Fetch-`Error`) handelt.
 */
function isAbortError(err: unknown): boolean {
  return (
    (err instanceof DOMException && err.name === 'AbortError') ||
    (err instanceof Error && err.name === 'AbortError')
  );
}

/**
 * Dekodiert lokal auf einem HTML-Canvas einen QR-Code aus einem Bild (vCard / MECARD) – 100 % offline.
 * Wichtig für Datenschutz und Offline-Betrieb, da Visitenkarten mit QR-Code das Gerät nicht verlassen.
 * @param file Hochgeladene Bilddatei.
 * @returns Dekodierter QR-Text oder `null`, falls kein QR-Code enthalten ist oder kein DOM existiert.
 */
export async function decodeQrFromImageFile(file: File): Promise<string | null> {
  // Im reinen Node-/Test-Kontext ohne DOM/Canvas sofort abbrechen, um Laufzeitfehler zu vermeiden
  if (typeof document === 'undefined' || typeof createImageBitmap !== 'function') {
    return null;
  }
  // Bild-Dekodierung und Canvas-Zugriff absichern, damit defekte Bilddateien keinen Batch-Abbruch verursachen
  try {
    const bitmap = await createImageBitmap(file);
    // Große Smartphone-Fotos auf max. 1600 px Kantenlänge skalieren: schont RAM und stabilisiert jsQR
    const maxDim = 1600;
    const scale = Math.min(1, maxDim / Math.max(bitmap.width, bitmap.height));
    const width = Math.max(1, Math.round(bitmap.width * scale));
    const height = Math.max(1, Math.round(bitmap.height * scale));

    const canvas = document.createElement('canvas');
    canvas.width = width;
    canvas.height = height;
    const ctx = canvas.getContext('2d');
    // Ohne 2D-Rendering-Kontext kann kein Pixelbuffer für `jsQR` gelesen werden
    if (!ctx) return null;
    ctx.drawImage(bitmap, 0, 0, width, height);
    const imageData = ctx.getImageData(0, 0, width, height);
    // Sowohl normale als auch invertierte QR-Codes (z. B. weiß auf dunkel) erkennen
    const code = jsQR(imageData.data, width, height, { inversionAttempts: 'attemptBoth' });
    return code?.data?.trim() || null;
  } catch {
    return null;
  }
}

/**
 * Verarbeitet alle hochgeladenen Dateien sequenziell mit Offline-First-Priorität.
 * Tabellen und Access-Datenbanken landen im Spalten-Mapping (`pendingTables`),
 * während strukturierte Formate und lokale Dokumente direkt Kontakte liefern.
 * @param files Liste der zu verarbeitenden Dateien aus der Upload-Warteschlange.
 * @param defaultCountryCode Optionaler Standard-Ländercode (z. B. `+49`) für Rufnummern ohne Vorwahl.
 * @param options Abbruchsignal, Access-Passwörter und Fortschritts-Callback.
 * @returns Zusammengefasste Kontakte, offene Tabellen, Hinweise und Verarbeitungszähler.
 */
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

  // Alle Warteschlangen-Dateien nacheinander verarbeiten und vor jeder Datei das Stopp-Signal prüfen
  for (let i = 0; i < files.length; i++) {
    // Sofort sauber beenden, falls der Nutzer in `UploadStep` auf Stop geklickt hat
    if (signal?.aborted) {
      aborted = true;
      notices.push('Scan-Vorgang durch Nutzer gestoppt.');
      break;
    }

    const file = files[i];
    onProgress?.({ current: i + 1, total: files.length, currentFile: file.name });

    const kind = classifyFile(file.name);
    const ext = getFileExtension(file.name);
    // Eindeutiger Schlüssel passend zu `UploadStep.tsx` für dateispezifische Access-Passwörter
    const uniqueFileKey = `${file.name}::${file.size}`;

    // Jede Datei einzeln kapseln, damit ein defektes Dokument den restlichen Stapel nicht stoppt

    try {
      // 1. Access-Datenbanken lokal (Electron) oder über Backend auslesen
      if (ACCESS_EXTENSIONS.has(ext)) {
        // Zuerst das dateispezifische Passwort (`name::size`), danach Fallback per Dateiname suchen
        const password =
          passwordsByFile?.[uniqueFileKey]?.trim() ||
          passwordsByFile?.[file.name]?.trim() ||
          undefined;
        // In Electron läuft die Access-Auslese 100 % lokal über `mdb-reader`; nur im reinen Webbrowser per Backend
        if (window.kontaktDesktop?.inspectAccdb) {
          const buf = new Uint8Array(await file.arrayBuffer());
          const extracted = await window.kontaktDesktop.inspectAccdb({
            fileName: file.name,
            bytes: buf,
            password,
          });
          const inspection = inspectRawSheets(file.name, extracted.sheets, 'accdb');
          // Nur Access-Datenbanken mit mindestens einer nutzbaren Tabelle ins Spalten-Mapping legen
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
          // Optionales Datenbankpasswort nur mitsenden, wenn vom Nutzer angegeben
          if (password) formData.append('password', password);
          const res = await fetch(`${BACKEND_URL}/api/extract/accdb`, {
            method: 'POST',
            body: formData,
            signal,
          });
          // HTTP-Fehler des Backends sauber mit Servermeldung weiterreichen
          if (!res.ok) {
            const err = (await res.json().catch(() => ({}))) as { error?: string };
            throw new Error(err.error || `Backend HTTP ${res.status}`);
          }
          const inspection = (await res.json()) as TabularInspection;
          // Prüfen, ob mindestens eine Tabelle erkannt wurde, bevor der Mapping-Dialog geöffnet wird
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

      // 2. Tabellenformate (CSV, TSV, Excel, ODS) immer lokal im Browser/Desktop inspizieren
      if (TABULAR_EXTENSIONS.has(ext)) {
        const buf = await file.arrayBuffer();
        const inspection = inspectTabularBuffer(buf, file.name);
        // Leere Tabellenblätter mit Hinweis melden, befüllte Tabellen für den Mapping-Dialog vormerken
        if (inspection.sheets.length === 0) {
          notices.push(`In "${file.name}" wurden keine auslesbaren Zeilen gefunden.`);
        } else {
          pendingTables.push(inspection);
        }
        processedCount++;
        continue;
      }

      // 3. Strukturierte Kontaktformate (vCard, LDIF, JSON, XML) 100 % offline parsen
      if (kind === 'structured' || ext === 'xml') {
        const buf = await file.arrayBuffer();
        const decoded = decodeTextBuffer(buf);
        let parsed: Contact[] = [];

        // Je nach Dateiendung den spezialisierten Offline-Parser aus `@kontakt-import/shared` wählen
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

      // 4. Bilder zuerst offline per QR-Code prüfen, nur sonst optional ans Vision-Backend senden
      if (kind === 'image') {
        // Zuerst lokal auf QR-Code prüfen (vCard / MECARD) — 100 % offline
        const qrPayload = await decodeQrFromImageFile(file);
        // Falls ein QR-Payload gefunden wurde, direkt nach MECARD- oder vCard-Syntax parsen
        if (qrPayload) {
          const qrContacts = /^MECARD:/i.test(qrPayload)
            ? parseMeCardText(qrPayload, `${file.name} (QR)`, defaultCountryCode)
            : /BEGIN:VCARD/i.test(qrPayload)
              ? parseVCardText(qrPayload, `${file.name} (QR)`, defaultCountryCode)
              : [];
          // Bei gültigen QR-Kontakten ist keine Bildübertragung an das KI-Vision-Backend mehr nötig
          if (qrContacts.length > 0) {
            allContacts.push(...qrContacts);
            sources.push({ name: `${file.name} (QR)`, count: qrContacts.length, mode: 'local' });
            processedCount++;
            continue;
          }
        }

        // Kein QR-Code -> Backend KI-Vision für Foto/Visitenkarte
        const formData = new FormData();
        formData.append('file', file);
        // Optionalen Vision-Upload absichern, damit fehlendes Backend eine verständliche Meldung erzeugt
        try {
          const res = await fetch(`${BACKEND_URL}/api/extract/file`, {
            method: 'POST',
            body: formData,
            signal,
          });
          // Serverfehler mit konkretem Status/Text melden
          if (!res.ok) {
            const err = (await res.json().catch(() => ({}))) as { error?: string };
            throw new Error(err.error || `Backend HTTP ${res.status}`);
          }
          const data = (await res.json()) as ExtractResponse;
          // Alle vom KI-Backend gelieferten Rohkontakte einheitlich normalisieren und mit Vorwahl ergänzen
          const normalized = (data.contacts ?? []).map((c) =>
            normalizeContact(c, file.name, defaultCountryCode),
          );
          allContacts.push(...normalized);
          sources.push({ name: file.name, count: normalized.length, mode: data.mode });
          // Eventuelle Backend-Warnungen für die UI-Anzeige übernehmen
          if (data.warnings?.length) notices.push(...data.warnings);
        } catch (err) {
          // Bewussten Nutzerabbruch weiter nach oben werfen, um die äußere Dateischleife zu stoppen
          if (isAbortError(err)) throw err;
          const msg = err instanceof Error ? err.message : String(err);
          notices.push(
            `Foto "${file.name}" enthält keinen QR-Code und KI-Vision war nicht erreichbar (${msg}).`,
          );
        }
        processedCount++;
        continue;
      }

      // 5. EML-Dateien zuerst vollständig lokal (inkl. Multipart & vCard-Anhang) analysieren
      let extractedLocally = false;
      // E-Mail-Rohdateien (`.eml`) zunächst strukturell auf Header und vCard-Anhänge prüfen
      if (ext === 'eml') {
        extractedLocally = true;
        const buf = await file.arrayBuffer();
        const emlContacts = parseEmlText(decodeTextBuffer(buf).text, file.name, defaultCountryCode);
        // Nur abkürzen, wenn der EML-Parser direkt Kontakte extrahieren konnte; sonst Text-Heuristik folgen lassen
        if (emlContacts.length > 0) {
          allContacts.push(...emlContacts);
          sources.push({ name: file.name, count: emlContacts.length, mode: 'local' });
          processedCount++;
          continue;
        }
      }

      // 6. Universelle lokale Dokumenten-Extraktion: PDF, DOCX, ODT, PPTX, MSG, RTF, HTML, TXT, MD, LOG
      let localText = '';
      // Formatabhängig lokal im Renderer oder über Electron-Main-Prozess in durchsuchbaren Text umwandeln
      if (ext === 'rtf') {
        extractedLocally = true;
        const buf = await file.arrayBuffer();
        localText = stripRtfToText(new TextDecoder('latin1').decode(buf));
      } else if (ext === 'html' || ext === 'htm') {
        extractedLocally = true;
        const buf = await file.arrayBuffer();
        localText = stripHtmlToText(decodeTextBuffer(buf).text);
      } else if (window.kontaktDesktop?.extractDocument) {
        extractedLocally = true;
        const buf = new Uint8Array(await file.arrayBuffer());
        const extracted = await window.kontaktDesktop.extractDocument({
          fileName: file.name,
          bytes: buf,
        });
        localText = extracted.text ?? '';
      } else if (ext === 'txt' || ext === 'md' || ext === 'eml' || ext === 'log') {
        extractedLocally = true;
        const buf = await file.arrayBuffer();
        localText = decodeTextBuffer(buf).text;
      }

      // Vorhandenen extrahierten Text zuerst IMMER lokal via Heuristik verarbeiten (100 % offline)
      if (localText.trim()) {
        const offline = parseUnstructuredTextHeuristic(localText, file.name, defaultCountryCode);
        // Sobald die lokale Offline-Heuristik Kontakte findet, Datei direkt abschließen
        if (offline.length > 0) {
          allContacts.push(...offline);
          sources.push({ name: file.name, count: offline.length, mode: 'local' });
          processedCount++;
          continue;
        }

        // Nur falls lokal 0 Kontakte gefunden wurden UND explizit ein Backend konfiguriert ist, nachanalysieren
        if (HAS_EXPLICIT_BACKEND) {
          // Optionale Text-Nachanalyse per Backend gegen Netzwerk- oder Serverfehler absichern
          try {
            const res = await fetch(`${BACKEND_URL}/api/extract/text`, {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({ text: localText, sourceFile: file.name }),
              signal,
            });
            // Nur erfolgreiche Backend-Antworten auswerten; Fehler fallen still auf 0 lokale Treffer zurück
            if (res.ok) {
              const data = (await res.json()) as ExtractResponse;
              // Rohkontakte aus der KI-Textanalyse einheitlich normalisieren
              const normalized = (data.contacts ?? []).map((c) =>
                normalizeContact(c, file.name, defaultCountryCode),
              );
              allContacts.push(...normalized);
              sources.push({ name: file.name, count: normalized.length, mode: data.mode });
              processedCount++;
              continue;
            }
          } catch (err) {
            // Abbruch durch den Nutzer nach oben propagieren, damit die Dateischleife beendet wird
            if (isAbortError(err)) throw err;
            // Stiller Offline-Fallback ohne Fehler
          }
        }

        sources.push({ name: file.name, count: 0, mode: 'local' });
        processedCount++;
        continue;
      }

      // Leere lokal gelesene Dokumente (PDF/DOCX/TXT/HTML/RTF/MSG/EML) niemals ans Backend hochladen
      if (extractedLocally) {
        notices.push(`In "${file.name}" wurden keine auslesbaren Kontaktdaten gefunden.`);
        sources.push({ name: file.name, count: 0, mode: 'local' });
        processedCount++;
        continue;
      }

      // Letzter Fallback ausschließlich für reine Webbrowser-Umgebung bei Binärdokumenten ohne IPC
      const formData = new FormData();
      formData.append('file', file);
      const res = await fetch(`${BACKEND_URL}/api/extract/file`, {
        method: 'POST',
        body: formData,
        signal,
      });
      // HTTP-Fehler des Fallback-Backends mit Fehlertext weiterreichen
      if (!res.ok) {
        const err = (await res.json().catch(() => ({}))) as { error?: string };
        throw new Error(err.error || `Backend HTTP ${res.status}`);
      }
      const data = (await res.json()) as ExtractResponse;
      // Vom Web-Backend erkannte Kontakte normalisieren und Standard-Vorwahl ergänzen
      const normalized = (data.contacts ?? []).map((c) =>
        normalizeContact(c, file.name, defaultCountryCode),
      );
      allContacts.push(...normalized);
      sources.push({ name: file.name, count: normalized.length, mode: data.mode });
      // Eventuelle Hinweise des Backends für die Anzeige im Upload-Schritt sammeln
      if (data.warnings?.length) notices.push(...data.warnings);
      processedCount++;
    } catch (err) {
      // Bei Nutzerabbruch die Schleife abbrechen und bereits gesammelte Ergebnisse zurückgeben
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

/**
 * Analysiert frei eingefügten Text (E-Mail-Signaturen, Notizen) konsequent offline-first.
 * Erst wenn die lokale Heuristik 0 Kontakte findet, wird das Backend als Fallback angefragt.
 * @param text Eingefügter Rohtext.
 * @param sourceLabel Anzeigename der Quelle.
 * @param defaultCountryCode Optionaler Standard-Ländercode.
 * @param signal Optionales Abbruchsignal.
 * @returns Extrahierte Kontakte samt Quelle und Modus.
 */
export async function processPastedText(
  text: string,
  sourceLabel = 'Zwischenablage',
  defaultCountryCode?: string,
  signal?: AbortSignal,
): Promise<ProcessedBatch> {
  // 1. Zuerst immer die schnelle lokale Offline-Heuristik ausführen
  const localContacts = parseUnstructuredTextHeuristic(text, sourceLabel, defaultCountryCode);
  // Sobald die lokale Mustererkennung Treffer liefert, sofort ohne Netzwerkaufruf zurückgeben
  if (localContacts.length > 0) {
    return {
      contacts: localContacts,
      pendingTables: [],
      notices: [],
      sources: [{ name: sourceLabel, count: localContacts.length, mode: 'heuristic' }],
      processedCount: 1,
    };
  }

  // 2. Erst wenn lokal 0 Kontakte erkannt wurden, optional auf das Backend ausweichen
  try {
    const res = await fetch(`${BACKEND_URL}/api/extract/text`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ text, sourceFile: sourceLabel }),
      signal,
    });
    // Nur erfolgreiche Backend-Antworten übernehmen; sonst auf den Standard-Hinweis zurückfallen
    if (res.ok) {
      const data = (await res.json()) as ExtractResponse;
      // Vom Backend gelieferte Rohkontakte einheitlich normalisieren und um Vorwahl ergänzen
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
    // Bewussten Abbruch sauber als `aborted: true` kennzeichnen, statt eine Fehlermeldung zu zeigen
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
    // Stiller Offline-Fallback ohne Netzwerkfehler
  }

  return {
    contacts: [],
    pendingTables: [],
    notices: ['Keine eindeutigen Kontaktdaten im eingefügten Text gefunden.'],
    sources: [{ name: sourceLabel, count: 0, mode: 'heuristic' }],
    processedCount: 1,
  };
}

/**
 * Lädt gespeicherte Spalten-Mapping-Vorlagen sicher aus dem `localStorage`.
 * @returns Array gültiger `MappingPreset`-Einträge (bei leerem oder defektem Speicher `[]`).
 */
export function loadMappingPresets(): MappingPreset[] {
  // Lesen und JSON-Parsing gegen korrupte Speicherinhalte oder gesperrten Storage absichern
  try {
    const raw = localStorage.getItem(PRESETS_KEY);
    // Wenn noch keine Vorlagen angelegt wurden, leeres Array zurückgeben
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? (parsed as MappingPreset[]) : [];
  } catch {
    return [];
  }
}

/**
 * Speichert eine Spalten-Mapping-Vorlage (max. 25 Einträge) überschreibungsfrei nach Namen.
 * @param preset Neu anzulegende oder aktualisierte Mapping-Vorlage.
 * @returns Aktualisierte Vorlagenliste nach dem Speichern.
 */
export function saveMappingPreset(preset: MappingPreset): MappingPreset[] {
  // Namensgleiche alte Vorlage entfernen, damit das aktualisierte Preset an erster Stelle steht
  const existing = loadMappingPresets().filter((p) => p.name !== preset.name);
  const next = [preset, ...existing].slice(0, 25);
  localStorage.setItem(PRESETS_KEY, JSON.stringify(next));
  return next;
}

/**
 * Entfernt eine gespeicherte Spalten-Mapping-Vorlage anhand ihrer eindeutigen ID.
 * @param id ID der zu löschenden Vorlage.
 * @returns Verbleibende Vorlagenliste nach dem Löschen.
 */
export function deleteMappingPreset(id: string): MappingPreset[] {
  // Vorlage mit der angegebenen ID aus der Liste herausfiltern
  const next = loadMappingPresets().filter((p) => p.id !== id);
  localStorage.setItem(PRESETS_KEY, JSON.stringify(next));
  return next;
}

/**
 * Erzeugt realistische deutschsprachige Beispielkontakte für den schnellen Demo-Testlauf.
 * Enthält bewusst auch eine Datei-Dublette (`Markus Hoffmann`) und einen Outlook-Bestandskontakt
 * (`Anna Weber`), damit die Duplikat- und Smart-Merge-Funktion direkt erlebbar ist.
 * @returns Normalisierte Beispielkontakte mit zugeordneten Quelldateinamen.
 */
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

  // Alle Beispieldatensätze normalisieren und auf die beiden Demo-Quellen verteilen
  return rawSamples.map((s, idx) =>
    normalizeContact(s, idx === 2 ? 'Visitenkarte_Becker.jpg' : 'Messekontakte_2026.xlsx'),
  );
}
