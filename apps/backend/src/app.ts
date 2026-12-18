/**
 * @file app.ts
 * @description Express-API-Server für optionale KI-Extraktion (Text/Vision), Browser-Preview-Fallbacks,
 * Access-Auslese und E-Mail-Versand.
 *
 * Aufgabe & Wichtigkeit:
 * - Bietet HTTP-Endpunkte für die Browser-Vorschau (`vite`) sowie optionale KI-Text-/Visitenkartenanalyse,
 *   wenn ein `AI_API_KEY` konfiguriert wurde.
 * - Schützt den Server durch eine strikte CORS-Allowlist (inklusive Electron `file://` mit `Origin: null`),
 *   optionales zeitkonstant geprüftes `BACKEND_API_SECRET`, In-Memory-Rate-Limiting und enge Eingabevalidierung,
 *   damit fehlerhafte Clients niemals unbehandelte HTTP-500-Abstürze auslösen.
 *
 * Modul-Zusammenhänge:
 * - Gestartet durch `server.ts` und getestet durch `app.test.ts`.
 * - Delegiert KI-Aufrufe an `aiExtractor.ts` und E-Mail-Fallbacks an `emailService.ts`.
 * - Nutzt die gemeinsamen Parser, Normalisierer und Exporteure aus `@kontakt-import/shared`.
 * - Frontend-Aufrufer: `apps/desktop/src/services/fileProcessor.ts` und `graphClient.ts` (`SaveStep.tsx`).
 */

import crypto from 'node:crypto';
import { createRequire } from 'node:module';
import MsgReaderRaw from '@kenjiuno/msgreader';
import cors from 'cors';
import express, { type Express, type NextFunction, type Request, type Response } from 'express';
import rateLimit from 'express-rate-limit';
import JSZip from 'jszip';
import mammoth from 'mammoth';
import MDBReader from 'mdb-reader';
import multer from 'multer';
import {
  buildContactsFromTable,
  classifyFile,
  contactsToVCard,
  decodeHtmlEntities,
  decodeTextBuffer,
  getFileExtension,
  inspectRawSheets,
  inspectTabularBuffer,
  isValidEmail,
  normalizeContact,
  parseEmlText,
  parseJsonText,
  parseLdifText,
  parseVCardText,
  parseXmlContacts,
  stripHtmlToText,
  stripRtfToText,
  suggestColumnMapping,
  type Contact,
} from '@kontakt-import/shared';
import { extractContactsFromImage, extractContactsFromText, getAiConfig } from './aiExtractor.js';
import { sendVCardEmail } from './emailService.js';

/** CommonJS-`require`-Brücke im ESM-Kontext für CJS-Module wie `pdf-parse`. */
const require = createRequire(import.meta.url);
/** CJS/ESM-Interop für `@kenjiuno/msgreader`, da der Standardimport je nach Bundler verschachtelt sein kann. */
const MsgReader =
  (MsgReaderRaw as unknown as { default?: typeof MsgReaderRaw }).default ?? MsgReaderRaw;

/** Maximale Zeichenlänge für `/api/extract/text`, um Speicher- und API-Missbrauch zu verhindern. */
const MAX_EXTRACT_TEXT_LENGTH = 500_000;

/** Maximale Kontaktanzahl pro E-Mail-Versandanfrage (`/api/send-email`). */
const MAX_EMAIL_CONTACTS = 5000;

/** Zuordnung von Bild-Dateiendungen auf korrekte MIME-Typen (z. B. bei `application/octet-stream`). */
const IMAGE_MIME_BY_EXT: Record<string, string> = {
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  png: 'image/png',
  webp: 'image/webp',
  heic: 'image/heic',
  bmp: 'image/bmp',
  gif: 'image/gif',
};

/** Binäre Tabellenendungen, die nicht über `/api/extract/file` als UTF-8-Text gelesen werden dürfen. */
const BINARY_SPREADSHEET_EXTS = new Set(['xlsx', 'xls', 'xlsm', 'xlsb', 'ods']);
/** Access-Datenbankendungen, für die ein eigener Endpunkt (`/api/extract/accdb`) vorgesehen ist. */
const ACCESS_DB_EXTS = new Set(['accdb', 'mdb']);

/**
 * Dekodiert einen von Multer meist als Latin-1 gelesenen Dateinamen behutsam nach UTF-8,
 * ohne bereits korrekte UTF-8-Strings (mit Umlauten > 0xFF) zu beschädigen.
 * @param originalName Roher Dateiname aus `req.file.originalname`.
 * @returns Sauberer UTF-8-Dateiname (Fallback `'upload'`).
 */
function normalizeUploadedFileName(originalName: string): string {
  // Fehlenden Dateinamen sicher abfangen
  if (!originalName) return 'upload';
  // Falls bereits Zeichen > 0xFF vorkommen, liegt schon ein echter Unicode-String vor
  if (/[\u0100-\uffff]/.test(originalName)) {
    return originalName;
  }
  const decoded = Buffer.from(originalName, 'latin1').toString('utf8');
  return decoded.includes('\ufffd') ? originalName : decoded;
}

/**
 * Extrahiert reinen Text aus einem PDF-Puffer via `pdf-parse`.
 * @param buffer Hochgeladener PDF-Binärpuffer.
 * @returns Extrahierter PDF-Text.
 */
async function extractPdfText(buffer: Buffer): Promise<string> {
  const pdfParse = require('pdf-parse/lib/pdf-parse.js') as (
    buf: Buffer,
  ) => Promise<{ text: string }>;
  const parsed = await pdfParse(buffer);
  return parsed.text ?? '';
}

/**
 * Extrahiert Text aus OpenDocument-Textdateien (`.odt`) — strikt mit Tag-Stripping VOR Entity-Dekodierung,
 * damit maskierte Zeichen wie `&lt;...&gt;` erhalten bleiben.
 * @param buffer Hochgeladener `.odt`-Puffer.
 * @returns Lesbarer Klartext.
 */
async function extractOdtText(buffer: Buffer): Promise<string> {
  const zip = await JSZip.loadAsync(buffer);
  const xml = await zip.file('content.xml')?.async('string');
  // Leere ODT-Datei ohne content.xml frühzeitig abfangen
  if (!xml) return '';
  const stripped = xml
    .replace(/<text:line-break\s*\/>/g, '\n')
    .replace(/<text:tab\s*\/>/g, '\t')
    .replace(/<\/(?:text:p|text:h|table:table-row|table:table-cell)>/g, '\n')
    .replace(/<[^>]+>/g, ' ');
  return decodeHtmlEntities(stripped)
    .replace(/[ \t]+\n/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

/**
 * Extrahiert Text aus PowerPoint-Präsentationen (`.pptx`) — strikt mit Tag-Stripping VOR Entity-Dekodierung.
 * @param buffer Hochgeladener `.pptx`-Puffer.
 * @returns Folientexte in numerischer Reihenfolge mit Trennzeichen.
 */
async function extractPptxText(buffer: Buffer): Promise<string> {
  const zip = await JSZip.loadAsync(buffer);
  // Folien-XMLs aus dem ZIP-Archiv filtern und numerisch aufsteigend sortieren
  const slides = Object.keys(zip.files)
    // Nur nummerierte Folien-XML-Dateien auswählen
    .filter((n) => /^ppt\/slides\/slide\d+\.xml$/i.test(n))
    // Numerisch vergleichen (slide2 vor slide10)
    .sort((a, b) => parseInt(a.match(/\d+/)?.[0] || '0', 10) - parseInt(b.match(/\d+/)?.[0] || '0', 10));
  const out: string[] = [];
  // Alle Folien in numerischer Reihenfolge durchlaufen
  for (const s of slides) {
    const xml = await zip.file(s)?.async('string');
    if (!xml) continue;
    const stripped = xml
      .replace(/<\/a:p>/g, '\n')
      .replace(/<a:br\s*\/>/g, '\n')
      .replace(/<[^>]+>/g, ' ');
    const text = decodeHtmlEntities(stripped)
      .replace(/[ \t]+/g, ' ')
      .replace(/\n{2,}/g, '\n')
      .trim();
    // Nur nicht-leere Folientexte sammeln
    if (text) out.push(text);
  }
  return out.join('\n\n---\n\n');
}

/**
 * Extrahiert Nachrichtentext und Absenderangaben aus Outlook-`.msg`-Dateien.
 * @param buffer Hochgeladener `.msg`-Puffer.
 * @returns Aufbereiteter Text für die Kontaktanalyse.
 */
function extractMsgText(buffer: Buffer): string {
  const reader = new MsgReader(
    new DataView(buffer.buffer, buffer.byteOffset, buffer.byteLength),
  );
  const data = reader.getFileData();
  const body = data.body?.trim()
    ? data.body
    : data.bodyHtml?.trim()
      ? stripHtmlToText(data.bodyHtml)
      : '';
  const senderAddr =
    (data as { senderSmtpAddress?: string; senderEmail?: string }).senderSmtpAddress ||
    data.senderEmail ||
    '';
  const senderBlock = `${data.senderName || ''}\n${senderAddr}`.trim();
  // Nur befüllte Abschnitte (Body und Absender) mit Trenner kombinieren
  return [body, senderBlock].filter(Boolean).join('\n\n---\n\n');
}

/**
 * Prüft im konstanten Zeitvergleich, ob ein vom Client übermitteltes API-Secret mit `BACKEND_API_SECRET` übereinstimmt.
 * Verhindert Timing-Seitenkanäle beim Vergleich geheimer API-Tokens.
 * @param expected Konfiguriertes Secret.
 * @param provided Übermittelter Schlüssel aus `x-api-key` oder `Authorization: Bearer ...`.
 * @returns `true`, wenn beide Schlüssel exakt gleich lang und identisch sind.
 */
function constantTimeTokenMatch(expected: string, provided: string): boolean {
  const a = Buffer.from(expected, 'utf8');
  const b = Buffer.from(provided, 'utf8');
  // Unterschiedliche Pufferlängen direkt ablehnen, da crypto.timingSafeEqual gleiche Länge verlangt
  if (a.length !== b.length) return false;
  return crypto.timingSafeEqual(a, b);
}

/**
 * Express-Middleware für optionalen Secret-Schutz (`BACKEND_API_SECRET`).
 * Wenn `BACKEND_API_SECRET` nicht gesetzt ist, bleiben lokale Desktop-/Dev-Anfragen ohne Token lauffähig;
 * bei gesetztem Secret muss entweder `x-api-key` oder `Authorization: Bearer ...` übereinstimmen.
 * @param req Eingehender Express-Request.
 * @param res Ausgehende Express-Response.
 * @param next Weiterleitung an den nächsten Middleware-/Routen-Handler.
 */
function optionalBackendSecretAuth(req: Request, res: Response, next: NextFunction): void {
  const configuredSecret = process.env.BACKEND_API_SECRET?.trim();
  // Ohne konfiguriertes Secret lokalen/unauthentifizierten Betrieb zulassen
  if (!configuredSecret) {
    next();
    return;
  }

  const headerKey = req.header('x-api-key')?.trim() || '';
  const authHeader = req.header('authorization')?.trim() || '';
  const bearerToken = authHeader.toLowerCase().startsWith('bearer ')
    ? authHeader.slice(7).trim()
    : '';
  const provided = headerKey || bearerToken;

  // Fehlenden oder ungültigen Schlüssel konsequent mit HTTP 401 abweisen
  if (!provided || !constantTimeTokenMatch(configuredSecret, provided)) {
    res.status(401).json({ error: 'Nicht autorisiert: gültiger API-Schlüssel erforderlich.' });
    return;
  }
  next();
}

/**
 * Prüft eine eingehende HTTP-Origin gegen Electron (`file://` -> `null`/leer),
 * lokale Dev-Server (`localhost` / `127.0.0.1`) und optional konfigurierte `CORS_ORIGIN`-Einträge.
 * @param origin Wert des HTTP-`Origin`-Headers.
 * @returns `true`, wenn die Origin laut Sicherheitsrichtlinie zulässig ist.
 */
function isAllowedCorsOrigin(origin?: string): boolean {
  // Desktop-Electron (`file://` liefert Origin "null" oder keinen Header) und lokale Tools immer erlauben
  if (!origin || origin === 'null') return true;
  // Lokale Entwicklungs-Origins auf localhost / 127.0.0.1 unabhängig vom Port freigeben
  if (/^https?:\/\/(localhost|127\.0\.0\.1)(:\d+)?$/i.test(origin)) return true;

  const configured = process.env.CORS_ORIGIN?.trim();
  // Ohne explizite CORS_ORIGIN-Freigabe alle externen Browser-Origins blockieren
  if (!configured) return false;
  // Wildcard-Freigabe nur bei explizitem `CORS_ORIGIN=*` erlauben
  if (configured === '*') return true;

  // Komma-separierte Allowlist normalisieren und leere Einträge herausfiltern
  const allowedSet = new Set(
    configured
      .split(',')
      // Leerzeichen um einzelne Origins entfernen
      .map((entry) => entry.trim())
      // Leere Einträge (z. B. durch nachgestellte Kommas) verwerfen
      .filter(Boolean),
  );
  return allowedSet.has(origin);
}

/**
 * Erzeugt und konfiguriert die vollständige Express-Anwendung inklusive CORS, Rate-Limiting,
 * Health-Endpunkten, Datei-/Text-Extraktion, Access-DB-Auslese und E-Mail-Versand.
 * @returns Konfigurierte Express-Instanz (bereit für `server.ts` und `app.test.ts`).
 */
export function createApp(): Express {
  const app = express();

  // CORS-Prüfung gegen lokale und explizit konfigurierte Origins aktivieren
  app.use(
    cors({
      origin: (origin, callback) => {
        // Nur zulässige Origins mit Access-Control-Allow-Origin bedienen
        if (isAllowedCorsOrigin(origin)) {
          callback(null, true);
        } else {
          callback(null, false);
        }
      },
    }),
  );
  app.use(express.json({ limit: '10mb' }));

  // Allgemeines Rate-Limit für Extraktions-Endpunkte zum Schutz vor Brute-Force- und KI-Kosten-Missbrauch
  const extractLimiter = rateLimit({
    windowMs: 15 * 60 * 1000,
    limit: 120,
    standardHeaders: 'draft-7',
    legacyHeaders: false,
    message: {
      error: 'Zu viele Extraktions-Anfragen. Bitte warte kurz und versuche es erneut.',
    },
  });

  // Engeres Rate-Limit für den E-Mail-Versand, um Spam-Missbrauch zu verhindern
  const emailLimiter = rateLimit({
    windowMs: 15 * 60 * 1000,
    limit: 30,
    standardHeaders: 'draft-7',
    legacyHeaders: false,
    message: {
      error: 'Zu viele E-Mail-Anfragen. Bitte warte kurz und versuche es erneut.',
    },
  });

  /**
   * Gemeinsamer Health-Handler für `/api/health` und `/health`.
   * Meldet dem Frontend, ob KI-Extraktion (`AI_API_KEY`) und E-Mail-Fallback konfiguriert sind.
   */
  const healthHandler = (_req: Request, res: Response) => {
    const ai = getAiConfig();
    res.json({
      ok: true,
      status: 'ok',
      aiConfigured: Boolean(ai.apiKey),
      emailConfigured: Boolean(process.env.RESEND_API_KEY || process.env.SMTP_HOST),
    });
  };

  app.get('/api/health', healthHandler);
  app.get('/health', healthHandler);

  // In-Memory-Upload-Konfiguration mit 25-MB-Limit pro Datei (ohne temporäre Festplattendateien)
  const upload = multer({
    storage: multer.memoryStorage(),
    limits: {
      fileSize: 25 * 1024 * 1024, // 25 MB pro Datei (inkl. Access Datenbanken)
    },
  });

  // Endpunkt zur Kontaktextraktion aus Rohtext / Zwischenablage (KI oder Heuristik-Fallback)
  app.post('/api/extract/text', extractLimiter, optionalBackendSecretAuth, async (req, res) => {
    try {
      const { text, sourceFile } = (req.body ?? {}) as {
        text?: unknown;
        sourceFile?: unknown;
      };
      // Nicht-Strings und leere Eingaben sauber mit HTTP 400 statt HTTP 500 abweisen
      if (typeof text !== 'string' || !text.trim()) {
        res.status(400).json({ error: 'Kein gültiger Text übergeben.' });
        return;
      }
      // Überlange Texte vor Weiterverarbeitung begrenzen, um RAM- und API-Budgets zu schützen
      if (text.length > MAX_EXTRACT_TEXT_LENGTH) {
        res.status(400).json({
          error: `Text überschreitet die maximale Länge von ${MAX_EXTRACT_TEXT_LENGTH} Zeichen.`,
        });
        return;
      }

      const safeSourceFile =
        typeof sourceFile === 'string' && sourceFile.trim()
          ? sourceFile.trim().slice(0, 200)
          : 'Zwischenablage';

      const result = await extractContactsFromText(text, safeSourceFile);
      res.json(result);
    } catch (err) {
      // Unerwartete Extraktionsfehler als JSON-500-Antwort zurückliefern
      const message =
        err instanceof Error ? err.message : 'Unbekannter Fehler bei der Text-Extraktion.';
      res.status(500).json({ error: message });
    }
  });

  // Endpunkt zum Auslesen von Microsoft-Access-Datenbanken (`.accdb` / `.mdb`) im Browser-/Backend-Modus
  app.post(
    '/api/extract/accdb',
    extractLimiter,
    optionalBackendSecretAuth,
    upload.single('file'),
    async (req, res) => {
      try {
        const file = req.file;
        // Fehlende Datei im Multipart-Upload mit HTTP 400 melden
        if (!file) {
          res.status(400).json({ error: 'Keine Access-Datei übergeben.' });
          return;
        }
        const fileName = normalizeUploadedFileName(file.originalname);
        const rawPw = typeof req.body?.password === 'string' ? req.body.password : undefined;
        const reader = new MDBReader(file.buffer, rawPw ? { password: rawPw } : undefined);
        const rawSheets: Array<{ name: string; rows: string[][] }> = [];

        // Alle Benutzertabellen der Access-Datenbank einzeln auslesen (Systemtabellen überspringen)
        for (const tableName of reader.getTableNames()) {
          if (tableName.startsWith('MSys') || tableName.startsWith('~')) continue;
          // Einzeltabelle isoliert verarbeiten, damit defekte Tabellen nicht den Gesamtimport verhindern
          try {
            const table = reader.getTable(tableName);
            const colNames = table.getColumnNames();
            // Tabellen ohne Spalten direkt übergehen
            if (colNames.length === 0) continue;

            let activeCols = colNames;
            let records: Array<Record<string, unknown>> = [];

            // Zuerst Gesamttabelle lesen; bei problematischen OLE-/Anlage-Spalten spaltenweise prüfen
            try {
              records = table.getData();
            } catch {
              // Einzelne nicht unterstützte Access-Spalten (z. B. OLE/Anlagen) herausfiltern
              activeCols = [];
              for (const col of colNames) {
                try {
                  table.getData({ columns: [col], rowLimit: 1 });
                  activeCols.push(col);
                } catch {
                  // Nicht unterstützte Spalte auslassen
                }
              }
              if (activeCols.length === 0) continue;
              records = table.getData({ columns: activeCols });
            }

            // Leere Tabellen ohne Datensätze nicht in das Ergebnis aufnehmen
            if (records.length === 0) continue;

            const rows = [
              activeCols,
              // Jeden Datensatz in eine String-Zeile konvertieren und Binär-/Datumswerte sicher formatieren
              ...records.map((rec) =>
                // Jede aktive Spalte der Zeile typsicher formatieren
                activeCols.map((col) => {
                  const v = rec[col];
                  if (v === null || v === undefined) return '';
                  if (v instanceof Date)
                    return Number.isNaN(v.getTime()) ? '' : v.toISOString().slice(0, 10);
                  if (Buffer.isBuffer(v) || v instanceof Uint8Array) return '';
                  if (typeof v === 'boolean') return v ? 'Ja' : 'Nein';
                  return String(v).trim();
                }),
              ),
            ];
            rawSheets.push({ name: tableName, rows });
          } catch {
            // Fehlerhafte Einzeltabelle überspringen
          }
        }

        res.json(inspectRawSheets(fileName, rawSheets, 'accdb'));
      } catch (err) {
        // Fehler beim Öffnen der Datenbank (z. B. falsches Passwort) verständlich zurückgeben
        const message =
          err instanceof Error ? err.message : 'Access-Datei konnte nicht gelesen werden.';
        res.status(500).json({ error: message });
      }
    },
  );

  // Endpunkt zur Analyse hochgeladener Dokumente, strukturierter Kontaktdateien und Bilder
  app.post(
    '/api/extract/file',
    extractLimiter,
    optionalBackendSecretAuth,
    upload.single('file'),
    async (req, res) => {
      try {
        const file = req.file;
        // Upload ohne Datei mit HTTP 400 abweisen
        if (!file) {
          res.status(400).json({ error: 'Keine Datei hochgeladen.' });
          return;
        }

        const fileName = normalizeUploadedFileName(file.originalname);
        const kind = classifyFile(fileName);
        const ext = getFileExtension(fileName);

        // Bilder inkl. application/octet-stream sauber über Dateiendung auflösen und an KI-Vision übergeben
        if (kind === 'image') {
          const base64 = file.buffer.toString('base64');
          const mime =
            file.mimetype && file.mimetype.toLowerCase().startsWith('image/')
              ? file.mimetype
              : IMAGE_MIME_BY_EXT[ext] || 'image/jpeg';
          const result = await extractContactsFromImage(base64, mime, fileName);
          res.json(result);
          return;
        }

        // Binäre Access- und Tabellen-Formate niemals als UTF-8-Text interpretieren -> gezielter 400-Hinweis
        if (ACCESS_DB_EXTS.has(ext)) {
          res.status(400).json({
            error:
              'Access-Datenbanken (.accdb/.mdb) bitte über /api/extract/accdb oder den lokalen Desktop-Parser verarbeiten.',
          });
          return;
        }
        if (BINARY_SPREADSHEET_EXTS.has(ext)) {
          res.status(400).json({
            error:
              'Binäre Excel-/Calc-Tabellen (.xlsx/.xls/.ods) werden direkt über den Desktop-/Frontend-Tabellenparser verarbeitet.',
          });
          return;
        }

        // Strukturierte vCard-Dateien direkt über den deterministischen @kontakt-import/shared-Parser auslesen
        if (ext === 'vcf' || ext === 'vcard') {
          const vcfContacts = parseVCardText(decodeTextBuffer(file.buffer).text, fileName);
          res.json({ contacts: vcfContacts, mode: 'heuristic', warnings: [] });
          return;
        }

        // Strukturierte LDIF-Dateien (Thunderbird / LDAP) direkt parsen
        if (ext === 'ldif') {
          const ldifContacts = parseLdifText(decodeTextBuffer(file.buffer).text, fileName);
          res.json({ contacts: ldifContacts, mode: 'heuristic', warnings: [] });
          return;
        }

        // Strukturierte JSON-Kontaktexporte direkt parsen; Syntaxfehler mit HTTP 400 abfangen
        if (ext === 'json') {
          try {
            const jsonContacts = parseJsonText(decodeTextBuffer(file.buffer).text, fileName);
            res.json({ contacts: jsonContacts, mode: 'heuristic', warnings: [] });
          } catch {
            res.status(400).json({ error: `Ungültige JSON-Datei "${fileName}".` });
          }
          return;
        }

        // CSV-/TSV-Tabellen inspizieren und inklusive Kopfzeilen-Erkennung direkt in Kontakte umwandeln
        if (ext === 'csv' || ext === 'tsv') {
          const inspection = inspectTabularBuffer(file.buffer, fileName);
          const sheet = inspection.sheets[0];
          let csvContacts: Contact[] = [];
          // Bei mindestens 2 Zeilen erste Zeile als Kopfzeile interpretieren; bei 1 Zeile kopfzeilenlos raten
          if (sheet && sheet.rows.length > 1) {
            csvContacts = buildContactsFromTable(
              sheet.rows,
              sheet.suggestedMapping,
              true,
              fileName,
            );
          } else if (sheet && sheet.rows.length === 1) {
            const headerlessMap = suggestColumnMapping([], sheet.rows, false);
            csvContacts = buildContactsFromTable(sheet.rows, headerlessMap, false, fileName);
          }
          res.json({ contacts: csvContacts, mode: 'heuristic', warnings: [] });
          return;
        }

        // Strukturierte XML-Kontaktexporte direkt parsen
        if (ext === 'xml') {
          const xmlContacts = parseXmlContacts(decodeTextBuffer(file.buffer).text, fileName);
          res.json({ contacts: xmlContacts, mode: 'heuristic', warnings: [] });
          return;
        }

        // EML-E-Mail-Dateien direkt inklusive Header und Signatur parsen
        if (ext === 'eml') {
          const emlContacts = parseEmlText(decodeTextBuffer(file.buffer).text, fileName);
          res.json({ contacts: emlContacts, mode: 'heuristic', warnings: [] });
          return;
        }

        let extractedText = '';
        // Dokumentformat-spezifische Textextraktion auswählen, bevor KI/Heuristik auf den Klartext läuft
        if (ext === 'pdf') {
          extractedText = await extractPdfText(file.buffer);
        } else if (ext === 'docx') {
          const docxResult = await mammoth.extractRawText({ buffer: file.buffer });
          extractedText = docxResult.value ?? '';
        } else if (ext === 'odt') {
          extractedText = await extractOdtText(file.buffer);
        } else if (ext === 'pptx') {
          extractedText = await extractPptxText(file.buffer);
        } else if (ext === 'msg') {
          extractedText = extractMsgText(file.buffer);
        } else if (ext === 'rtf') {
          extractedText = stripRtfToText(file.buffer.toString('latin1'));
        } else if (ext === 'html' || ext === 'htm') {
          extractedText = stripHtmlToText(decodeTextBuffer(file.buffer).text);
        } else {
          extractedText = decodeTextBuffer(file.buffer).text;
        }

        // Leere Dokumente (z. B. reine Scan-PDFs ohne OCR) mit hilfreicher Warnung statt Fehler beantworten
        if (!extractedText.trim()) {
          res.json({
            contacts: [],
            mode: 'heuristic',
            warnings: [`Aus "${fileName}" konnte kein lesbarer Text extrahiert werden (ggf. Scan-PDF).`],
          });
          return;
        }

        const result = await extractContactsFromText(extractedText, fileName);
        res.json(result);
      } catch (err) {
        // Unerwartete Verarbeitungsfehler sauber als JSON-500 zurückgeben
        const message =
          err instanceof Error ? err.message : 'Unbekannter Fehler bei der Datei-Analyse.';
        res.status(500).json({ error: message });
      }
    },
  );

  // Endpunkt für den Backend-E-Mail-Fallback (`graphClient.ts` -> `sendFallbackEmail` / `SaveStep.tsx`)
  app.post('/api/send-email', emailLimiter, optionalBackendSecretAuth, async (req, res) => {
    try {
      const { to, contacts, language } = (req.body ?? {}) as {
        to?: unknown;
        contacts?: unknown;
        language?: unknown;
      };

      // Einzelne gültige Ziel-E-Mail-Adresse erzwingen (blockt Nicht-Strings, Kommas, Semikolons, CRLF)
      if (typeof to !== 'string' || !isValidEmail(to)) {
        res.status(400).json({ error: 'Bitte eine gültige einzelne E-Mail-Adresse angeben.' });
        return;
      }

      // Mindestens einen Kontakt im Array verlangen
      if (!Array.isArray(contacts) || contacts.length === 0) {
        res.status(400).json({ error: 'Keine Kontakte zum Versenden übergeben.' });
        return;
      }

      // Schutzgrenze gegen überdimensionierte Versand-Payloads erzwingen
      if (contacts.length > MAX_EMAIL_CONTACTS) {
        res.status(400).json({
          error: `Maximal ${MAX_EMAIL_CONTACTS} Kontakte pro E-Mail erlaubt.`,
        });
        return;
      }

      // Alle übergebenen Kontaktelement-Typen prüfen, damit normalizeContact nachfolgend sicher arbeitet
      if (contacts.some((c) => !c || typeof c !== 'object' || Array.isArray(c))) {
        res.status(400).json({ error: 'Ungültiges Kontakt-Format in der Kontaktliste.' });
        return;
      }

      // Teilobjekte über normalizeContact absichern, damit fehlende Arrays keine 500-TypeErrors auslösen
      const normalizedContacts: Contact[] = contacts.map((item) =>
        normalizeContact(item as Partial<Contact>, 'E-Mail-Export'),
      );
      const safeLanguage: 'de' | 'en' = language === 'en' ? 'en' : 'de';

      const vcardContent = contactsToVCard(normalizedContacts);
      const result = await sendVCardEmail({
        to: to.trim(),
        contactCount: normalizedContacts.length,
        vcardContent,
        language: safeLanguage,
      });

      res.json(result);
    } catch (err) {
      // Versandfehler (z. B. fehlgeschlagene Resend-/SMTP-Kommunikation) als JSON-500 zurückgeben
      const message = err instanceof Error ? err.message : 'Fehler beim E-Mail-Versand.';
      res.status(500).json({ error: message });
    }
  });

  // Multer- und JSON-Parser-Fehler sauber als HTTP 400 JSON zurückgeben statt HTML-Stacktrace
  app.use((err: unknown, _req: Request, res: Response, next: NextFunction) => {
    // Multer-Uploadfehler (z. B. Dateigröße > 25 MB) als HTTP 400 melden
    if (err instanceof multer.MulterError) {
      res.status(400).json({ error: `Upload-Fehler: ${err.message}` });
      return;
    }
    // Ungültige JSON-Syntax im Request-Body ebenfalls als HTTP 400 abfangen
    if (err instanceof SyntaxError && 'body' in err) {
      res.status(400).json({ error: 'Ungültiges JSON-Format im Request-Body.' });
      return;
    }
    next(err);
  });

  return app;
}

