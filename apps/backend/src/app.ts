import { createRequire } from 'node:module';
import MsgReaderRaw from '@kenjiuno/msgreader';
import cors from 'cors';
import express, { type Express } from 'express';
import rateLimit from 'express-rate-limit';
import JSZip from 'jszip';
import mammoth from 'mammoth';
import MDBReader from 'mdb-reader';
import multer from 'multer';
import {
  classifyFile,
  contactsToVCard,
  decodeTextBuffer,
  getFileExtension,
  inspectRawSheets,
  isValidEmail,
  parseEmlText,
  parseXmlContacts,
  stripHtmlToText,
  stripRtfToText,
  type Contact,
} from '@kontakt-import/shared';
import { extractContactsFromImage, extractContactsFromText, getAiConfig } from './aiExtractor.js';
import { sendVCardEmail } from './emailService.js';

const require = createRequire(import.meta.url);
const MsgReader =
  (MsgReaderRaw as unknown as { default?: typeof MsgReaderRaw }).default ?? MsgReaderRaw;

async function extractPdfText(buffer: Buffer): Promise<string> {
  const pdfParse = require('pdf-parse/lib/pdf-parse.js') as (
    buf: Buffer,
  ) => Promise<{ text: string }>;
  const parsed = await pdfParse(buffer);
  return parsed.text ?? '';
}

async function extractOdtText(buffer: Buffer): Promise<string> {
  const zip = await JSZip.loadAsync(buffer);
  const xml = await zip.file('content.xml')?.async('string');
  if (!xml) return '';
  return xml
    .replace(/<text:line-break\s*\/>/g, '\n')
    .replace(/<\/(?:text:p|text:h|table:table-row|table:table-cell)>/g, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/[ \t]+\n/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

async function extractPptxText(buffer: Buffer): Promise<string> {
  const zip = await JSZip.loadAsync(buffer);
  const slides = Object.keys(zip.files)
    .filter((n) => /^ppt\/slides\/slide\d+\.xml$/i.test(n))
    .sort((a, b) => parseInt(a.match(/\d+/)?.[0] || '0', 10) - parseInt(b.match(/\d+/)?.[0] || '0', 10));
  const out: string[] = [];
  for (const s of slides) {
    const xml = await zip.file(s)?.async('string');
    if (!xml) continue;
    const text = xml
      .replace(/<\/a:p>/g, '\n')
      .replace(/<[^>]+>/g, ' ')
      .replace(/[ \t]+/g, ' ')
      .replace(/\n{2,}/g, '\n')
      .trim();
    if (text) out.push(text);
  }
  return out.join('\n\n---\n\n');
}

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
  return [body, senderBlock].filter(Boolean).join('\n\n---\n\n');
}

export function createApp(): Express {
  const app = express();

  app.use(
    cors({
      origin: process.env.CORS_ORIGIN || '*',
    }),
  );
  app.use(express.json({ limit: '10mb' }));

  const limiter = rateLimit({
    windowMs: 15 * 60 * 1000, // 15 Minuten
    limit: 120,
    standardHeaders: 'draft-7',
    legacyHeaders: false,
    message: {
      error: 'Zu viele Anfragen. Bitte warte kurz und versuche es erneut.',
    },
  });

  app.use('/api/', limiter);

  const upload = multer({
    storage: multer.memoryStorage(),
    limits: {
      fileSize: 25 * 1024 * 1024, // 25 MB pro Datei (inkl. Access Datenbanken)
    },
  });

  app.get('/api/health', (_req, res) => {
    const ai = getAiConfig();
    res.json({
      status: 'ok',
      aiConfigured: Boolean(ai.apiKey),
      emailConfigured: Boolean(process.env.RESEND_API_KEY || process.env.SMTP_HOST),
    });
  });

  app.post('/api/extract/text', async (req, res) => {
    try {
      const { text, sourceFile = 'Zwischenablage' } = req.body as {
        text?: string;
        sourceFile?: string;
      };
      if (!text || !text.trim()) {
        res.status(400).json({ error: 'Kein Text übergeben.' });
        return;
      }

      const result = await extractContactsFromText(text, sourceFile);
      res.json(result);
    } catch (err) {
      const message = err instanceof Error ? err.message : 'Unbekannter Fehler bei der Text-Extraktion.';
      res.status(500).json({ error: message });
    }
  });

  app.post('/api/extract/accdb', upload.single('file'), async (req, res) => {
    try {
      const file = req.file;
      if (!file) {
        res.status(400).json({ error: 'Keine Access-Datei übergeben.' });
        return;
      }
      const fileName = Buffer.from(file.originalname, 'latin1').toString('utf8');
      const rawPw = typeof req.body?.password === 'string' ? req.body.password : undefined;
      const reader = new MDBReader(file.buffer, rawPw ? { password: rawPw } : undefined);
      const rawSheets: Array<{ name: string; rows: string[][] }> = [];

      for (const tableName of reader.getTableNames()) {
        if (tableName.startsWith('MSys') || tableName.startsWith('~')) continue;
        try {
          const table = reader.getTable(tableName);
          const colNames = table.getColumnNames();
          if (colNames.length === 0) continue;

          let activeCols = colNames;
          let records: Array<Record<string, unknown>> = [];

          try {
            records = table.getData();
          } catch {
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

          if (records.length === 0) continue;

          const rows = [
            activeCols,
            ...records.map((rec) =>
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
      const message = err instanceof Error ? err.message : 'Access-Datei konnte nicht gelesen werden.';
      res.status(500).json({ error: message });
    }
  });

  app.post('/api/extract/file', upload.single('file'), async (req, res) => {
    try {
      const file = req.file;
      if (!file) {
        res.status(400).json({ error: 'Keine Datei hochgeladen.' });
        return;
      }

      const fileName = Buffer.from(file.originalname, 'latin1').toString('utf8');
      const kind = classifyFile(fileName);
      const ext = getFileExtension(fileName);

      if (kind === 'image') {
        const base64 = file.buffer.toString('base64');
        const mime = file.mimetype || `image/${ext === 'jpg' ? 'jpeg' : ext}`;
        const result = await extractContactsFromImage(base64, mime, fileName);
        res.json(result);
        return;
      }

      if (ext === 'xml') {
        const xmlContacts = parseXmlContacts(decodeTextBuffer(file.buffer).text, fileName);
        res.json({ contacts: xmlContacts, mode: 'heuristic', warnings: [] });
        return;
      }

      if (ext === 'eml') {
        const emlContacts = parseEmlText(decodeTextBuffer(file.buffer).text, fileName);
        res.json({ contacts: emlContacts, mode: 'heuristic', warnings: [] });
        return;
      }

      let extractedText = '';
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
      const message = err instanceof Error ? err.message : 'Unbekannter Fehler bei der Datei-Analyse.';
      res.status(500).json({ error: message });
    }
  });

  app.post('/api/send-email', async (req, res) => {
    try {
      const { to, contacts, language } = req.body as {
        to?: string;
        contacts?: Contact[];
        language?: 'de' | 'en';
      };

      if (!to || !isValidEmail(to)) {
        res.status(400).json({ error: 'Bitte eine gültige E-Mail-Adresse angeben.' });
        return;
      }

      if (!Array.isArray(contacts) || contacts.length === 0) {
        res.status(400).json({ error: 'Keine Kontakte zum Versenden übergeben.' });
        return;
      }

      const vcardContent = contactsToVCard(contacts);
      const result = await sendVCardEmail({
        to,
        contactCount: contacts.length,
        vcardContent,
        language,
      });

      res.json(result);
    } catch (err) {
      const message = err instanceof Error ? err.message : 'Fehler beim E-Mail-Versand.';
      res.status(500).json({ error: message });
    }
  });

  return app;
}
