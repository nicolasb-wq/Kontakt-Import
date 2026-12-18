import { createRequire } from 'node:module';
import cors from 'cors';
import express, { type Express } from 'express';
import rateLimit from 'express-rate-limit';
import mammoth from 'mammoth';
import multer from 'multer';
import {
  classifyFile,
  contactsToVCard,
  getFileExtension,
  isValidEmail,
  type Contact,
} from '@kontakt-import/shared';
import { extractContactsFromImage, extractContactsFromText, getAiConfig } from './aiExtractor.js';
import { sendVCardEmail } from './emailService.js';

const require = createRequire(import.meta.url);

async function extractPdfText(buffer: Buffer): Promise<string> {
  const pdfParse = require('pdf-parse/lib/pdf-parse.js') as (
    buf: Buffer,
  ) => Promise<{ text: string }>;
  const parsed = await pdfParse(buffer);
  return parsed.text ?? '';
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
      fileSize: 15 * 1024 * 1024, // 15 MB pro Datei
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

      let extractedText = '';
      if (ext === 'pdf') {
        extractedText = await extractPdfText(file.buffer);
      } else if (ext === 'docx') {
        const docxResult = await mammoth.extractRawText({ buffer: file.buffer });
        extractedText = docxResult.value ?? '';
      } else {
        extractedText = file.buffer.toString('utf8');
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
