/**
 * @file app.test.ts
 * @description Integrations- und Regressionstests für das Backend (`app.ts` & `aiExtractor.ts`).
 *
 * Aufgabe & Wichtigkeit:
 * - Verifiziert zentrale API-Verträge sowie sicherheitskritische Regressionen im Backend:
 *   Health-Endpunkte, saubere Eingabevalidierung (HTTP 400 statt 500), Multi-Recipient- und
 *   Header-Injection-Schutz bei E-Mails, strukturiertes Datei-Routing inklusive binärer Schutzgrenzen,
 *   CORS-Freigabe für Electron (`Origin: null`) sowie optionalen `BACKEND_API_SECRET`-Zugriffsschutz.
 *
 * Modul-Zusammenhänge:
 * - Testet `createApp` aus `./app.js` sowie `extractContactsFromText` aus `./aiExtractor.js`
 *   (und indirekt `emailService.ts` und `@kontakt-import/shared`).
 */

import type { AddressInfo } from 'node:net';
import { afterEach, describe, expect, it } from 'vitest';
import { extractContactsFromText } from './aiExtractor.js';
import { createApp } from './app.js';

/**
 * Startet eine isolierte Express-Testinstanz auf einem freien lokalen Ephemeral-Port (`0`),
 * übergibt die Basis-URL an den Test-Callback und fährt den Server danach im `finally`-Block sauber herunter.
 * @param fn Asynchroner Test-Callback mit der lokalen Server-URL.
 */
async function withTestServer(fn: (baseUrl: string) => Promise<void>): Promise<void> {
  const app = createApp();
  // Server auf 127.0.0.1 mit zufälligem freiem Port starten, um parallele Portkollisionen zu vermeiden
  const server = await new Promise<ReturnType<typeof app.listen>>((resolve) => {
    const srv = app.listen(0, '127.0.0.1', () => resolve(srv));
  });
  const port = (server.address() as AddressInfo).port;
  // Test ausführen und HTTP-Server danach garantiert wieder schließen
  try {
    await fn(`http://127.0.0.1:${port}`);
  } finally {
    // Testserver nach jedem Fall sauber schließen, damit keine Handles offen bleiben
    await new Promise<void>((resolve) => server.close(() => resolve()));
  }
}

// Testsuite 1: Offline-Heuristik-Fallback von `aiExtractor.ts` ohne API-Key
describe('backend AI extractor heuristic fallback', () => {
  // Stellt sicher, dass unstrukturierte Text-Signaturen auch ohne AI_API_KEY korrekt erkannt werden
  it('falls back to local heuristic extraction when no AI_API_KEY is configured', async () => {
    const sample = `
      Thomas Klein
      Geschäftsführer
      Klein Consulting GmbH
      Tel: +49 30 5551234
      thomas.klein@klein-consulting.de
    `;

    const res = await extractContactsFromText(sample, 'signatur.txt', {
      apiKey: undefined,
      baseUrl: 'https://api.openai.com/v1',
      model: 'gpt-4o-mini',
    });

    expect(res.mode).toBe('heuristic');
    expect(res.contacts).toHaveLength(1);
    expect(res.contacts[0].firstName).toBe('Thomas');
    expect(res.contacts[0].lastName).toBe('Klein');
    expect(res.contacts[0].company).toBe('Klein Consulting GmbH');
  });
});

// Testsuite 2: Express-Endpunkte, Validierung, Upload-Routing, CORS und Secret-Auth
describe('backend Express endpoints, validation & security', () => {
  const originalSecret = process.env.BACKEND_API_SECRET;
  const originalCors = process.env.CORS_ORIGIN;

  // Prozess-Umgebung nach jedem Test exakt auf den Ausgangszustand zurücksetzen
  afterEach(() => {
    // BACKEND_API_SECRET bereinigen bzw. auf den ursprünglichen Testwert zurückstellen
    if (originalSecret === undefined) delete process.env.BACKEND_API_SECRET;
    else process.env.BACKEND_API_SECRET = originalSecret;

    // CORS_ORIGIN bereinigen bzw. auf den ursprünglichen Testwert zurückstellen
    if (originalCors === undefined) delete process.env.CORS_ORIGIN;
    else process.env.CORS_ORIGIN = originalCors;
  });

  // Prüft beide unterstützten Health-Routen (`/api/health` und `/health`) für Monitoring und Frontend
  it('serves HTTP 200 on both /api/health and /health', async () => {
    await withTestServer(async (baseUrl) => {
      const r1 = await fetch(`${baseUrl}/api/health`);
      expect(r1.status).toBe(200);
      expect(await r1.json()).toMatchObject({ ok: true, status: 'ok' });

      const r2 = await fetch(`${baseUrl}/health`);
      expect(r2.status).toBe(200);
      expect(await r2.json()).toMatchObject({ ok: true, status: 'ok' });
    });
  });

  // Prüft, dass ungültige, leere oder zu lange Eingaben auf /api/extract/text deterministisch HTTP 400 liefern
  it('rejects invalid, empty, or oversized inputs on /api/extract/text with HTTP 400', async () => {
    await withTestServer(async (baseUrl) => {
      const nonString = await fetch(`${baseUrl}/api/extract/text`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ text: 12345 }),
      });
      expect(nonString.status).toBe(400);

      const blank = await fetch(`${baseUrl}/api/extract/text`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ text: '   \n  ' }),
      });
      expect(blank.status).toBe(400);

      const tooLong = await fetch(`${baseUrl}/api/extract/text`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ text: 'a'.repeat(500_005) }),
      });
      expect(tooLong.status).toBe(400);
    });
  });

  // Prüft den Schutz gegen E-Mail-Injection sowie die sichere Normalisierung minimaler Teilkontakte
  it('rejects multi-recipient and header-injection emails and safely normalizes partial contacts in /api/send-email', async () => {
    await withTestServer(async (baseUrl) => {
      // Alle bekannten Komma-, Semikolon-, Spitzenklammer- und CRLF-Injection-Payloads einzeln gegen /api/send-email testen
      for (const badTo of [
        'a@b.de, c@d.de',
        'a@b.de; c@d.de',
        'Max <a@b.de>',
        'a@b.de\r\nBcc: evil@evil.de',
        123,
      ]) {
        const res = await fetch(`${baseUrl}/api/send-email`, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ to: badTo, contacts: [{ firstName: 'Max' }] }),
        });
        expect(res.status).toBe(400);
      }

      const badContacts = await fetch(`${baseUrl}/api/send-email`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ to: 'empfaenger@beispiel.de', contacts: 'not-an-array' }),
      });
      expect(badContacts.status).toBe(400);

      // Minimales Teilobjekt { firstName: 'Max' } darf keinen 500-TypeError durch fehlende Arrays auslösen
      const validPartial = await fetch(`${baseUrl}/api/send-email`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          to: 'empfaenger@beispiel.de',
          contacts: [{ firstName: 'Max' }],
          language: 'de',
        }),
      });
      expect(validPartial.status).toBe(200);
      const body = (await validPartial.json()) as { sent: boolean; provider: string };
      expect(body.provider).toBe('unconfigured');
    });
  });

  // Prüft direktes vCard-Parsing, die Abweisung binärer XLSX-Uploads sowie die Endungs-Erkennung bei Bildern
  it('parses structured files directly and rejects binary Excel/Access on /api/extract/file', async () => {
    await withTestServer(async (baseUrl) => {
      const vcf = [
        'BEGIN:VCARD',
        'VERSION:3.0',
        'FN:Laura Neumann',
        'N:Neumann;Laura;;;',
        'ORG:Neumann Consulting',
        'EMAIL:laura@neumann.de',
        'END:VCARD',
      ].join('\r\n');

      const formVcf = new FormData();
      formVcf.append(
        'file',
        new Blob([vcf], { type: 'text/vcard' }),
        'kontakte.vcf',
      );
      const resVcf = await fetch(`${baseUrl}/api/extract/file`, {
        method: 'POST',
        body: formVcf,
      });
      expect(resVcf.status).toBe(200);
      const vcfBody = (await resVcf.json()) as {
        mode: string;
        contacts: Array<{
          firstName: string;
          lastName: string;
          company?: string;
          emails: Array<{ address: string }>;
        }>;
      };
      expect(vcfBody.mode).toBe('heuristic');
      expect(vcfBody.contacts).toHaveLength(1);
      expect(vcfBody.contacts[0].lastName).toBe('Neumann');
      expect(vcfBody.contacts[0].company).toBe('Neumann Consulting');
      expect(vcfBody.contacts[0].emails[0].address).toBe('laura@neumann.de');

      // Binäres .xlsx darf nicht als UTF-8 eingelesen werden -> sauberer HTTP-400-Hinweis
      const formXlsx = new FormData();
      formXlsx.append(
        'file',
        new Blob([new Uint8Array([0x50, 0x4b, 0x03, 0x04])], {
          type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        }),
        'tabelle.xlsx',
      );
      const resXlsx = await fetch(`${baseUrl}/api/extract/file`, {
        method: 'POST',
        body: formXlsx,
      });
      expect(resXlsx.status).toBe(400);

      // Bild mit application/octet-stream muss anhand der Dateiendung als Bild akzeptiert werden (kein falscher 400-Dateitypfehler)
      const formImg = new FormData();
      formImg.append(
        'file',
        new Blob([new Uint8Array([0x89, 0x50, 0x4e, 0x47])], {
          type: 'application/octet-stream',
        }),
        'visitenkarte.png',
      );
      const resImg = await fetch(`${baseUrl}/api/extract/file`, {
        method: 'POST',
        body: formImg,
      });
      expect(resImg.status).toBe(200);
    });
  });

  // Prüft Electron `Origin: null` über CORS sowie die Durchsetzung eines gesetzten `BACKEND_API_SECRET`
  it('allows Electron file:// null origin, enforces optional BACKEND_API_SECRET only when set', async () => {
    process.env.BACKEND_API_SECRET = 'geheim-token-123';
    await withTestServer(async (baseUrl) => {
      // Fehlender oder falscher Token -> HTTP 401 erwartet
      const unauth = await fetch(`${baseUrl}/api/extract/text`, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          Origin: 'null',
        },
        body: JSON.stringify({ text: 'Max Mustermann\nmax@firma.de' }),
      });
      expect(unauth.status).toBe(401);

      // Gültiger Token mit Electron file:// Origin: null -> HTTP 200 und CORS-Header gesetzt
      const auth = await fetch(`${baseUrl}/api/extract/text`, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          Origin: 'null',
          'x-api-key': 'geheim-token-123',
        },
        body: JSON.stringify({ text: 'Max Mustermann\nmax@firma.de' }),
      });
      expect(auth.status).toBe(200);
      expect(auth.headers.get('access-control-allow-origin')).toBe('null');
    });
  });
});

