/**
 * @file aiExtractor.ts
 * @description Optionale KI-gestützte Kontaktextraktion aus Freitext und Bildern (Visitenkarten, Scans)
 * inklusive automatischem Offline-Heuristik-Fallback.
 *
 * Aufgabe & Wichtigkeit:
 * - Ermöglicht die intelligente Erkennung unstrukturierter Texte sowie von Fotos/Visitenkarten
 *   über eine OpenAI-kompatible Chat-Completions-/Vision-API (`temperature: 0`, striktes JSON).
 * - Garantiert durch den automatischen Fallback auf `parseUnstructuredTextHeuristic` aus
 *   `@kontakt-import/shared`, dass Textextraktion auch komplett ohne konfigurierten `AI_API_KEY`
 *   zuverlässig funktioniert.
 * - Normalisiert jede KI-Antwort über `normalizeContact`, damit ungültige Teilfelder oder
 *   fehlende Arrays im Frontend/Backend niemals zu Folgefehlern führen.
 *
 * Modul-Zusammenhänge:
 * - Aufgerufen von `app.ts` in `/api/extract/text`, `/api/extract/file` und `/api/health` (`getAiConfig`).
 * - Getestet in `app.test.ts` (Heuristik-Fallback-Test).
 * - Verwendet `normalizeContact`, `parseUnstructuredTextHeuristic` und Typen aus `@kontakt-import/shared`.
 */

import {
  normalizeContact,
  parseUnstructuredTextHeuristic,
  type Contact,
  type ExtractResponse,
} from '@kontakt-import/shared';

/** System-Prompt, der das Vision-/Sprachmodell strikt auf das Kontakt-JSON-Schema festlegt und Halluzinationen untersagt. */
const SYSTEM_PROMPT = `Du bist ein präziser Daten-Extraktor für Outlook-Kontakte.
Extrahiere ALLE Personen- oder Firmenkontakte aus dem gelieferten Text oder Bild (z. B. Visitenkarte, PDF-Liste, Word-Dokument, E-Mail-Signatur).
Antworte ausschließlich mit einem validen JSON-Objekt im folgenden Schema:
{
  "contacts": [
    {
      "title": "optional, z. B. Dr.",
      "firstName": "Vorname",
      "middleName": "optional",
      "lastName": "Nachname",
      "company": "Firma",
      "department": "optional",
      "jobTitle": "Position",
      "emails": [{ "address": "mail@example.com" }],
      "phones": [{ "number": "+49 170 123456", "type": "mobile|business|home|other" }],
      "addresses": [{ "type": "business|home|other", "street": "", "postalCode": "", "city": "", "state": "", "country": "" }],
      "website": "optional",
      "birthday": "optional YYYY-MM-DD",
      "notes": "optional",
      "categories": []
    }
  ]
}
Erfinde niemals Daten. Lass leere Felder weg.`;

/**
 * Konfiguration für den Zugriff auf einen OpenAI-kompatiblen KI-Endpunkt (`getAiConfig`).
 */
export interface AiConfig {
  /** Optionaler API-Schlüssel (`AI_API_KEY`); ohne Key greift bei Text der Heuristik-Fallback. */
  apiKey?: string;
  /** Basis-URL des OpenAI-kompatiblen API-Endpunkts (ohne abschließenden Slash). */
  baseUrl: string;
  /** Verwendetes Chat-/Vision-Modell (Standard `gpt-4o-mini`). */
  model: string;
}

/**
 * Liest die aktuelle KI-Konfiguration dynamisch aus den Umgebungsvariablen (`AI_API_KEY`, `AI_API_BASE_URL`, `AI_MODEL`).
 * @returns Bereinigte KI-Konfiguration mit sinnvollen Standardwerten.
 */
export function getAiConfig(): AiConfig {
  return {
    apiKey: process.env.AI_API_KEY?.trim() || undefined,
    baseUrl: (process.env.AI_API_BASE_URL?.trim() || 'https://api.openai.com/v1').replace(/\/$/, ''),
    model: process.env.AI_MODEL?.trim() || 'gpt-4o-mini',
  };
}

/**
 * Bereinigt eventuelle Markdown-Codefences (` ```json ... ``` `) um eine KI-Antwort
 * und extrahiert die enthaltene Kontaktliste als `Partial<Contact>[]`.
 * @param raw Roher Antwortstring des Sprachmodells.
 * @returns Liste erkannter Rohkontakt-Objekte (leer bei abweichendem Format).
 */
function parseJsonFromAiResponse(raw: string): Partial<Contact>[] {
  const cleaned = raw
    .trim()
    .replace(/^```json\s*/i, '')
    .replace(/^```\s*/i, '')
    .replace(/\s*```$/, '');
  const parsed = JSON.parse(cleaned);
  // Sowohl direkte Arrays als auch `{ contacts: [...] }`-Objekte tolerieren
  if (Array.isArray(parsed)) return parsed;
  if (Array.isArray(parsed?.contacts)) return parsed.contacts;
  return [];
}

/**
 * Extrahiert Kontakte aus beliebigem Rohtext (Dokumente, E-Mail-Signaturen, Zwischenablage).
 * Nutzt bei vorhandenem `AI_API_KEY` die Chat-Completions-API und fällt sonst nahtlos
 * auf die lokale regelbasierte Heuristik (`parseUnstructuredTextHeuristic`) zurück.
 * @param text Zu analysierender Rohtext (wird für die KI auf maximal 40.000 Zeichen gekürzt).
 * @param sourceFile Herkunftsbezeichnung bzw. Dateiname für die spätere Nachverfolgung.
 * @param config Optionale KI-Konfiguration (Standard: `getAiConfig()`).
 * @returns Extrahierte, normalisierte Kontakte inklusive Erkennungsmodus (`ai` vs. `heuristic`).
 */
export async function extractContactsFromText(
  text: string,
  sourceFile: string,
  config: AiConfig = getAiConfig(),
): Promise<ExtractResponse> {
  // Ohne konfigurierten API-Key sofort auf die Offline-Heuristik ausweichen
  if (!config.apiKey) {
    const contacts = parseUnstructuredTextHeuristic(text, sourceFile);
    return {
      contacts,
      mode: 'heuristic',
      warnings: [
        'Kein AI_API_KEY im Backend konfiguriert – lokale Heuristik-Erkennung wurde verwendet.',
      ],
    };
  }

  const response = await fetch(`${config.baseUrl}/chat/completions`, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      Authorization: `Bearer ${config.apiKey}`,
    },
    body: JSON.stringify({
      model: config.model,
      temperature: 0,
      response_format: { type: 'json_object' },
      messages: [
        { role: 'system', content: SYSTEM_PROMPT },
        {
          role: 'user',
          content: `Extrahiere alle Kontakte aus diesem Inhalt (${sourceFile}):\n\n${text.slice(0, 40000)}`,
        },
      ],
    }),
  });

  // HTTP-Fehler des KI-Anbieters mit aussagekräftigem Statuscode und Auszug weitermelden
  if (!response.ok) {
    const errText = await response.text();
    throw new Error(`KI-API Fehler (${response.status}): ${errText.slice(0, 200)}`);
  }

  const data = (await response.json()) as {
    choices?: Array<{ message?: { content?: string } }>;
  };
  const content = data.choices?.[0]?.message?.content ?? '{"contacts":[]}';
  const rawList = parseJsonFromAiResponse(content);
  // Jedes vom Modell gelieferte Objekt durch normalizeContact in das verbindliche Contact-Format bringen
  const contacts = rawList.map((item) => normalizeContact(item, sourceFile));

  return { contacts, mode: 'ai' };
}

/**
 * Extrahiert Kontakte aus Visitenkartenfotos oder Bildscans per Multimodal-/Vision-KI.
 * Liefert ohne konfigurierten `AI_API_KEY` eine klare Warnung statt eines harten HTTP-Fehlers,
 * damit die UI dem Nutzer verständlich den Grund anzeigen kann.
 * @param imageBase64 Base64-kodierte Bilddaten ohne Data-URL-Präfix.
 * @param mimeType Zugehöriger Bild-MIME-Typ (z. B. `image/jpeg` oder `image/png`).
 * @param sourceFile Ursprünglicher Dateiname als Quellenangabe.
 * @param config Optionale KI-Konfiguration (Standard: `getAiConfig()`).
 * @returns Normalisierte Kontaktliste und Verarbeitungsmodus.
 */
export async function extractContactsFromImage(
  imageBase64: string,
  mimeType: string,
  sourceFile: string,
  config: AiConfig = getAiConfig(),
): Promise<ExtractResponse> {
  // Bilderkennung erfordert zwingend ein Vision-Modell; ohne Key mit verständlichem Hinweis leer zurückkehren
  if (!config.apiKey) {
    return {
      contacts: [],
      mode: 'heuristic',
      warnings: [
        'Für die Erkennung von Fotos/Visitenkarten wird ein AI_API_KEY (Vision-Modell) im Backend benötigt.',
      ],
    };
  }

  const response = await fetch(`${config.baseUrl}/chat/completions`, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      Authorization: `Bearer ${config.apiKey}`,
    },
    body: JSON.stringify({
      model: config.model,
      temperature: 0,
      response_format: { type: 'json_object' },
      messages: [
        { role: 'system', content: SYSTEM_PROMPT },
        {
          role: 'user',
          content: [
            {
              type: 'text',
              text: `Extrahiere alle Kontakte aus diesem Bild (${sourceFile}).`,
            },
            {
              type: 'image_url',
              image_url: {
                url: `data:${mimeType};base64,${imageBase64}`,
              },
            },
          ],
        },
      ],
    }),
  });

  // Fehlgeschlagene Vision-API-Antworten direkt mit Statuscode melden
  if (!response.ok) {
    const errText = await response.text();
    throw new Error(`KI-Vision-API Fehler (${response.status}): ${errText.slice(0, 200)}`);
  }

  const data = (await response.json()) as {
    choices?: Array<{ message?: { content?: string } }>;
  };
  const content = data.choices?.[0]?.message?.content ?? '{"contacts":[]}';
  const rawList = parseJsonFromAiResponse(content);
  // Alle erkannten Bildkontakte einheitlich normalisieren und mit der Quelldatei verknüpfen
  const contacts = rawList.map((item) => normalizeContact(item, sourceFile));

  return { contacts, mode: 'ai' };
}

