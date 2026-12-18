import {
  normalizeContact,
  parseUnstructuredTextHeuristic,
  type Contact,
  type ExtractResponse,
} from '@kontakt-import/shared';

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

export interface AiConfig {
  apiKey?: string;
  baseUrl: string;
  model: string;
}

export function getAiConfig(): AiConfig {
  return {
    apiKey: process.env.AI_API_KEY?.trim() || undefined,
    baseUrl: (process.env.AI_API_BASE_URL?.trim() || 'https://api.openai.com/v1').replace(/\/$/, ''),
    model: process.env.AI_MODEL?.trim() || 'gpt-4o-mini',
  };
}

function parseJsonFromAiResponse(raw: string): Partial<Contact>[] {
  const cleaned = raw
    .trim()
    .replace(/^```json\s*/i, '')
    .replace(/^```\s*/i, '')
    .replace(/\s*```$/, '');
  const parsed = JSON.parse(cleaned);
  if (Array.isArray(parsed)) return parsed;
  if (Array.isArray(parsed?.contacts)) return parsed.contacts;
  return [];
}

export async function extractContactsFromText(
  text: string,
  sourceFile: string,
  config: AiConfig = getAiConfig(),
): Promise<ExtractResponse> {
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

  if (!response.ok) {
    const errText = await response.text();
    throw new Error(`KI-API Fehler (${response.status}): ${errText.slice(0, 200)}`);
  }

  const data = (await response.json()) as {
    choices?: Array<{ message?: { content?: string } }>;
  };
  const content = data.choices?.[0]?.message?.content ?? '{"contacts":[]}';
  const rawList = parseJsonFromAiResponse(content);
  const contacts = rawList.map((item) => normalizeContact(item, sourceFile));

  return { contacts, mode: 'ai' };
}

export async function extractContactsFromImage(
  imageBase64: string,
  mimeType: string,
  sourceFile: string,
  config: AiConfig = getAiConfig(),
): Promise<ExtractResponse> {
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

  if (!response.ok) {
    const errText = await response.text();
    throw new Error(`KI-Vision-API Fehler (${response.status}): ${errText.slice(0, 200)}`);
  }

  const data = (await response.json()) as {
    choices?: Array<{ message?: { content?: string } }>;
  };
  const content = data.choices?.[0]?.message?.content ?? '{"contacts":[]}';
  const rawList = parseJsonFromAiResponse(content);
  const contacts = rawList.map((item) => normalizeContact(item, sourceFile));

  return { contacts, mode: 'ai' };
}
