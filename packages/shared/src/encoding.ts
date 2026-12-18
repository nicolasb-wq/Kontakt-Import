/**
 * @file encoding.ts
 * @description Zeichensatz-Erkennung und Reparatur von fehlerhaft kodierten Umlauten (Mojibake)
 * sowie doppelt kodierten geschützten Leerzeichen (NBSP) für alle Text- und CSV-Importer.
 * Wichtig für Datenintegrität bei Legacy-Exporten aus Outlook, Excel oder Access, die oft als
 * Windows-1252/Latin-1 oder UTF-16 vorliegen. Wird von `parsers.ts`, `tableInspector.ts`,
 * der Desktop-Pipeline (`apps/desktop/src/services/fileProcessor.ts`) und dem Backend
 * (`apps/backend/src/app.ts`) genutzt, um Eingaben verlustfrei in sauberen Unicode-Text zu überführen.
 */

/** Zuordnungstabelle häufiger UTF-8/Windows-1252-Fehlcodierungen auf die korrekten Zielzeichen. */
const MOJIBAKE_MAP: Array<[RegExp, string]> = [
  [/Ã¤/g, 'ä'],
  [/Ã¶/g, 'ö'],
  [/Ã¼/g, 'ü'],
  [/Ã„/g, 'Ä'],
  [/Ã–/g, 'Ö'],
  [/Ãœ/g, 'Ü'],
  [/ÃŸ/g, 'ß'],
  [/Ã©/g, 'é'],
  [/Ã¨/g, 'è'],
  [/Ã¡/g, 'á'],
  [/Ã /g, 'à'],
  [/Ã³/g, 'ó'],
  [/Ã²/g, 'ò'],
  [/Ãº/g, 'ú'],
  [/Ã±/g, 'ñ'],
  [/Ã§/g, 'ç'],
  [/â‚¬/g, '€'],
  [/â€“/g, '–'],
  [/â€”/g, '—'],
  [/â€ž/g, '„'],
  [/â€œ/g, '“'],
  [/â€\u009d/g, '”'],
  [/Â§/g, '§'],
  [/Â°/g, '°'],
  // Doppelt kodiertes NBSP (UTF-8 C2 A0 als Latin-1/Windows-1252 oder zweifach nach UTF-8) bereinigen
  [/Ã‚Â\u00a0/g, ' '],
  [/Ã‚\u00a0/g, ' '],
  [/\u00c2\u00a0/g, ' '],
];

/**
 * Repariert typische doppelte UTF-8/Windows-1252-Fehlcodierungen (z. B. "MÃ¼ller" -> "Müller"
 * oder doppelt kodiertes NBSP "\u00c2\u00a0" -> " ").
 * @param text Eingabetext aus einer Datei oder Zwischenablage.
 * @returns Bereinigter Text inklusive Kennzeichen, ob eine Reparatur stattfand.
 */
export function repairMojibake(text: string): { text: string; repaired: boolean } {
  let fixed = text;
  let repaired = false;

  // Jedes bekannte Fehlcodierungsmuster prüfen und bei Treffer global ersetzen
  for (const [pattern, replacement] of MOJIBAKE_MAP) {
    // Vorab mit test() prüfen, damit `repaired` nur bei mindestens einer tatsächlichen Ersetzung `true` wird
    if (pattern.test(fixed)) {
      fixed = fixed.replace(pattern, replacement);
      repaired = true;
    }
  }

  return { text: fixed, repaired };
}

/**
 * Dekodiert beliebige Text-Buffer (UTF-8 mit/ohne BOM, UTF-16 LE/BE, Windows-1252/ISO-8859-1)
 * und repariert kaputte Umlaute sowie doppelte NBSP-Artefakte automatisch.
 * @param buffer Roher Binärpuffer einer hochgeladenen Textdatei.
 * @returns Dekodierter Text, erkannter Zeichensatz und Reparaturstatus.
 */
export function decodeTextBuffer(buffer: ArrayBuffer | Uint8Array): {
  text: string;
  encoding: string;
  repaired: boolean;
} {
  // Eingabepuffer einheitlich als Uint8Array behandeln, um Byte-Indizes direkt prüfen zu können
  const bytes = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);

  // UTF-8 BOM (EF BB BF) erkennen und beim Dekodieren abschneiden
  if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    const raw = new TextDecoder('utf-8').decode(bytes.subarray(3));
    const mj = repairMojibake(raw);
    return { text: mj.text, encoding: 'utf-8-bom', repaired: mj.repaired };
  }

  // UTF-16 LE BOM (FF FE) erkennen (typisch für ältere Excel-CSV-Exporte)
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
    const raw = new TextDecoder('utf-16le').decode(bytes.subarray(2));
    return { text: raw, encoding: 'utf-16le', repaired: false };
  }

  // UTF-16 BE BOM (FE FF) erkennen
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    const raw = new TextDecoder('utf-16be').decode(bytes.subarray(2));
    return { text: raw, encoding: 'utf-16be', repaired: false };
  }

  // Strikte UTF-8 Prüfung: schlägt bei Windows-1252 / Latin-1 Bytes fehl und löst den Fallback aus
  try {
    const utf8 = new TextDecoder('utf-8', { fatal: true }).decode(bytes);
    const mj = repairMojibake(utf8);
    return {
      text: mj.text,
      encoding: 'utf-8',
      repaired: mj.repaired,
    };
  } catch {
    // Fallback auf Windows-1252 für west-europäische Legacy-Dateien ohne UTF-8-Kodierung
    const win1252 = new TextDecoder('windows-1252').decode(bytes);
    const mj = repairMojibake(win1252);
    return {
      text: mj.text,
      encoding: 'windows-1252',
      repaired: true,
    };
  }
}
