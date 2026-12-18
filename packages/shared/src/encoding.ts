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
];

/**
 * Repariert typische doppelte UTF-8/Windows-1252-Fehlcodierungen (z. B. "MÃ¼ller" -> "Müller").
 */
export function repairMojibake(text: string): { text: string; repaired: boolean } {
  let fixed = text;
  let repaired = false;

  for (const [pattern, replacement] of MOJIBAKE_MAP) {
    if (pattern.test(fixed)) {
      fixed = fixed.replace(pattern, replacement);
      repaired = true;
    }
  }

  return { text: fixed, repaired };
}

/**
 * Dekodiert beliebige Text-Buffer (UTF-8 mit/ohne BOM, UTF-16 LE/BE, Windows-1252/ISO-8859-1)
 * und repariert kaputte Umlaute automatisch.
 */
export function decodeTextBuffer(buffer: ArrayBuffer | Uint8Array): {
  text: string;
  encoding: string;
  repaired: boolean;
} {
  const bytes = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);

  // UTF-8 BOM
  if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    const raw = new TextDecoder('utf-8').decode(bytes.subarray(3));
    const mj = repairMojibake(raw);
    return { text: mj.text, encoding: 'utf-8-bom', repaired: mj.repaired };
  }

  // UTF-16 LE BOM
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
    const raw = new TextDecoder('utf-16le').decode(bytes.subarray(2));
    return { text: raw, encoding: 'utf-16le', repaired: false };
  }

  // UTF-16 BE BOM
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    const raw = new TextDecoder('utf-16be').decode(bytes.subarray(2));
    return { text: raw, encoding: 'utf-16be', repaired: false };
  }

  // Strikte UTF-8 Prüfung: schlägt bei Windows-1252 / Latin-1 Bytes fehl
  try {
    const utf8 = new TextDecoder('utf-8', { fatal: true }).decode(bytes);
    const mj = repairMojibake(utf8);
    return {
      text: mj.text,
      encoding: 'utf-8',
      repaired: mj.repaired,
    };
  } catch {
    const win1252 = new TextDecoder('windows-1252').decode(bytes);
    const mj = repairMojibake(win1252);
    return {
      text: mj.text,
      encoding: 'windows-1252',
      repaired: true,
    };
  }
}
