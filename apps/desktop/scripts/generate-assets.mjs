/**
 * @file generate-assets.mjs
 * @description Abhängigkeitsfreier Grafik-Generator für die Desktop-App- und Installer-Ressourcen
 * (`apps/desktop/scripts/generate-assets.mjs`).
 *
 * Architektur und Zusammenspiel:
 * - Wird vor `electron-builder` über `npm run generate:assets` (`apps/desktop/package.json`) aufgerufen.
 * - Erzeugt alle binären Bilddateien in `apps/desktop/build/` rein prozedural mit Node-Bordmitteln
 *   (`node:fs`, `node:zlib`), damit keine nativen C++-Bildbibliotheken (wie `sharp` oder `canvas`)
 *   auf Benutzerrechnern oder CI-Runnern kompiliert werden müssen.
 * - Die erzeugten Dateien werden von `apps/desktop/electron-builder.json5`, `apps/desktop/build/installer.nsh`
 *   sowie `bin/install.mjs` (Desktop-Verknüpfungen) direkt eingebunden.
 */

import fs from 'node:fs';
import path from 'node:path';
import zlib from 'node:zlib';
import { fileURLToPath } from 'node:url';

// Zielverzeichnis `apps/desktop/build` auflösen und bei Bedarf anlegen
const __dirname = path.dirname(fileURLToPath(import.meta.url));
const buildDir = path.resolve(__dirname, '../build');
fs.mkdirSync(buildDir, { recursive: true });

// Vorausberechnete CRC32-Lookup-Tabelle (IEEE-802.3-Polynom 0xedb88320) für gültige PNG-Chunks
const crcTable = new Uint32Array(256);
// Alle 256 möglichen Bytewerte vorab durch das 8-Bit-Schieberegister berechnen
for (let n = 0; n < 256; n++) {
  let c = n;
  // 8 Bit-Verschiebungen gemäß Standard-CRC32-Polynom ausführen
  for (let k = 0; k < 8; k++) {
    // Gesetztes LSB mit Generator-Polynom XOR-verknüpfen, sonst nur um 1 Bit rechts schieben
    c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  }
  crcTable[n] = c >>> 0;
}

/**
 * Berechnet die vorzeichenlose 32-Bit-CRC-Prüfsumme über einen Byte-Puffer für PNG-Chunk-Header.
 *
 * @param {Buffer} buf Eingabepuffer (typischerweise Chunk-Typ + Nutzdaten).
 * @returns {number} 32-Bit-CRC-Wert (unsigned).
 */
function crc32(buf) {
  let crc = 0xffffffff;
  // Jedes Byte des Puffers mithilfe der Lookup-Tabelle in die Prüfsumme einrechnen
  for (let i = 0; i < buf.length; i++) {
    crc = crcTable[(crc ^ buf[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

/**
 * Verpackt einen PNG-Chunk gemäß Spezifikation (`Length [4B] + Type [4B] + Data + CRC32 [4B]`).
 *
 * @param {string} type Vierstelliger ASCII-Chunk-Typ (z. B. `'IHDR'`, `'IDAT'`, `'IEND'`).
 * @param {Buffer} data Binäre Chunk-Nutzdaten.
 * @returns {Buffer} Vollständiger PNG-Chunk inklusive Prüfsumme.
 */
function makePngChunk(type, data) {
  const typeBuf = Buffer.from(type, 'ascii');
  const lenBuf = Buffer.alloc(4);
  lenBuf.writeUInt32BE(data.length, 0);
  const crcInput = Buffer.concat([typeBuf, data]);
  const crcBuf = Buffer.alloc(4);
  crcBuf.writeUInt32BE(crc32(crcInput), 0);
  return Buffer.concat([lenBuf, typeBuf, data, crcBuf]);
}

/**
 * Kodiert einen rohen RGBA-Pixelpuffer (8 Bit pro Kanal) als komprimierte PNG-Datei.
 *
 * @param {number} width Bildbreite in Pixeln.
 * @param {number} height Bildhöhe in Pixeln.
 * @param {Buffer} rgbaBuffer Roher Pixelpuffer (`width * height * 4` Bytes).
 * @returns {Buffer} Fertige PNG-Binärdatei.
 */
function encodePngRgba(width, height, rgbaBuffer) {
  const raw = Buffer.alloc((width * 4 + 1) * height);
  // Jeder Bildzeile ein Filter-Byte `0` (Filtertyp None) voranstellen und Pixelzeile hineinkopieren
  for (let y = 0; y < height; y++) {
    const rowStart = y * (width * 4 + 1);
    raw[rowStart] = 0; // Filtertyp 0 (keine Vorfilterung)
    rgbaBuffer.copy(raw, rowStart + 1, y * width * 4, (y + 1) * width * 4);
  }
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8; // Bittiefe: 8 Bit pro Farbkanal
  ihdr[9] = 6; // Farbtyp 6: RGBA mit Alphakanal
  ihdr[10] = 0;
  ihdr[11] = 0;
  ihdr[12] = 0;

  const compressed = zlib.deflateSync(raw, { level: 9 });
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    makePngChunk('IHDR', ihdr),
    makePngChunk('IDAT', compressed),
    makePngChunk('IEND', Buffer.alloc(0)),
  ]);
}

/**
 * Mischt ein einzelnes Pixel per Alpha-Blending (Source-Over) in einen quadratischen RGBA-Puffer.
 * Dient zum sauberen Überlagern halbtransparenter Flächen und Vektorformen auf dem Icon-Hintergrund.
 *
 * @param {Buffer} buf Ziel-RGBA-Puffer.
 * @param {number} width Kantenlänge des quadratischen Bildes.
 * @param {number} x X-Koordinate des Pixels.
 * @param {number} y Y-Koordinate des Pixels.
 * @param {number} r Rotanteil (0–255).
 * @param {number} g Grünanteil (0–255).
 * @param {number} b Blauanteil (0–255).
 * @param {number} [a=255] Deckkraft (0–255).
 */
function blendPixel(buf, width, x, y, r, g, b, a = 255) {
  // Koordinaten außerhalb der Bildgrenzen sicher verwerfen (Clipping)
  if (x < 0 || y < 0 || x >= width || y >= width) return;
  const idx = (y * width + x) * 4;
  const alpha = a / 255;
  const inv = 1 - alpha;
  buf[idx] = Math.round(r * alpha + buf[idx] * inv);
  buf[idx + 1] = Math.round(g * alpha + buf[idx + 1] * inv);
  buf[idx + 2] = Math.round(b * alpha + buf[idx + 2] * inv);
  buf[idx + 3] = Math.min(255, Math.round(a + buf[idx + 3] * inv));
}

/**
 * Zeichnet das quadratische Kontakt-Import-App-Icon im Windows-Fluent-Stil
 * (abgerundete blaue Kachel mit weißer Kontaktbuch- und Personen-Silhouette) und kodiert es als PNG.
 *
 * @param {number} size Gewünschte Kantenlänge in Pixeln (z. B. 512, 256 oder 48).
 * @returns {Buffer} Fertiges RGBA-PNG.
 */
function drawRoundedFluentIcon(size) {
  const buf = Buffer.alloc(size * size * 4, 0);
  const pad = Math.round(size * 0.06);
  const radius = Math.round(size * 0.22);
  const minX = pad;
  const maxX = size - pad - 1;
  const minY = pad;
  const maxY = size - pad - 1;

  // Hintergrundfläche Zeile für Zeile durchlaufen und abgerundete Kachel mit Farbverlauf zeichnen
  for (let y = 0; y < size; y++) {
    // Alle Spalten der aktuellen Bildzeile prüfen
    for (let x = 0; x < size; x++) {
      // Äußeren transparenten Sicherheitsrand rund um die Kachel freilassen
      if (x < minX || x > maxX || y < minY || y > maxY) continue;

      let inside = true;
      let cx = x;
      let cy = y;
      // Nächstgelegenes Rundungszentrum ermitteln, falls das Pixel in einem der vier Eckenquadranten liegt
      if (x < minX + radius && y < minY + radius) {
        cx = minX + radius;
        cy = minY + radius;
      } else if (x > maxX - radius && y < minY + radius) {
        cx = maxX - radius;
        cy = minY + radius;
      } else if (x < minX + radius && y > maxY - radius) {
        cx = minX + radius;
        cy = maxY - radius;
      } else if (x > maxX - radius && y > maxY - radius) {
        cx = maxX - radius;
        cy = maxY - radius;
      }

      // Euklidischen Abstand zum Eckenkreis-Mittelpunkt prüfen, um runde Ecken auszuschneiden
      if (cx !== x || cy !== y) {
        const dist = Math.hypot(x - cx, y - cy);
        // Liegt das Pixel außerhalb des Abrundungsradius, bleibt es transparent
        if (dist > radius) inside = false;
      }

      // Alle Pixel innerhalb der abgerundeten Kachel mit diagonalem Fluent-Blauverlauf füllen
      if (inside) {
        // Fluent-Blauverlauf (#0078d4 -> #005a9e)
        const t = (x + y) / (2 * size);
        const r = Math.round(0 + t * 8);
        const g = Math.round(134 - t * 38);
        const b = Math.round(224 - t * 58);
        const idx = (y * size + x) * 4;
        buf[idx] = r;
        buf[idx + 1] = g;
        buf[idx + 2] = b;
        buf[idx + 3] = 255;
      }
    }
  }

  // Weiße Kontaktbuch-Silhouette zentriert auf der Kachel zeichnen
  const bx1 = Math.round(size * 0.28);
  const bx2 = Math.round(size * 0.74);
  const by1 = Math.round(size * 0.24);
  const by2 = Math.round(size * 0.76);
  const spineW = Math.max(2, Math.round(size * 0.06));

  // Rechteckigen Buchumriss samt halbtransparenter Buchfüllung pixelweise rendern
  for (let y = by1; y <= by2; y++) {
    // Horizontale Buchpixel zwischen linker und rechter Kante zeichnen
    for (let x = bx1; x <= bx2; x++) {
      const border = Math.max(2, Math.round(size * 0.03));
      const isEdge = x < bx1 + border || x > bx2 - border || y < by1 + border || y > by2 - border;
      // Buchrahmen deckend weiß zeichnen, Innenfläche leicht milchig-transparent hinterlegen
      if (isEdge) {
        blendPixel(buf, size, x, y, 255, 255, 255, 255);
      } else {
        blendPixel(buf, size, x, y, 255, 255, 255, 38);
      }
    }
  }

  // Drei charakteristische Buchrücken-Laschen links am Adressbuch zeichnen
  for (let i = 0; i < 3; i++) {
    const ty = Math.round(by1 + (by2 - by1) * (0.22 + i * 0.26));
    const th = Math.max(2, Math.round(size * 0.045));
    // Vertikale Höhe einer Buchlasche durchlaufen
    for (let y = ty - th; y <= ty + th; y++) {
      // Lasche vom Buchrücken leicht in den Buchrand hinein füllen
      for (let x = bx1 - spineW; x <= bx1 + Math.round(spineW * 0.6); x++) {
        blendPixel(buf, size, x, y, 255, 255, 255, 255);
      }
    }
  }

  // Kopfkreis und Schulterbogen als Kontakt-Symbol innerhalb des Buchs zeichnen
  const headX = Math.round(size * 0.52);
  const headY = Math.round(size * 0.43);
  const headR = Math.round(size * 0.085);
  // Bounding-Box des Kopfkreises zeilenweise durchlaufen
  for (let y = headY - headR; y <= headY + headR; y++) {
    // Spalten innerhalb der Kopf-Bounding-Box prüfen
    for (let x = headX - headR; x <= headX + headR; x++) {
      // Nur Pixel innerhalb des Kreisradius deckend weiß setzen
      if (Math.hypot(x - headX, y - headY) <= headR) {
        blendPixel(buf, size, x, y, 255, 255, 255, 255);
      }
    }
  }

  const shY = Math.round(size * 0.65);
  const shRx = Math.round(size * 0.14);
  const shRy = Math.round(size * 0.11);
  // Obere Hälfte der Schulter-Ellipse zeilenweise durchlaufen
  for (let y = shY - shRy; y <= shY; y++) {
    // Spalten innerhalb der Schulterbreite prüfen
    for (let x = headX - shRx; x <= headX + shRx; x++) {
      const norm = ((x - headX) / shRx) ** 2 + ((y - shY) / shRy) ** 2;
      // Ellipsengleichung (<= 1) für die Schulter-Silhouette auswerten
      if (norm <= 1) {
        blendPixel(buf, size, x, y, 255, 255, 255, 255);
      }
    }
  }

  return encodePngRgba(size, size, buf);
}

/**
 * Bündelt mehrere PNG-Größen in ein Windows-`.ico`-Containerformat (Vista+-PNG-Embedding).
 *
 * @param {{ size: number, png: Buffer }[]} pngEntries Liste der Icon-Varianten (z. B. 256px und 48px).
 * @returns {Buffer} Fertige `.ico`-Binärdatei.
 */
function createIcoFromPngs(pngEntries) {
  const header = Buffer.alloc(6);
  header.writeUInt16LE(0, 0); // Reserviertes Feld (immer 0)
  header.writeUInt16LE(1, 2); // Ressourcentyp 1 = ICO (Icon)
  header.writeUInt16LE(pngEntries.length, 4);

  const dirEntries = [];
  let offset = 6 + pngEntries.length * 16;

  // Für jede eingebettete PNG-Größe einen 16-Byte-ICONDIRENTRY-Header samt Payload-Offset erstellen
  for (const { size, png } of pngEntries) {
    const entry = Buffer.alloc(16);
    // In ICO-Verzeichnissen steht 0 repräsentativ für 256px (ein Byte fasst maximal 255)
    entry[0] = size >= 256 ? 0 : size;
    entry[1] = size >= 256 ? 0 : size;
    entry[2] = 0; // Keine Farbpalette (TrueColor-PNG)
    entry[3] = 0; // Reserviert
    entry.writeUInt16LE(1, 4); // Farbebenen
    entry.writeUInt16LE(32, 6); // Farbtiefe: 32 Bit RGBA
    entry.writeUInt32LE(png.length, 8);
    entry.writeUInt32LE(offset, 12);
    dirEntries.push(entry);
    offset += png.length;
  }

  // Alle PNG-Blöcke in derselben Reihenfolge hinter Header und Verzeichnis anhängen
  return Buffer.concat([header, ...dirEntries, ...pngEntries.map((e) => e.png)]);
}

/**
 * Kodiert eine prozedurale Zeichenfunktion als unkomprimierte 24-Bit-BMP-Datei (BGR, Bottom-Up,
 * 4-Byte-Zeilen-Padding), wie sie der Windows-NSIS-Installer für Header und Sidebar benötigt.
 *
 * @param {number} width Bildbreite in Pixeln.
 * @param {number} height Bildhöhe in Pixeln.
 * @param {(x: number, y: number, w: number, h: number) => [number, number, number]} rgbFn Pixel-Shader-Funktion.
 * @returns {Buffer} Fertige `.bmp`-Datei.
 */
function encodeBmp24(width, height, rgbFn) {
  const rowStride = Math.ceil((width * 3) / 4) * 4;
  const pixelSize = rowStride * height;
  const fileSize = 54 + pixelSize;
  const buf = Buffer.alloc(fileSize, 0);

  // BITMAPFILEHEADER (14 Byte)
  buf.write('BM', 0, 'ascii');
  buf.writeUInt32LE(fileSize, 2);
  buf.writeUInt32LE(54, 10);

  // BITMAPINFOHEADER (40 Byte)
  buf.writeUInt32LE(40, 14);
  buf.writeInt32LE(width, 18);
  buf.writeInt32LE(height, 22);
  buf.writeUInt16LE(1, 26); // Farbebenen
  buf.writeUInt16LE(24, 28); // 24-Bit BGR
  buf.writeUInt32LE(pixelSize, 34);

  // Alle Bildzeilen durchlaufen und im BMP-Bottom-Up-Format (von unten nach oben) ablegen
  for (let y = 0; y < height; y++) {
    // BMP speichert Zeilen standardmäßig umgekehrt von unten nach oben
    const bmpRow = height - 1 - y;
    const rowOffset = 54 + bmpRow * rowStride;
    // Jedes Pixel der Zeile im BMP-spezifischen BGR-Byteformat schreiben
    for (let x = 0; x < width; x++) {
      const [r, g, b] = rgbFn(x, y, width, height);
      const px = rowOffset + x * 3;
      buf[px] = b;
      buf[px + 1] = g;
      buf[px + 2] = r;
    }
  }
  return buf;
}

// App-Icons in drei Auflösungen generieren (512px für macOS/Linux/Desktop, 256px + 48px für Windows .ico)
const png512 = drawRoundedFluentIcon(512);
const png256 = drawRoundedFluentIcon(256);
const png48 = drawRoundedFluentIcon(48);

fs.writeFileSync(path.join(buildDir, 'icon.png'), png512);
fs.writeFileSync(
  path.join(buildDir, 'icon.ico'),
  createIcoFromPngs([
    { size: 256, png: png256 },
    { size: 48, png: png48 },
  ]),
);

// NSIS-Header-BMP (150x57) — weißer Hintergrund mit Fluent-blauem Abschlussstreifen und Verlaufsecke
const headerBmp = encodeBmp24(150, 57, (x, y, w, h) => {
  // Untere 4 Pixel als durchgehende Fluent-blaue Akzentlinie färben
  if (y >= h - 4) return [0, 120, 212];
  // Rechts mittig ein dezentes blaues Akzentfeld mit leichtem Verlauf zeichnen
  if (x > w - 42 && y > 10 && y < h - 14) {
    const t = (x - (w - 42)) / 42;
    return [0, Math.round(120 - t * 20), Math.round(212 - t * 30)];
  }
  return [255, 255, 255];
});
fs.writeFileSync(path.join(buildDir, 'installerHeader.bmp'), headerBmp);

// NSIS-Sidebar-BMP (164x314) — vertikales/diagonales Fluent-Verlaufspanel für die Willkommensseite
const sidebarBmp = encodeBmp24(164, 314, (x, y, w, h) => {
  const t = (x / w) * 0.35 + (y / h) * 0.65;
  const r = Math.round(0 + t * 12);
  const g = Math.round(126 - t * 44);
  const b = Math.round(220 - t * 56);
  // Dezenter geometrischer Akzentring im oberen Mittelbereich
  const d = Math.hypot(x - w / 2, y - 92);
  // Weißen Ring zeichnen, wenn der Radius zwischen 26 und 32 Pixeln liegt
  if (d >= 26 && d <= 32) return [255, 255, 255];
  // Heller blauer Kern innerhalb des Akzentrings
  if (d < 20) return [32, 152, 238];
  return [r, g, b];
});
fs.writeFileSync(path.join(buildDir, 'installerSidebar.bmp'), sidebarBmp);

console.log('[generate-assets] Generated icon.png, icon.ico, installerHeader.bmp, installerSidebar.bmp in apps/desktop/build/');

