/**
 * @file documentExtractor.ts
 * @description Offline-Extraktion von Dokumentinhalten und Microsoft-Access-Datenbanken im Electron-Main-Prozess.
 *
 * Aufgabe & Wichtigkeit:
 * - Verarbeitet vertrauliche Kontaktquellen (PDF, DOCX, ODT, PPTX, Outlook-MSG, RTF, HTML, Klartext)
 *   sowie `.accdb`/`.mdb`-Datenbanken 100 % lokal auf dem Gerät ohne Cloud-Upload.
 * - Beugt Datenverlust bei HTML/XML/ODT/PPTX vor, indem Entities erst NACH dem Entfernen von Tags
 *   dekodiert werden (maskierte Adressen wie `&lt;max@firma.de&gt;` bleiben erhalten).
 * - Fängt fehlende JS-Unterstützung bei verschlüsselten oder modernen Access-Datenbanken unter Windows
 *   über einen eingebetteten PowerShell-OLEDB/ODBC-Fallback ab.
 *
 * Modul-Zusammenhänge:
 * - Aufgerufen von `main.ts` (`file:extract-document` und `file:inspect-accdb`).
 * - Über `preload.ts` durch `apps/desktop/src/services/fileProcessor.ts` genutzt, bevor
 *   die Weiterverarbeitung durch `@kontakt-import/shared` erfolgt.
 */

import MsgReader from '@kenjiuno/msgreader';
import JSZip from 'jszip';
import mammoth from 'mammoth';
import { execFile } from 'node:child_process';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { promisify } from 'node:util';

const execFileAsync = promisify(execFile);

/** Rohe Tabellendaten eines ausgelesenen Access-Tables oder Views (`inspectAccessDatabase`). */
export interface RawSheetData {
  /** Tabellen- bzw. Abfragename aus der Access-Datenbank. */
  name: string;
  /** 2D-Zellenmatrix inklusive Kopfzeile in `rows[0]`. */
  rows: string[][];
}

/** Ergebnis der lokalen Text-Extraktion inklusive erkanntem Formatkürzel (`extractUniversalDocument`). */
export interface DocumentExtractionResult {
  /** Extrahierter und normalisierter Rohtext für die Kontaktextraktion. */
  text: string;
  /** Erkanntes Dokumentformat (z. B. `pdf`, `docx`, `msg`, `html`). */
  format: string;
}

// TypeScript kompiliert electron/*.ts nach CommonJS; eval'd import() bewahrt natives ESM-Laden für mdb-reader unter Node 20/Electron.
const dynamicImport = new Function('specifier', 'return import(specifier);') as <T>(
  specifier: string,
) => Promise<T>;

/**
 * Formatiert einen einzelnen Access-Datenbankwert sicher in einen darstellbaren Zellenstring.
 * Schützt die Tabellenanzeige vor Binärobjekten, ungültigen Datumswerten und `[object Object]`.
 * @param value Rohwert aus `mdb-reader`.
 * @returns Bereinigter Zellentext oder leerer String bei Binärdaten/Nullwerten.
 */
function formatAccessCellValue(value: unknown): string {
  // Null- und Undefined-Werte leer darstellen
  if (value === null || value === undefined) return '';
  // Gültige Datumswerte einheitlich in ISO-Datum (YYYY-MM-DD) überführen
  if (value instanceof Date) {
    if (Number.isNaN(value.getTime())) return '';
    return value.toISOString().slice(0, 10);
  }
  // Binäre OLE-Objekte / Attachments überspringen, um keine Binärzeichen im Text zu erzeugen
  if (Buffer.isBuffer(value) || value instanceof Uint8Array) {
    return '';
  }
  // Wahrheitswerte benutzerfreundlich auf Deutsch abbilden
  if (typeof value === 'boolean') {
    return value ? 'Ja' : 'Nein';
  }
  // Komplexe verschachtelte Objekte als JSON serialisieren
  if (typeof value === 'object') {
    return JSON.stringify(value);
  }
  return String(value).trim();
}

/**
 * Eingebettetes PowerShell-Skript als Windows-OLEDB/ODBC-Fallback für Access-Datenbanken (`.accdb`/`.mdb`).
 * Kommt zum Einsatz, wenn `mdb-reader` (reines JS) bei neueren Access-Versionen oder geschützten
 * Datenbanken keine Tabellen auslesen konnte. Nutzt `ConnectionStringBuilder`, um Sonderzeichen im
 * Dateipfad oder Passwort sicher ohne SQL-/ConnectionString-Injection zu übergeben.
 */
const ACCESS_PS_FALLBACK = `
param([Parameter(Mandatory=$true)][string]$InputJsonPath)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$cfg = Get-Content -Path $InputJsonPath -Raw -Encoding UTF8 | ConvertFrom-Json
$dbPath = [string]$cfg.dbPath
$pw = [string]$cfg.password

# Baut eine sichere OLEDB- oder ODBC-Verbindung mittels ConnectionStringBuilder statt String-Konkatenation auf.
function Open-AccessConnection([string]$path, [string]$pwd) {
  $providers = @('Microsoft.ACE.OLEDB.16.0', 'Microsoft.ACE.OLEDB.12.0')
  # Alle bekannten Microsoft ACE OLEDB Provider-Versionen nacheinander testen
  foreach ($prov in $providers) {
    try {
      $builder = New-Object System.Data.OleDb.OleDbConnectionStringBuilder
      $builder["Provider"] = $prov
      $builder["Data Source"] = $path
      # Optionales Access-Datenbankpasswort nur bei Bedarf anhaengen
      if ($pwd) { $builder["Jet OLEDB:Database Password"] = $pwd }
      $conn = New-Object System.Data.OleDb.OleDbConnection($builder.ConnectionString)
      $conn.Open()
      return @{ type = 'oledb'; conn = $conn }
    } catch {}
  }

  # Falls kein ACE OLEDB-Treiber installiert ist, als zweiten Weg den Windows ODBC-Access-Treiber versuchen
  try {
    $ob = New-Object System.Data.Odbc.OdbcConnectionStringBuilder
    $ob.Driver = "Microsoft Access Driver (*.mdb, *.accdb)"
    $ob["Dbq"] = $path
    # Optionales Access-Passwort fuer ODBC hinterlegen
    if ($pwd) { $ob["Pwd"] = $pwd }
    $conn = New-Object System.Data.Odbc.OdbcConnection($ob.ConnectionString)
    $conn.Open()
    return @{ type = 'odbc'; conn = $conn }
  } catch {
    throw "Kein Access OLEDB/ODBC-Treiber verfuegbar oder Datei gesperrt: $($_.Exception.Message)"
  }
}

$opened = Open-AccessConnection $dbPath $pw
$conn = $opened.conn
$sheets = New-Object System.Collections.ArrayList

# Schema auslesen und fuer jede Benutzertabelle alle Zeilen extrahieren; Verbindung immer im finally schliessen
try {
  $schema = $conn.GetSchema("Tables")
  # Alle sichtbaren Tabellen und Views durchlaufen; Systemtabellen (MSys/~) ueberspringen
  foreach ($tableRow in $schema.Rows) {
    $tType = [string]$tableRow["TABLE_TYPE"]
    $tName = [string]$tableRow["TABLE_NAME"]
    # Nur regulare Tabellen und Abfragen (Views) verarbeiten
    if ($tType -ne "TABLE" -and $tType -ne "VIEW") { continue }
    # Interne Access-Systemtabellen und temporaere Objekte auslassen
    if (-not $tName -or $tName.StartsWith("MSys") -or $tName.StartsWith("~")) { continue }

    $reader = $null
    # Einzeltabelle mit eigenem try/catch absichern, damit defekte Views nicht alles abbrechen
    try {
      $cmd = $conn.CreateCommand()
      $safeName = $tName.Replace("]", "]]")
      $cmd.CommandText = "SELECT * FROM [$safeName]"
      $reader = $cmd.ExecuteReader()
      $colCount = $reader.FieldCount
      # Tabellen ohne Spalten direkt ueberspringen
      if ($colCount -le 0) { continue }

      $headers = @()
      # Spaltennamen fuer die Tabellen-Kopfzeile einsammeln
      for ($c = 0; $c -lt $colCount; $c++) {
        $headers += [string]$reader.GetName($c)
      }

      $rows = New-Object System.Collections.ArrayList
      [void]$rows.Add($headers)

      # Zeilenweise auslesen und Typen einheitlich formatieren
      while ($reader.Read()) {
        $r = @()
        # Alle Spaltenwerte der aktuellen Zeile in lesbare Strings umwandeln
        for ($c = 0; $c -lt $colCount; $c++) {
          # DBNull leer ausgeben, sonst je nach CLR-Typ formatieren
          if ($reader.IsDBNull($c)) {
            $r += ""
          } else {
            $val = $reader.GetValue($c)
            if ($val -is [byte[]]) {
              $r += ""
            } elseif ($val -is [datetime]) {
              $r += $val.ToString("yyyy-MM-dd")
            } elseif ($val -is [bool]) {
              if ($val) { $r += "Ja" } else { $r += "Nein" }
            } else {
              $r += [string]$val
            }
          }
        }
        [void]$rows.Add($r)
      }

      # Nur Tabellen mit mindestens einer echten Datenzeile uebernehmen
      if ($rows.Count -gt 1) {
        [void]$sheets.Add(@{ name = $tName; rows = $rows.ToArray() })
      }
    } catch {
      # Beschaedigte oder nicht lesbare Einzeltabelle ueberspringen
    } finally {
      # Reader im Fehler- und Erfolgsfall deterministisch schliessen
      if ($reader) {
        try { $reader.Close() } catch {}
      }
    }
  }
} finally {
  $conn.Close()
}

ConvertTo-Json -InputObject $sheets.ToArray() -Depth 8 -Compress
`;

/**
 * Liest Access-Datenbanken unter Windows über OLEDB/ODBC via PowerShell aus, falls `mdb-reader`
 * bei neueren ACCDB-Formaten oder Verschlüsselung fehlschlägt.
 * @param fileName Ursprünglicher Dateiname zur Formatbestimmung (`.mdb` vs. `.accdb`).
 * @param buffer Rohe Access-Datenbank-Bytes.
 * @param password Optionales Datenbankpasswort.
 * @returns Array aus Tabellen mit Kopf- und Datenzeilen.
 */
async function inspectAccessViaWindowsEngine(
  fileName: string,
  buffer: Buffer,
  password?: string,
): Promise<RawSheetData[]> {
  // Nur unter Windows verfügbar, da Microsoft Access Engine COM/OLEDB vorausgesetzt wird
  if (process.platform !== 'win32') return [];

  const ext = path.extname(fileName).toLowerCase() === '.mdb' ? '.mdb' : '.accdb';
  const tmpDir = await fs.mkdtemp(path.join(os.tmpdir(), 'ki-accdb-'));
  const dbPath = path.join(tmpDir, `input${ext}`);
  const psPath = path.join(tmpDir, 'read-access.ps1');
  const cfgPath = path.join(tmpDir, 'cfg.json');

  // Datenbankdatei, Skript und Konfiguration in Temp-Ordner schreiben, ausführen und danach immer löschen
  try {
    await fs.writeFile(dbPath, buffer);
    await fs.writeFile(psPath, `\uFEFF${ACCESS_PS_FALLBACK}`, 'utf8');
    await fs.writeFile(
      cfgPath,
      `\uFEFF${JSON.stringify({ dbPath, password: password || '' })}`,
      'utf8',
    );

    const { stdout } = await execFileAsync(
      'powershell.exe',
      [
        '-NoProfile',
        '-NonInteractive',
        '-WindowStyle',
        'Hidden',
        '-ExecutionPolicy',
        'Bypass',
        '-File',
        psPath,
        '-InputJsonPath',
        cfgPath,
      ],
      { maxBuffer: 25 * 1024 * 1024, windowsHide: true, timeout: 60000 },
    );

    const trimmed = stdout.trim();
    // Leere Ausgabe (z. B. komplett leere Access-Datenbank) als leeres Tabellen-Array behandeln
    if (!trimmed) return [];
    const parsed = JSON.parse(trimmed) as RawSheetData | RawSheetData[];
    return Array.isArray(parsed) ? parsed : [parsed];
  } finally {
    // Temporäre Datenbankkopie und PowerShell-Skript zuverlässig löschen
    await fs.rm(tmpDir, { recursive: true, force: true }).catch(() => undefined);
  }
}

/**
 * Liest alle Benutzertabellen einer Microsoft-Access-Datei (`.accdb` / `.mdb`) 100 % offline aus.
 * Fehlertolerant pro Tabelle/Spalte + automatischer Windows Access Engine Fallback (OLEDB/ODBC).
 * @param fileName Dateiname für Meldungen und Endungserkennung.
 * @param buffer Rohe Access-Datenbank-Bytes.
 * @param password Optionales Datenbankpasswort.
 * @returns Liste aller nicht-leeren Benutzertabellen.
 */
export async function inspectAccessDatabase(
  fileName: string,
  buffer: Buffer,
  password?: string,
): Promise<RawSheetData[]> {
  const sheets: RawSheetData[] = [];
  let primaryError: string | null = null;

  // Primärer plattformunabhängiger Ausleseversuch über reines JavaScript (`mdb-reader`)
  try {
    const mdbMod = await dynamicImport<{
      default: new (buf: Buffer, opts?: { password?: string }) => {
        getTableNames(): string[];
        getTable(name: string): {
          getColumnNames(): string[];
          getData(opts?: { columns?: string[]; rowLimit?: number }): Array<Record<string, unknown>>;
        };
      };
    }>('mdb-reader');

    const MDBReader = mdbMod.default;
    const reader = new MDBReader(buffer, password ? { password } : undefined);
    const tableNames = reader.getTableNames();

    // Alle Tabellen der Datenbank durchlaufen und interne Systemtabellen überspringen
    for (const tableName of tableNames) {
      if (tableName.startsWith('MSys') || tableName.startsWith('~')) continue;

      // Einzeltabelle gekapselt verarbeiten, damit defekte Tabellen nicht den Gesamtimport stoppen
      try {
        const table = reader.getTable(tableName);
        const colNames = table.getColumnNames();
        if (colNames.length === 0) continue;

        let activeCols = colNames;
        let records: Array<Record<string, unknown>> = [];

        // Zuerst alle Spalten gemeinsam lesen; bei komplexen Spaltentypen einzeln sondieren
        try {
          records = table.getData();
        } catch {
          // Einzelne komplexe Access-Spalten (z. B. Anlagen/OLE) überspringen und restliche Spalten lesen
          activeCols = [];
          for (const col of colNames) {
            try {
              table.getData({ columns: [col], rowLimit: 1 });
              activeCols.push(col);
            } catch {
              // Nicht unterstützten Spaltentyp auslassen
            }
          }
          if (activeCols.length === 0) continue;
          records = table.getData({ columns: activeCols });
        }

        // Leere Tabellen ohne Datensätze nicht in die Auswahl aufnehmen
        if (records.length === 0) continue;

        const rows: string[][] = [activeCols];
        // Jede Datenbankzeile in einheitliche String-Zellen umwandeln
        for (const rec of records) {
          // Jede aktive Spalte dieser Zeile sicher formatieren
          rows.push(activeCols.map((col) => formatAccessCellValue(rec[col])));
        }
        sheets.push({ name: tableName, rows });
      } catch {
        // Einzelne beschädigte oder verknüpfte Systemtabelle überspringen
      }
    }
  } catch (err) {
    primaryError = err instanceof Error ? err.message : String(err);
  }

  // Bei Erfolg direkt zurückgeben, ohne den langsameren PowerShell-Fallback zu starten
  if (sheets.length > 0) {
    return sheets;
  }

  // Unter Windows bei fehlgeschlagenem JS-Parser die lokal installierte Access-Engine testen
  if (process.platform === 'win32') {
    try {
      const winSheets = await inspectAccessViaWindowsEngine(fileName, buffer, password);
      if (winSheets.length > 0) {
        return winSheets;
      }
    } catch (winErr) {
      // Erstfehler beibehalten, wenn auch der Windows-Fallback scheitert
      if (!primaryError) {
        primaryError = winErr instanceof Error ? winErr.message : String(winErr);
      }
    }
  }

  // Konkrete Ursache melden, damit der Nutzer ggf. ein Access-Passwort nachreichen kann
  if (primaryError) {
    throw new Error(
      `Access-Datenbank "${fileName}" konnte nicht gelesen werden (${primaryError}). Tipp: Falls passwortgeschützt, trage das Access-Passwort neben der Datei ein.`,
    );
  }

  return [];
}

/** Häufige benannte HTML-/XML-Entities inklusive deutscher Umlaute und Typografiezeichen. */
const NAMED_HTML_ENTITIES: Record<string, string> = {
  amp: '&',
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'",
  nbsp: ' ',
  auml: 'ä',
  ouml: 'ö',
  uuml: 'ü',
  szlig: 'ß',
  Auml: 'Ä',
  Ouml: 'Ö',
  Uuml: 'Ü',
  euro: '€',
  ndash: '–',
  mdash: '—',
  laquo: '«',
  raquo: '»',
  copy: '©',
  reg: '®',
  trade: '™',
  hellip: '…',
};

/**
 * Dekodiert XML- und HTML-Entities (benannt, dezimal `&#...;` sowie hexadezimal `&#x...;`).
 * Wichtig: Bei HTML stets NACH dem Entfernen von Tags aufrufen, damit dekodierte `<...>`-Angaben
 * (z. B. `&lt;info@firma.de&gt;`) nicht als HTML-Tags versehentlich abgeschnitten werden.
 * @param raw Rohtext mit HTML/XML-Entities.
 * @returns Text mit dekodierten Unicode-Zeichen.
 */
function decodeXmlEntities(raw: string): string {
  return raw
    .replace(/<!\[CDATA\[([\s\S]*?)\]\]>/g, '$1')
    // Hexadezimale Unicode-Entities innerhalb des gültigen Unicode-Codepoint-Bereichs auflösen
    .replace(/&#x([0-9a-fA-F]+);/gi, (_m, hex: string) => {
      const cp = parseInt(hex, 16);
      return Number.isFinite(cp) && cp > 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : _m;
    })
    // Dezimale Unicode-Entities sicher innerhalb von 1..0x10FFFF dekodieren
    .replace(/&#(\d+);/g, (_m, n: string) => {
      const cp = Number(n);
      return Number.isFinite(cp) && cp > 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : _m;
    })
    // Benannte Entities über die Lookup-Tabelle (exakt oder kleingeschrieben) ersetzen
    .replace(/&([a-zA-Z]+);/g, (full, name: string) => {
      return NAMED_HTML_ENTITIES[name] ?? NAMED_HTML_ENTITIES[name.toLowerCase()] ?? full;
    });
}

/**
 * Entfernt HTML-Tags und Stil-/Skriptblöcke und dekodiert anschließend enthaltene Entities.
 * Durch diese Reihenfolge bleiben maskierte spitzgeklammerte E-Mails wie `&lt;max@firma.de&gt;` erhalten.
 * @param html Roher HTML-Quelltext.
 * @returns Bereinigter Fließtext mit erhaltenen Zeilenumbrüchen.
 */
function stripHtmlBasic(html: string): string {
  const stripped = html
    .replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<!--[\s\S]*?-->/g, ' ')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(?:p|div|li|tr|h[1-6])>/gi, '\n')
    .replace(/<[^>]+>/g, ' ');

  // Entities erst nach dem Tag-Stripping auflösen
  return decodeXmlEntities(stripped)
    .replace(/[ \t]+/g, ' ')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

/**
 * Prüft anhand rückwärtiger Backslash-Parität, ob ein Zeichen in RTF maskiert ist.
 * Beispiel: `\\}` hat 2 Backslashes (gerade -> unescaped `}` beendet Gruppe), `\}` hat 1 (ungerade -> literal).
 * @param text RTF-Quelltext.
 * @param pos Index des geprüften Zeichens (`{` oder `}`).
 * @returns `true`, wenn eine ungerade Anzahl Backslashes direkt davor steht.
 */
function isRtfCharEscaped(text: string, pos: number): boolean {
  let backslashes = 0;
  // Rückwärts alle unmittelbar vorangehenden Backslashes zählen
  for (let i = pos - 1; i >= 0 && text[i] === '\\'; i--) {
    backslashes++;
  }
  return backslashes % 2 === 1;
}

/**
 * Extrahiert Klartext aus RTF-Dokumenten inklusive Umlauten (`\'e4`, `\uXXXX`) sowie
 * geschützten literalen Zeichen (`\\`, `\{`, `\}`).
 * @param rtf Roher RTF-String (als `latin1` gelesen, damit Hex-Bytes erhalten bleiben).
 * @returns Bereinigter Klartext für die Heuristik-Kontakterkennung.
 */
function stripRtfBasic(rtf: string): string {
  let text = rtf;
  // Metadaten- und Binär-Gruppen inklusive verschachtelter Klammern sauber entfernen
  for (const kw of ['fonttbl', 'colortbl', 'stylesheet', 'info', 'pict', 'object', '*']) {
    const marker = `{\\${kw}`;
    let idx = text.indexOf(marker);
    // Alle Vorkommen dieser RTF-Steuergruppe im Dokument entfernen
    while (idx !== -1) {
      let depth = 0;
      let end = idx;
      // Klammer-Tiefe bis zum schließenden Gegenstück der aktuellen Gruppe verfolgen
      for (; end < text.length; end++) {
        // Unmaskierte öffnende Klammern erhöhen die Verschachtelungstiefe, schließende verringern sie
        if (text[end] === '{' && !isRtfCharEscaped(text, end)) depth++;
        else if (text[end] === '}' && !isRtfCharEscaped(text, end)) {
          depth--;
          if (depth <= 0) {
            end++;
            break;
          }
        }
      }
      text = text.slice(0, idx) + ' ' + text.slice(end);
      idx = text.indexOf(marker);
    }
  }

  // Maskierte Literale zuerst über Nullbyte-Platzhalter vor nachfolgendem Klammer-Stripping schützen
  text = text
    .replace(/\\\\/g, '\u0000BSLASH\u0000')
    .replace(/\\\{/g, '\u0000LBRACE\u0000')
    .replace(/\\\}/g, '\u0000RBRACE\u0000')
    .replace(/\\~/g, ' ')
    .replace(/\\_/g, '-')
    .replace(/\\par\b/g, '\n')
    .replace(/\\line\b/g, '\n')
    .replace(/\\tab\b/g, '\t')
    // Vorzeichenbehaftete 16-Bit-Unicode-Escapes (\uN) nach UTF-16 konvertieren
    .replace(/\\u(-?\d+)\??/g, (_m, codeStr: string) => {
      let code = Number(codeStr);
      // Negative RTF-Unicode-Werte gemäß Spezifikation um 65536 verschieben
      if (code < 0) code += 65536;
      return String.fromCharCode(code);
    })
    // Zusammenhängende \'xx-Hex-Sequenzen als Windows-1252-Bytes in korrekte Umlaute dekodieren
    .replace(/(?:\\'[0-9a-fA-F]{2})+/g, (seq) => {
      const matches = seq.match(/[0-9a-fA-F]{2}/g) ?? [];
      // Einzelne Hex-Paare in ein Byte-Array für TextDecoder überführen
      const bytes = new Uint8Array(matches.map((h) => parseInt(h, 16)));
      return new TextDecoder('windows-1252').decode(bytes);
    })
    .replace(/\\[a-zA-Z]+-?\d* ?/g, '')
    .replace(/[{}]/g, '')
    .replace(/\u0000LBRACE\u0000/g, '{')
    .replace(/\u0000RBRACE\u0000/g, '}')
    .replace(/\u0000BSLASH\u0000/g, '\\')
    .replace(/[ \t]+\n/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();

  return text;
}

/**
 * Extrahiert Text aus OpenDocument-Textdateien (`.odt`) durch Lesen der `content.xml` im ZIP-Archiv.
 * @param buffer Rohe ODT-Datei-Bytes.
 * @returns Bereinigter Fließtext.
 */
async function extractOdtText(buffer: Buffer): Promise<string> {
  const zip = await JSZip.loadAsync(buffer);
  const contentXml = await zip.file('content.xml')?.async('string');
  // Leere Rückgabe bei ungültiger oder inhaltsloser ODT-Datei
  if (!contentXml) return '';

  const withBreaks = contentXml
    .replace(/<text:line-break\s*\/>/g, '\n')
    .replace(/<text:tab\s*\/>/g, '\t')
    .replace(/<\/(?:text:p|text:h|table:table-row|table:table-cell)>/g, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/[ \t]+\n/g, '\n')
    .replace(/\n{3,}/g, '\n\n');

  // Entities erst nach dem Entfernen der XML-Tags auflösen
  return decodeXmlEntities(withBreaks).trim();
}

/**
 * Extrahiert Text aus allen nummerierten PowerPoint-Folien (`.pptx`) in korrekter numerischer Reihenfolge.
 * Wichtig, damit Visitenkarten-/Team-Folien getrennt durch `---` verarbeitet werden.
 * @param buffer Rohe PPTX-Datei-Bytes.
 * @returns Folientexte mit Trennern.
 */
async function extractPptxText(buffer: Buffer): Promise<string> {
  const zip = await JSZip.loadAsync(buffer);
  // Folien-XMLs filtern und numerisch aufsteigend sortieren, damit Kontaktblöcke foliengetreu bleiben
  const slideNames = Object.keys(zip.files)
    // Nur echte Folien-XMLs berücksichtigen (keine Layouts, Master oder Notes)
    .filter((name) => /^ppt\/slides\/slide\d+\.xml$/i.test(name))
    // Foliennummern numerisch vergleichen (slide2 vor slide10)
    .sort((a, b) => {
      const na = parseInt(a.match(/\d+/)?.[0] || '0', 10);
      const nb = parseInt(b.match(/\d+/)?.[0] || '0', 10);
      return na - nb;
    });

  const slideTexts: string[] = [];
  // Jede Folie einzeln einlesen und Textläufe zusammenführen
  for (const slideName of slideNames) {
    const xml = await zip.file(slideName)?.async('string');
    if (!xml) continue;
    // Fallback-Extraktion über <a:t>-Text-Runs für Folien ohne Absatz-Tags
    const runs = Array.from(xml.matchAll(/<a:t>([\s\S]*?)<\/a:t>/g)).map((m) =>
      decodeXmlEntities(m[1].replace(/<[^>]+>/g, '')),
    );
    const cleaned = xml
      .replace(/<\/a:p>/g, '\n')
      .replace(/<a:br\s*\/>/g, '\n')
      .replace(/<[^>]+>/g, ' ')
      .replace(/[ \t]+/g, ' ')
      .replace(/\n{2,}/g, '\n');
    const finalSlide = decodeXmlEntities(cleaned).trim() || runs.join(' ').trim();
    // Nur nicht-leere Folien an die Gesamtausgabe anhängen
    if (finalSlide) slideTexts.push(finalSlide);
  }

  return slideTexts.join('\n\n---\n\n');
}

/**
 * Liest Outlook-`.msg`-Dateien lokal per `@kenjiuno/msgreader` aus (Textkörper sowie Absender/Empfänger).
 * @param buffer Rohe MSG-Datei-Bytes.
 * @returns Kombinierter Text aus Nachricht und Kopfzeilen für die Kontaktextraktion.
 */
function extractMsgText(buffer: Buffer): string {
  const reader = new MsgReader(
    new DataView(buffer.buffer, buffer.byteOffset, buffer.byteLength),
  );
  const data = reader.getFileData();

  const sections: string[] = [];
  const headerLines: string[] = [];
  const senderAddr =
    (data as { senderSmtpAddress?: string; senderEmail?: string }).senderSmtpAddress ||
    data.senderEmail ||
    '';
  // Absenderdaten als potenziellen Kontaktblock vormerken
  if (data.senderName || senderAddr) {
    headerLines.push(`${data.senderName || ''}\n${senderAddr}`.trim());
  }

  // Alle Empfängerzeilen für eventuelle Signatur-/Header-Treffer sammeln
  for (const rec of data.recipients ?? []) {
    const recEmail =
      (rec as { smtpAddress?: string; email?: string }).smtpAddress ||
      (rec as { email?: string }).email ||
      '';
    if (rec.name || recEmail) {
      headerLines.push(`${rec.name || ''}\n${recEmail}`.trim());
    }
  }

  // Bei HTML-Mails Tags strippen, bevor HTML-Entities dekodiert werden
  const bodyText = data.body?.trim()
    ? data.body
    : data.bodyHtml?.trim()
      ? stripHtmlBasic(data.bodyHtml)
      : '';

  // Nicht-leeren Nachrichtentext (inklusive E-Mail-Signaturen) als Hauptsektion übernehmen
  if (bodyText.trim()) {
    sections.push(bodyText.trim());
  }

  // Fallback auf Absender/Empfänger falls der Nachrichtentext leer war; sonst fehlende Header-Mails ergänzen
  if (sections.length === 0 && headerLines.length > 0) {
    sections.push(...headerLines);
  } else if (headerLines.length > 0 && sections.length > 0) {
    const bodyLower = sections[0].toLowerCase();
    // Fehlende Kopfzeilen-E-Mails ergänzen, die noch nicht im Mail-Body vorkommen
    for (const h of headerLines) {
      const emailMatch = h.match(/[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/);
      if (emailMatch && !bodyLower.includes(emailMatch[0].toLowerCase())) {
        sections.push(h);
      }
    }
  }

  return sections.join('\n\n---\n\n');
}

/**
 * Dekodiert Text-Puffer bevorzugt als UTF-8 und weicht bei Ersetzungszeichen (`\uFFFD`) auf Windows-1252 aus.
 * @param buffer Roher Datei-Puffer.
 * @returns Dekodierter String ohne Umlaut-Verlust bei Legacy-Windows-Dateien.
 */
function decodeBufferFallback(buffer: Buffer): string {
  const utf8 = buffer.toString('utf8');
  // Bei defekten UTF-8-Bytes automatisch Windows-1252 (häufig bei älteren deutschen Exporten) nutzen
  if (utf8.includes('\uFFFD')) {
    return new TextDecoder('windows-1252').decode(buffer);
  }
  return utf8;
}

/**
 * Universeller Dokument-Extraktor für PDF, Word (`.docx`/`.odt`/`.rtf`), PowerPoint (`.pptx`),
 * Outlook-Mails (`.msg`/`.eml`), HTML, XML sowie beliebige Textdokumente.
 * Läuft komplett lokal im Electron-Main-Prozess über `main.ts` (`file:extract-document`).
 * @param fileName Ursprünglicher Dateiname inkl. Endung.
 * @param buffer Roher Datei-Inhalt.
 * @returns Extrahierter Klartext und erkannte Formatkennung.
 */
export async function extractUniversalDocument(
  fileName: string,
  buffer: Buffer,
): Promise<DocumentExtractionResult> {
  const ext = path.extname(fileName).toLowerCase();

  // PDF lokal per pdf-parse auslesen
  if (ext === '.pdf') {
    // eslint-disable-next-line @typescript-eslint/no-require-imports
    const pdfParse = require('pdf-parse/lib/pdf-parse.js') as (
      buf: Buffer,
    ) => Promise<{ text: string }>;
    const parsed = await pdfParse(buffer);
    return { text: parsed.text ?? '', format: 'pdf' };
  }

  // Word-DOCX-Dokumente lokal per mammoth auslesen
  if (ext === '.docx') {
    const result = await mammoth.extractRawText({ buffer });
    return { text: result.value ?? '', format: 'docx' };
  }

  // OpenDocument-Textdateien (.odt) über content.xml entpacken
  if (ext === '.odt') {
    return { text: await extractOdtText(buffer), format: 'odt' };
  }

  // PowerPoint-Präsentationen (.pptx) folienweise entpacken
  if (ext === '.pptx') {
    return { text: await extractPptxText(buffer), format: 'pptx' };
  }

  // Outlook-MSG-Dateien inklusive Absender/Empfänger lokal parsen
  if (ext === '.msg') {
    return { text: extractMsgText(buffer), format: 'msg' };
  }

  // Rich-Text-Format (.rtf) unter Beibehaltung der Codepage-Hex-Sequenzen strippen
  if (ext === '.rtf') {
    return { text: stripRtfBasic(buffer.toString('latin1')), format: 'rtf' };
  }

  // HTML-Dateien: Tags vor Entity-Dekodierung entfernen, um maskierte E-Mails nicht zu verlieren
  if (ext === '.html' || ext === '.htm') {
    return { text: stripHtmlBasic(decodeBufferFallback(buffer)), format: 'html' };
  }

  // Alle sonstigen Textformate (z. B. .txt, .eml, .xml) sicher mit UTF-8/Windows-1252-Fallback dekodieren
  return { text: decodeBufferFallback(buffer), format: ext.replace(/^\./, '') || 'text' };
}

