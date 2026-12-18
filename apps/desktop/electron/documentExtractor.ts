import MsgReader from '@kenjiuno/msgreader';
import JSZip from 'jszip';
import mammoth from 'mammoth';
import { execFile } from 'node:child_process';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { promisify } from 'node:util';

const execFileAsync = promisify(execFile);

export interface RawSheetData {
  name: string;
  rows: string[][];
}

export interface DocumentExtractionResult {
  text: string;
  format: string;
}

// TypeScript compiles electron/*.ts to CommonJS; eval'd import() preserves native ESM loading for mdb-reader on Node 20/Electron.
const dynamicImport = new Function('specifier', 'return import(specifier);') as <T>(
  specifier: string,
) => Promise<T>;

function formatAccessCellValue(value: unknown): string {
  if (value === null || value === undefined) return '';
  if (value instanceof Date) {
    if (Number.isNaN(value.getTime())) return '';
    return value.toISOString().slice(0, 10);
  }
  if (Buffer.isBuffer(value) || value instanceof Uint8Array) {
    return '';
  }
  if (typeof value === 'boolean') {
    return value ? 'Ja' : 'Nein';
  }
  if (typeof value === 'object') {
    return JSON.stringify(value);
  }
  return String(value).trim();
}

const ACCESS_PS_FALLBACK = `
param([Parameter(Mandatory=$true)][string]$InputJsonPath)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$cfg = Get-Content -Path $InputJsonPath -Raw -Encoding UTF8 | ConvertFrom-Json
$dbPath = [string]$cfg.dbPath
$pw = [string]$cfg.password
$pwEsc = $pw.Replace("'", "''")

function Open-AccessConnection([string]$path, [string]$pwd) {
  $providers = @('Microsoft.ACE.OLEDB.16.0', 'Microsoft.ACE.OLEDB.12.0')
  foreach ($prov in $providers) {
    try {
      $cs = "Provider=$prov;Data Source=$path;"
      if ($pwd) { $cs += "Jet OLEDB:Database Password=$pwd;" }
      $conn = New-Object System.Data.OleDb.OleDbConnection($cs)
      $conn.Open()
      return @{ type = 'oledb'; conn = $conn }
    } catch {}
  }

  try {
    $ocs = "Driver={Microsoft Access Driver (*.mdb, *.accdb)};Dbq=$path;"
    if ($pwd) { $ocs += "Pwd=$pwd;" }
    $conn = New-Object System.Data.Odbc.OdbcConnection($ocs)
    $conn.Open()
    return @{ type = 'odbc'; conn = $conn }
  } catch {
    throw "Kein Access OLEDB/ODBC-Treiber verfuegbar oder Datei gesperrt: $($_.Exception.Message)"
  }
}

$opened = Open-AccessConnection $dbPath $pwEsc
$conn = $opened.conn
$sheets = New-Object System.Collections.ArrayList

try {
  $schema = $conn.GetSchema("Tables")
  foreach ($tableRow in $schema.Rows) {
    $tType = [string]$tableRow["TABLE_TYPE"]
    $tName = [string]$tableRow["TABLE_NAME"]
    if ($tType -ne "TABLE" -and $tType -ne "VIEW") { continue }
    if (-not $tName -or $tName.StartsWith("MSys") -or $tName.StartsWith("~")) { continue }

    try {
      $cmd = $conn.CreateCommand()
      $safeName = $tName.Replace("]", "]]")
      $cmd.CommandText = "SELECT * FROM [$safeName]"
      $reader = $cmd.ExecuteReader()
      $colCount = $reader.FieldCount
      if ($colCount -le 0) { $reader.Close(); continue }

      $headers = @()
      for ($c = 0; $c -lt $colCount; $c++) {
        $headers += [string]$reader.GetName($c)
      }

      $rows = New-Object System.Collections.ArrayList
      [void]$rows.Add($headers)

      while ($reader.Read()) {
        $r = @()
        for ($c = 0; $c -lt $colCount; $c++) {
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
      $reader.Close()

      if ($rows.Count -gt 1) {
        [void]$sheets.Add(@{ name = $tName; rows = $rows.ToArray() })
      }
    } catch {}
  }
} finally {
  $conn.Close()
}

ConvertTo-Json -InputObject $sheets.ToArray() -Depth 8 -Compress
`;

async function inspectAccessViaWindowsEngine(
  fileName: string,
  buffer: Buffer,
  password?: string,
): Promise<RawSheetData[]> {
  if (process.platform !== 'win32') return [];

  const ext = path.extname(fileName).toLowerCase() === '.mdb' ? '.mdb' : '.accdb';
  const tmpDir = await fs.mkdtemp(path.join(os.tmpdir(), 'ki-accdb-'));
  const dbPath = path.join(tmpDir, `input${ext}`);
  const psPath = path.join(tmpDir, 'read-access.ps1');
  const cfgPath = path.join(tmpDir, 'cfg.json');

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
    if (!trimmed) return [];
    const parsed = JSON.parse(trimmed) as RawSheetData | RawSheetData[];
    return Array.isArray(parsed) ? parsed : [parsed];
  } finally {
    await fs.rm(tmpDir, { recursive: true, force: true }).catch(() => undefined);
  }
}

/**
 * Liest alle Benutzertabellen einer Microsoft Access Datei (.accdb / .mdb) 100 % offline aus.
 * Fehlertolerant pro Tabelle/Spalte + Windows Access Engine Fallback (OLEDB/ODBC).
 */
export async function inspectAccessDatabase(
  fileName: string,
  buffer: Buffer,
  password?: string,
): Promise<RawSheetData[]> {
  const sheets: RawSheetData[] = [];
  let primaryError: string | null = null;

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

    for (const tableName of tableNames) {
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

        if (records.length === 0) continue;

        const rows: string[][] = [activeCols];
        for (const rec of records) {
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

  if (sheets.length > 0) {
    return sheets;
  }

  if (process.platform === 'win32') {
    try {
      const winSheets = await inspectAccessViaWindowsEngine(fileName, buffer, password);
      if (winSheets.length > 0) {
        return winSheets;
      }
    } catch (winErr) {
      if (!primaryError) {
        primaryError = winErr instanceof Error ? winErr.message : String(winErr);
      }
    }
  }

  if (primaryError) {
    throw new Error(
      `Access-Datenbank "${fileName}" konnte nicht gelesen werden (${primaryError}). Tipp: Falls passwortgeschützt, trage das Access-Passwort neben der Datei ein.`,
    );
  }

  return [];
}

function decodeXmlEntities(raw: string): string {
  return raw
    .replace(/<!\[CDATA\[([\s\S]*?)\]\]>/g, '$1')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_m, n: string) => String.fromCharCode(Number(n)));
}

function stripHtmlBasic(html: string): string {
  return html
    .replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(?:p|div|li|tr|h[1-6])>/gi, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/gi, ' ')
    .replace(/[ \t]+/g, ' ')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

function stripRtfBasic(rtf: string): string {
  let text = rtf;
  for (const kw of ['fonttbl', 'colortbl', 'stylesheet', 'info', 'pict', 'object', '*']) {
    const marker = `{\\${kw}`;
    let idx = text.indexOf(marker);
    while (idx !== -1) {
      let depth = 0;
      let end = idx;
      for (; end < text.length; end++) {
        if (text[end] === '{' && text[end - 1] !== '\\') depth++;
        else if (text[end] === '}' && text[end - 1] !== '\\') {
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

  text = text
    .replace(/\\par\b/g, '\n')
    .replace(/\\line\b/g, '\n')
    .replace(/\\tab\b/g, '\t')
    .replace(/\\u(-?\d+)\??/g, (_m, codeStr: string) => {
      let code = Number(codeStr);
      if (code < 0) code += 65536;
      return String.fromCharCode(code);
    })
    .replace(/(?:\\'[0-9a-fA-F]{2})+/g, (seq) => {
      const matches = seq.match(/[0-9a-fA-F]{2}/g) ?? [];
      const bytes = new Uint8Array(matches.map((h) => parseInt(h, 16)));
      return new TextDecoder('windows-1252').decode(bytes);
    })
    .replace(/\\[a-zA-Z]+-?\d* ?/g, '')
    .replace(/\\([{}\\])/g, '$1')
    .replace(/[{}]/g, '')
    .replace(/[ \t]+\n/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();

  return text;
}

async function extractOdtText(buffer: Buffer): Promise<string> {
  const zip = await JSZip.loadAsync(buffer);
  const contentXml = await zip.file('content.xml')?.async('string');
  if (!contentXml) return '';

  const withBreaks = contentXml
    .replace(/<text:line-break\s*\/>/g, '\n')
    .replace(/<text:tab\s*\/>/g, '\t')
    .replace(/<\/(?:text:p|text:h|table:table-row|table:table-cell)>/g, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/[ \t]+\n/g, '\n')
    .replace(/\n{3,}/g, '\n\n');

  return decodeXmlEntities(withBreaks).trim();
}

async function extractPptxText(buffer: Buffer): Promise<string> {
  const zip = await JSZip.loadAsync(buffer);
  const slideNames = Object.keys(zip.files)
    .filter((name) => /^ppt\/slides\/slide\d+\.xml$/i.test(name))
    .sort((a, b) => {
      const na = parseInt(a.match(/\d+/)?.[0] || '0', 10);
      const nb = parseInt(b.match(/\d+/)?.[0] || '0', 10);
      return na - nb;
    });

  const slideTexts: string[] = [];
  for (const slideName of slideNames) {
    const xml = await zip.file(slideName)?.async('string');
    if (!xml) continue;
    const runs = Array.from(xml.matchAll(/<a:t>([\s\S]*?)<\/a:t>/g)).map((m) =>
      decodeXmlEntities(m[1]),
    );
    const cleaned = xml
      .replace(/<\/a:p>/g, '\n')
      .replace(/<a:br\s*\/>/g, '\n')
      .replace(/<[^>]+>/g, ' ')
      .replace(/[ \t]+/g, ' ')
      .replace(/\n{2,}/g, '\n');
    const finalSlide = decodeXmlEntities(cleaned).trim() || runs.join(' ').trim();
    if (finalSlide) slideTexts.push(finalSlide);
  }

  return slideTexts.join('\n\n---\n\n');
}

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
  if (data.senderName || senderAddr) {
    headerLines.push(`${data.senderName || ''}\n${senderAddr}`.trim());
  }

  for (const rec of data.recipients ?? []) {
    const recEmail =
      (rec as { smtpAddress?: string; email?: string }).smtpAddress ||
      (rec as { email?: string }).email ||
      '';
    if (rec.name || recEmail) {
      headerLines.push(`${rec.name || ''}\n${recEmail}`.trim());
    }
  }

  const bodyText = data.body?.trim()
    ? data.body
    : data.bodyHtml?.trim()
      ? stripHtmlBasic(decodeXmlEntities(data.bodyHtml))
      : '';

  if (bodyText.trim()) {
    sections.push(bodyText.trim());
  }

  // Fallback auf Absender/Empfänger falls der Nachrichtentext leer war
  if (sections.length === 0 && headerLines.length > 0) {
    sections.push(...headerLines);
  } else if (headerLines.length > 0 && sections.length > 0) {
    const bodyLower = sections[0].toLowerCase();
    for (const h of headerLines) {
      const emailMatch = h.match(/[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/);
      if (emailMatch && !bodyLower.includes(emailMatch[0].toLowerCase())) {
        sections.push(h);
      }
    }
  }

  return sections.join('\n\n---\n\n');
}

function decodeBufferFallback(buffer: Buffer): string {
  const utf8 = buffer.toString('utf8');
  if (utf8.includes('\uFFFD')) {
    return new TextDecoder('windows-1252').decode(buffer);
  }
  return utf8;
}

/**
 * Universeller Dokument-Extraktor für PDF, Word (.docx/.odt/.rtf), PowerPoint (.pptx),
 * Outlook-Mails (.msg/.eml), HTML, XML sowie beliebige Textdokumente.
 */
export async function extractUniversalDocument(
  fileName: string,
  buffer: Buffer,
): Promise<DocumentExtractionResult> {
  const ext = path.extname(fileName).toLowerCase();

  if (ext === '.pdf') {
    // eslint-disable-next-line @typescript-eslint/no-require-imports
    const pdfParse = require('pdf-parse/lib/pdf-parse.js') as (
      buf: Buffer,
    ) => Promise<{ text: string }>;
    const parsed = await pdfParse(buffer);
    return { text: parsed.text ?? '', format: 'pdf' };
  }

  if (ext === '.docx') {
    const result = await mammoth.extractRawText({ buffer });
    return { text: result.value ?? '', format: 'docx' };
  }

  if (ext === '.odt') {
    return { text: await extractOdtText(buffer), format: 'odt' };
  }

  if (ext === '.pptx') {
    return { text: await extractPptxText(buffer), format: 'pptx' };
  }

  if (ext === '.msg') {
    return { text: extractMsgText(buffer), format: 'msg' };
  }

  if (ext === '.rtf') {
    return { text: stripRtfBasic(buffer.toString('latin1')), format: 'rtf' };
  }

  if (ext === '.html' || ext === '.htm') {
    return { text: stripHtmlBasic(decodeXmlEntities(decodeBufferFallback(buffer))), format: 'html' };
  }

  return { text: decodeBufferFallback(buffer), format: ext.replace(/^\./, '') || 'text' };
}
