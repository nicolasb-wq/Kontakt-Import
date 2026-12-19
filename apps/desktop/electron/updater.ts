/**
 * @file updater.ts
 * @description Update-Prüfung und Selbst-Aktualisierung für die Desktop-App.
 *
 * Aufgabe & Wichtigkeit:
 * - Ermittelt zuverlässig die installierte Programmversion (`getInstalledVersion`).
 * - Implementiert eine exakte SemVer-2.0-Vergleichslogik (`compareSemver`), damit Versionssprünge
 *   wie `1.2.10 > 1.2.2` oder Prereleases korrekt bewertet werden.
 * - Unterstützt sowohl gepackte Installer-Builds (`electron-updater`) als auch lokale
 *   Source-/Installer-Installationen per GitHub-Abfrage (`install.ps1` / `install.sh`),
 *   wobei Entwickler-Repositories (`.git`) gezielt vor Überschreiben geschützt werden.
 *
 * Modul-Zusammenhänge:
 * - Aufgerufen von `main.ts` (`setupAutoUpdater`, `app:get-version`, `update:check`, `update:install`).
 * - Status-Payloads fließen über `preload.ts` (`update:status`) an `App.tsx` und `Header.tsx`.
 */

import { app } from 'electron';
import { autoUpdater } from 'electron-updater';
import { spawn } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import zlib from 'node:zlib';

/** Basis-URL zum Raw-Inhalt des offiziellen GitHub-Repositories (Branch `main`). */
const REPO_RAW_BASE = 'https://raw.githubusercontent.com/nicolasb-wq/Kontakt-Import/main';
/** URL zur zentralen Root-`package.json`, aus der die aktuell veröffentlichte Versionsnummer gelesen wird. */
const REMOTE_PKG_URL = `${REPO_RAW_BASE}/package.json`;
/** Direkt-Download-URL für das vollständige GitHub-Quellcode-Archiv (`main`-Branch). */
const REPO_ZIP_URL = 'https://codeload.github.com/nicolasb-wq/Kontakt-Import/zip/refs/heads/main';

/**
 * Status-Payload für die Fortschritts- und Schaltflächensteuerung im Header und Update-Banner (`App.tsx` / `Header.tsx`).
 */
export interface UpdateStatusPayload {
  /** Aktueller Zustand der Update-Prüfung oder -Installation. */
  status:
    | 'checking'
    | 'available'
    | 'up-to-date'
    | 'downloading'
    | 'installing'
    | 'downloaded'
    | 'restarting'
    | 'error';
  /** Lokal installierte Version zum Zeitpunkt der Prüfung. */
  currentVersion?: string;
  /** Ermittelte Zielversion auf GitHub bzw. im Release-Feed. */
  version?: string;
  /** Optionale deutschsprachige Fortschritts- oder Fehlermeldung. */
  message?: string;
  /** Fortschritt in Prozent (0–100) für die sichtbare Fortschrittsanzeige in der App. */
  progress?: number;
  /** Zeigt der UI an, ob ein Klick direkt installiert werden kann (Source-Updater bzw. fertig geladenes Paket). */
  canInstallDirect?: boolean;
}

/**
 * Liest die aktuell installierte App-Version aus den lokalen `package.json`-Kandidaten.
 * Wichtig, weil im Entwicklungs- und Monorepo-Modus `app.getVersion()` oft nur die Electron-Version liefert.
 * @returns Installierte Versionszeichenkette (Fallback auf `app.getVersion()` bzw. `'1.4.0'`).
 */
export function getInstalledVersion(): string {
  const candidates = [
    path.resolve(__dirname, '../package.json'),
    path.resolve(__dirname, '../../../package.json'),
  ];
  // Alle erwarteten Paketpfade prüfen, um sowohl im Desktop-Build- als auch Monorepo-Layout fündig zu werden
  for (const p of candidates) {
    try {
      // Nur existierende Dateien einlesen und auf eine gültige Versionsangabe prüfen
      if (fs.existsSync(p)) {
        const parsed = JSON.parse(fs.readFileSync(p, 'utf8')) as { version?: string };
        // Erste gefundene, nicht-leere Version direkt zurückgeben
        if (parsed.version) return parsed.version;
      }
    } catch {
      // Nächsten Pfadkandidaten als Fallback testen, falls Lesen oder JSON-Parsing fehlschlägt
    }
  }
  return app.getVersion() || '1.4.0';
}

/**
 * Zerlegt einen SemVer-2.0-String in numerische Kernkomponenten (`Major.Minor.Patch`)
 * und optionale Prerelease-Tokens. Build-Metadaten (`+...`) werden gemäß SemVer 2.0 ignoriert.
 * @param version Rohe Versionsangabe (z. B. `v1.2.10-beta.2+build1`).
 * @returns Objekt mit `core`-Zahlenarray und `pre`-Tokenarray.
 */
function parseSemver(version: string): { core: number[]; pre: string[] } {
  const withoutBuild = version.trim().replace(/^v/i, '').split('+')[0];
  const dashIdx = withoutBuild.indexOf('-');
  const coreStr = dashIdx === -1 ? withoutBuild : withoutBuild.slice(0, dashIdx);
  const preStr = dashIdx === -1 ? '' : withoutBuild.slice(dashIdx + 1);

  // Jede Punkt-Komponente der Kernversion sicher in eine Ganzzahl umwandeln
  const core = coreStr.split('.').map((n) => {
    const parsed = Number.parseInt(n, 10);
    return Number.isFinite(parsed) ? parsed : 0;
  });
  // Fehlende Minor/Patch-Stellen auf mindestens 3 Kernkomponenten auffüllen
  while (core.length < 3) core.push(0);

  // Prerelease-Segmente (falls vorhanden) in nicht-leere Teil-Tokens aufsplitten
  const pre = preStr ? preStr.split('.').filter((part) => part.length > 0) : [];
  return { core, pre };
}

/**
 * Vergleicht zwei SemVer-2.0-Versionen exakt nach Spezifikation (`1.2.3-beta < 1.2.3`, `1.2.10 > 1.2.2`).
 * Verhindert falsche lexikografische Vergleiche und unnötige Downgrade-Meldungen.
 * @param a Erste Version (z. B. Remote-Version).
 * @param b Zweite Version (z. B. installierte Version).
 * @returns `1`, falls `a > b`; `-1`, falls `a < b`; `0`, falls gleichwertig.
 */
export function compareSemver(a: string, b: string): number {
  const pa = parseSemver(a);
  const pb = parseSemver(b);
  const coreLen = Math.max(pa.core.length, pb.core.length, 3);

  // Zuerst Major, Minor, Patch numerisch Stelle für Stelle vergleichen
  for (let i = 0; i < coreLen; i++) {
    const va = pa.core[i] ?? 0;
    const vb = pb.core[i] ?? 0;
    // Höherer numerischer Teil entscheidet sofort die Rangfolge
    if (va > vb) return 1;
    if (va < vb) return -1;
  }

  // Bei gleicher Kernversion gewinnt gemäß SemVer 2.0 immer ein reguläres Release gegenüber einem Prerelease
  if (pa.pre.length === 0 && pb.pre.length === 0) return 0;
  if (pa.pre.length === 0) return 1;
  if (pb.pre.length === 0) return -1;

  const preLen = Math.max(pa.pre.length, pb.pre.length);
  // Prerelease-Identifier paarweise vergleichen (längere Listen sind höher; numerisch vor alphanumerisch)
  for (let i = 0; i < preLen; i++) {
    const ia = pa.pre[i];
    const ib = pb.pre[i];
    // Ein früher endendes Prerelease hat die niedrigere Priorität
    if (ia === undefined) return -1;
    if (ib === undefined) return 1;

    const aNum = /^\d+$/.test(ia);
    const bNum = /^\d+$/.test(ib);
    // Zwei rein numerische Tokens als Zahlen vergleichen, sonst lexikografisch bzw. numerisch < alphanumerisch
    if (aNum && bNum) {
      const na = Number.parseInt(ia, 10);
      const nb = Number.parseInt(ib, 10);
      if (na > nb) return 1;
      if (na < nb) return -1;
    } else if (aNum !== bNum) {
      // Numerische Prerelease-Kennungen sind immer kleiner als alphanumerische
      return aNum ? -1 : 1;
    } else if (ia !== ib) {
      return ia > ib ? 1 : -1;
    }
  }

  return 0;
}

/**
 * Liefert das Installations-/Repo-Wurzelverzeichnis relativ zu `dist-electron`.
 * @returns Aufgelöster Pfad drei Ebenen oberhalb des kompilierten Electron-Outputs.
 */
function getRepoRootDir(): string {
  // apps/desktop/dist-electron -> 3 Ebenen nach oben zum Stammverzeichnis
  return path.resolve(__dirname, '../../..');
}

/**
 * Entfernt verwaiste temporäre Update-Ordner und -Skripte früherer Durchläufe aus dem System-Temp-Verzeichnis.
 * Verhindert dauerhafte Ansammlung alter `install.ps1`/`install.sh`-Kopien.
 */
function cleanupOldUpdateArtifacts(): void {
  try {
    const tmp = os.tmpdir();
    // Alle älteren Temp-Einträge mit unserem eindeutigen Update-Prefix bereinigen
    for (const entry of fs.readdirSync(tmp)) {
      if (!entry.startsWith('kontakt-import-update-')) continue;
      fs.rmSync(path.join(tmp, entry), { recursive: true, force: true });
    }
  } catch {
    // Aufräumfehler sind nicht kritisch für den weiteren Update-Vorgang
  }
}

/**
 * Fragt GitHub nach einer neueren Version (für Source-/Installer-Installationen) ab
 * und meldet das Ergebnis über den `emit`-Callback an das Renderer-Fenster (`main.ts` -> `Header.tsx`).
 * @param emit Status-Emitter zum Aktualisieren der UI.
 * @returns Endstatus der Update-Prüfung.
 */
export async function checkForGitHubUpdate(
  emit: (payload: UpdateStatusPayload) => void,
): Promise<UpdateStatusPayload> {
  const currentVersion = getInstalledVersion();
  emit({ status: 'checking', currentVersion });

  try {
    const res = await fetch(`${REMOTE_PKG_URL}?t=${Date.now()}`, {
      cache: 'no-store',
      headers: { Accept: 'application/json' },
      signal: AbortSignal.timeout(10000),
    });
    // HTTP-Fehler explizit abfangen, um eine verständliche Statusmeldung anzuzeigen
    if (!res.ok) {
      throw new Error(`GitHub Update-Prüfung fehlgeschlagen (HTTP ${res.status}).`);
    }
    const remote = (await res.json()) as { version?: string };
    const latest = remote.version?.trim();
    // Fehlende Versionsnummer in der Remote-package.json als Fehler behandeln
    if (!latest) {
      throw new Error('Keine Versionsnummer auf GitHub gefunden.');
    }

    // Nur bei echt höherer SemVer-Version ein Update anbieten
    if (compareSemver(latest, currentVersion) > 0) {
      const payload: UpdateStatusPayload = {
        status: 'available',
        currentVersion,
        version: latest,
        canInstallDirect: true,
      };
      emit(payload);
      return payload;
    }

    const upToDate: UpdateStatusPayload = {
      status: 'up-to-date',
      currentVersion,
      version: currentVersion,
    };
    emit(upToDate);
    return upToDate;
  } catch (err) {
    // Netzwerk-, Timeout- oder JSON-Fehler sauber als Status `'error'` zurückgeben
    const payload: UpdateStatusPayload = {
      status: 'error',
      currentVersion,
      message: err instanceof Error ? err.message : String(err),
    };
    emit(payload);
    return payload;
  }
}

/**
 * Entpackt ein Standard-ZIP-Archiv (Store = 0, Deflate = 8) vollständig synchron in Node.js
 * ohne externe Tools wie `powershell.exe` oder fehleranfällige Stream-Bibliotheken.
 * Schützt gegen Zip-Slip-Pfadausbrüche.
 * @param zipBuf Roher ZIP-Datenpuffer.
 * @param destDir Zielverzeichnis für die entpackten Dateien.
 */
function extractZipBufferToDir(zipBuf: Buffer, destDir: string): void {
  const destResolved = path.resolve(destDir);
  fs.mkdirSync(destResolved, { recursive: true });

  // End-of-Central-Directory-Signatur (0x06054b50) rückwärts am Archivende suchen
  let eocdOffset = -1;
  const minOffset = Math.max(0, zipBuf.length - 65557);
  for (let i = zipBuf.length - 22; i >= minOffset; i--) {
    if (zipBuf.readUInt32LE(i) === 0x06054b50) {
      eocdOffset = i;
      break;
    }
  }
  // Ohne gültige EOCD-Signatur liegt kein intaktes ZIP-Archiv vor
  if (eocdOffset === -1) {
    throw new Error('Heruntergeladenes Update-Archiv ist ungültig (kein ZIP-EOCD gefunden).');
  }

  const totalEntries = zipBuf.readUInt16LE(eocdOffset + 10);
  const centralDirOffset = zipBuf.readUInt32LE(eocdOffset + 16);
  let cursor = centralDirOffset;

  // Jeden Eintrag im Central Directory sequenziell prüfen und sicher entpacken
  for (let idx = 0; idx < totalEntries; idx++) {
    // Central-Directory-Header-Signatur prüfen
    if (cursor + 46 > zipBuf.length || zipBuf.readUInt32LE(cursor) !== 0x02014b50) {
      throw new Error('Beschädigter ZIP-Eintrag im Update-Archiv.');
    }
    const compressionMethod = zipBuf.readUInt16LE(cursor + 10);
    const compressedSize = zipBuf.readUInt32LE(cursor + 20);
    const fileNameLen = zipBuf.readUInt16LE(cursor + 28);
    const extraLen = zipBuf.readUInt16LE(cursor + 30);
    const commentLen = zipBuf.readUInt16LE(cursor + 32);
    const localHeaderOffset = zipBuf.readUInt32LE(cursor + 42);

    const entryName = zipBuf.subarray(cursor + 46, cursor + 46 + fileNameLen).toString('utf8');
    cursor += 46 + fileNameLen + extraLen + commentLen;

    // Verzeichniseinträge und Pfadausbrüche (`..`) sauber behandeln
    const normalizedRel = entryName.replace(/\\/g, '/').replace(/^\/+/, '');
    if (!normalizedRel) continue;
    const targetPath = path.resolve(destResolved, normalizedRel);
    // Zip-Slip-Schutz: Zielpfad muss zwingend innerhalb von `destResolved` liegen
    if (targetPath !== destResolved && !targetPath.startsWith(destResolved + path.sep)) {
      throw new Error(`Unsicherer Dateipfad im Update-Archiv blockiert: ${entryName}`);
    }

    // Reine Ordner-Einträge direkt anlegen
    if (normalizedRel.endsWith('/')) {
      fs.mkdirSync(targetPath, { recursive: true });
      continue;
    }

    // Lokalen Dateikopf prüfen und Nutzdaten extrahieren
    if (
      localHeaderOffset + 30 > zipBuf.length ||
      zipBuf.readUInt32LE(localHeaderOffset) !== 0x04034b50
    ) {
      throw new Error(`Beschädigter lokaler ZIP-Header für ${entryName}.`);
    }
    const localNameLen = zipBuf.readUInt16LE(localHeaderOffset + 26);
    const localExtraLen = zipBuf.readUInt16LE(localHeaderOffset + 28);
    const dataStart = localHeaderOffset + 30 + localNameLen + localExtraLen;
    const compressedData = zipBuf.subarray(dataStart, dataStart + compressedSize);

    let fileData: Buffer;
    // Unterstützte Kompressionsmethoden (0 = Store, 8 = Deflate) dekodieren
    if (compressionMethod === 0) {
      fileData = compressedData;
    } else if (compressionMethod === 8) {
      fileData = zlib.inflateRawSync(compressedData);
    } else {
      throw new Error(`Nicht unterstützte ZIP-Kompression (${compressionMethod}) für ${entryName}.`);
    }

    fs.mkdirSync(path.dirname(targetPath), { recursive: true });
    fs.writeFileSync(targetPath, fileData);
  }
}

/** Verzeichnis- und Dateinamen, die beim In-App-Update im Installationsordner erhalten bleiben müssen. */
const PRESERVED_ROOT_ENTRIES = new Set(['node_modules', '.env', 'runtime', '.git']);

/**
 * Kopiert den entpackten Quellbaum sicher in das bestehende Installationsverzeichnis,
 * ohne `node_modules`, `.env`, portable `runtime` oder `.git` zu überschreiben.
 * @param srcDir Entpacktes Stammverzeichnis aus dem GitHub-ZIP.
 * @param destDir Lokales Installationsverzeichnis von Kontakt-Import.
 * @param isRoot Kennzeichnet die oberste Verzeichnisebene für die Ausschlussliste.
 */
function copyUpdatedSourceTree(srcDir: string, destDir: string, isRoot = true): void {
  fs.mkdirSync(destDir, { recursive: true });
  const entries = fs.readdirSync(srcDir, { withFileTypes: true });
  // Alle Einträge rekursiv übertragen und geschützte Laufzeitordner aussparen
  for (const entry of entries) {
    if (isRoot && PRESERVED_ROOT_ENTRIES.has(entry.name)) {
      continue;
    }
    const srcPath = path.join(srcDir, entry.name);
    const destPath = path.join(destDir, entry.name);
    if (entry.isDirectory()) {
      copyUpdatedSourceTree(srcPath, destPath, false);
    } else if (entry.isFile()) {
      fs.copyFileSync(srcPath, destPath);
    }
  }
}

/**
 * Erstellt einen Fingerabdruck aller Workspace-Abhängigkeiten (`package.json`),
 * um zu erkennen, ob `npm install` vor dem Build tatsächlich erforderlich ist.
 * @param rootDir Basisverzeichnis der Installation.
 * @returns Deterministischer Vergleichs-String über alle `dependencies`/`devDependencies`.
 */
function readDependencySignature(rootDir: string): string {
  const pkgPaths = [
    path.join(rootDir, 'package.json'),
    path.join(rootDir, 'packages', 'shared', 'package.json'),
    path.join(rootDir, 'apps', 'backend', 'package.json'),
    path.join(rootDir, 'apps', 'desktop', 'package.json'),
  ];
  const parts: string[] = [];
  // Abhängigkeitsblöcke aller Pakete einsammeln
  for (const p of pkgPaths) {
    try {
      if (!fs.existsSync(p)) continue;
      const parsed = JSON.parse(fs.readFileSync(p, 'utf8')) as {
        dependencies?: Record<string, string>;
        devDependencies?: Record<string, string>;
      };
      parts.push(JSON.stringify({ d: parsed.dependencies ?? {}, dev: parsed.devDependencies ?? {} }));
    } catch {
      parts.push('err');
    }
  }
  return parts.join('|');
}

/**
 * Führt einen `npm`-Befehl direkt im Installationsverzeichnis aus und nutzt bevorzugt
 * die mitgelieferte portable Node.js-Runtime unter `runtime/node`, ohne PowerShell aufzurufen.
 * @param installDir Installationsverzeichnis von Kontakt-Import.
 * @param args Argumentliste für `npm` (z. B. `['run', 'build']`).
 */
function runNpmCommand(installDir: string, args: string[]): Promise<void> {
  return new Promise((resolve, reject) => {
    const isWin = process.platform === 'win32';
    const portableNodeDir = path.join(installDir, 'runtime', 'node');
    const portableBinDir = isWin ? portableNodeDir : path.join(portableNodeDir, 'bin');
    const portableNpm = isWin
      ? path.join(portableNodeDir, 'npm.cmd')
      : path.join(portableBinDir, 'npm');

    const npmCmd = fs.existsSync(portableNpm) ? portableNpm : isWin ? 'npm.cmd' : 'npm';
    const pathSep = isWin ? ';' : ':';
    const currentPath = process.env.PATH || process.env.Path || '';
    const nextPath = fs.existsSync(portableBinDir)
      ? `${portableBinDir}${pathSep}${currentPath}`
      : currentPath;

    const env: NodeJS.ProcessEnv = {
      ...process.env,
      PATH: nextPath,
      ELECTRON_SKIP_BINARY_DOWNLOAD: '1',
    };
    if (isWin) {
      env.Path = nextPath;
    }

    const child = spawn(npmCmd, args, {
      cwd: installDir,
      env,
      shell: isWin,
      windowsHide: true,
      stdio: ['ignore', 'pipe', 'pipe'],
    });

    const tailChunks: string[] = [];
    // Letzte Log-Ausgaben sammeln, um bei Fehlern eine präzise Diagnose anzeigen zu können
    const recordChunk = (chunk: Buffer) => {
      tailChunks.push(chunk.toString('utf8'));
      if (tailChunks.length > 25) {
        tailChunks.shift();
      }
    };
    child.stdout?.on('data', recordChunk);
    child.stderr?.on('data', recordChunk);

    child.once('error', (err) => {
      reject(new Error(`npm konnte nicht gestartet werden (${err.message}).`));
    });
    child.once('close', (code) => {
      if (code === 0) {
        resolve();
      } else {
        const snippet = tailChunks.join('').trim().slice(-400);
        reject(new Error(`npm ${args.join(' ')} fehlgeschlagen (Code ${code}): ${snippet || 'Unbekannter Fehler'}`));
      }
    });
  });
}

/**
 * Installiert das Update direkt innerhalb der laufenden App (Node.js) mit sichtbarem Fortschritt:
 * 1. Lädt das neueste GitHub-Archiv direkt herunter (ohne PowerShell-Skript).
 * 2. Entpackt und aktualisiert die Programmdateien unter Erhalt von `node_modules` & `.env`.
 * 3. Führt bei geänderten Paketen `npm install` sowie anschließend `npm run build` aus.
 * 4. Startet die App erst nach vollständig erfolgreichem Build sauber neu (`app.relaunch()`).
 * Bei jedem Fehler bleibt die App offen und zeigt eine verständliche Meldung an.
 * @param emit Status-Emitter zum Aktualisieren der UI.
 * @returns Angabe, ob der Update-Vorgang erfolgreich abgeschlossen und der Neustart angestoßen wurde.
 */
export async function installGitHubUpdate(
  emit: (payload: UpdateStatusPayload) => void,
): Promise<{ started: boolean; message?: string }> {
  const currentVersion = getInstalledVersion();

  // Im gepackten Installer übernimmt electron-updater den Neustart samt Paket-Installation
  if (app.isPackaged) {
    emit({ status: 'installing', currentVersion, progress: 90, message: 'Installiere Update...' });
    autoUpdater.quitAndInstall(false, true);
    return { started: true };
  }

  const installDir = getRepoRootDir();

  // Entwickler-Git-Repositories niemals still mit dem Web-Updater überschreiben
  if (fs.existsSync(path.join(installDir, '.git'))) {
    const msg =
      'Entwickler-Git-Repository erkannt (.git). Bitte aktualisiere lokal über "git pull && npm run build".';
    emit({ status: 'error', currentVersion, message: msg });
    return { started: false, message: msg };
  }

  cleanupOldUpdateArtifacts();
  const updateDir = fs.mkdtempSync(path.join(os.tmpdir(), 'kontakt-import-update-'));

  // Gesamten Update-Ablauf absichern, damit Fehler sichtbar gemeldet werden und die App nicht stumm schließt
  try {
    emit({
      status: 'downloading',
      currentVersion,
      progress: 10,
      message: 'Lade neue Version von GitHub herunter...',
    });

    const res = await fetch(`${REPO_ZIP_URL}?t=${Date.now()}`, {
      cache: 'no-store',
      signal: AbortSignal.timeout(60000),
    });
    // HTTP-Fehler beim Archiv-Download sofort abfangen
    if (!res.ok) {
      throw new Error(`GitHub-Download fehlgeschlagen (HTTP ${res.status}).`);
    }

    // Stream stückweise lesen, um den Ladebalken flüssig zwischen 10 % und 45 % zu bewegen
    const totalBytes = Number(res.headers.get('content-length') || 0);
    const chunks: Uint8Array[] = [];
    let receivedBytes = 0;
    if (res.body) {
      const reader = res.body.getReader();
      // Alle Datenblöcke aus dem Response-Stream einsammeln
      while (true) {
        const { done, value } = await reader.read();
        if (done) break;
        if (value) {
          chunks.push(value);
          receivedBytes += value.byteLength;
          const pct = totalBytes > 0
            ? Math.min(45, 10 + Math.round((receivedBytes / totalBytes) * 35))
            : Math.min(40, 15 + Math.round(receivedBytes / 200000));
          emit({
            status: 'downloading',
            currentVersion,
            progress: pct,
            message: `Lade Update herunter (${(receivedBytes / 1024 / 1024).toFixed(1)} MB)...`,
          });
        }
      }
    } else {
      chunks.push(new Uint8Array(await res.arrayBuffer()));
    }

    const zipBuffer = Buffer.concat(chunks);
    emit({
      status: 'installing',
      currentVersion,
      progress: 50,
      message: 'Entpacke neue Programmdateien...',
    });

    const extractRoot = path.join(updateDir, 'src');
    extractZipBufferToDir(zipBuffer, extractRoot);

    // Entpackten Stammordner (`Kontakt-Import-main`) bestimmen
    const topDirs = fs
      .readdirSync(extractRoot, { withFileTypes: true })
      .filter((d) => d.isDirectory());
    const sourceDir = topDirs.length === 1 ? path.join(extractRoot, topDirs[0].name) : extractRoot;

    // Neue Zielversion aus der heruntergeladenen package.json auslesen
    let targetVersion = currentVersion;
    try {
      const newPkg = JSON.parse(fs.readFileSync(path.join(sourceDir, 'package.json'), 'utf8')) as {
        version?: string;
      };
      if (newPkg.version) targetVersion = newPkg.version;
    } catch {
      // Falls nicht lesbar, bisherige Versionsangabe belassen
    }

    const prevDepSig = readDependencySignature(installDir);
    const nextDepSig = readDependencySignature(sourceDir);

    emit({
      status: 'installing',
      currentVersion,
      version: targetVersion,
      progress: 62,
      message: `Aktualisiere auf Version v${targetVersion}...`,
    });
    copyUpdatedSourceTree(sourceDir, installDir, true);

    // Nur bei tatsächlich geänderten Paket-Abhängigkeiten `npm install` ausführen (spart Zeit & Bandbreite)
    if (prevDepSig !== nextDepSig) {
      emit({
        status: 'installing',
        currentVersion,
        version: targetVersion,
        progress: 72,
        message: 'Installiere aktualisierte Programmbibliotheken...',
      });
      await runNpmCommand(installDir, ['install', '--no-audit', '--no-fund']);
    }

    emit({
      status: 'installing',
      currentVersion,
      version: targetVersion,
      progress: 85,
      message: 'Erstelle neue Version (einen kleinen Moment)...',
    });
    await runNpmCommand(installDir, ['run', 'build']);

    // Temporäres Update-Verzeichnis nach erfolgreichem Build sauber aufräumen
    try {
      fs.rmSync(updateDir, { recursive: true, force: true });
    } catch {
      // Aufräumfehler nach erfolgreichem Build ignorieren
    }

    emit({
      status: 'restarting',
      currentVersion,
      version: targetVersion,
      progress: 100,
      message: `Update auf v${targetVersion} fertig! Kontakt-Import startet jetzt neu...`,
    });

    // Erst nach vollständig abgeschlossenem Build neu starten, damit die neue Version garantiert geladen wird
    setTimeout(() => {
      app.relaunch();
      app.exit(0);
    }, 1000);

    return { started: true };
  } catch (err) {
    // Temporären Ordner bei Fehler wieder entfernen und Nutzer klar informieren (App bleibt offen!)
    try {
      fs.rmSync(updateDir, { recursive: true, force: true });
    } catch {
      // Ignorieren
    }
    const detail = err instanceof Error ? err.message : String(err);
    const msg = `Das Update konnte nicht abgeschlossen werden: ${detail}`;
    emit({
      status: 'error',
      currentVersion,
      message: msg,
    });
    return { started: false, message: msg };
  }
}
