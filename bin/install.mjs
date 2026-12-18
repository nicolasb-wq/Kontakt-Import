#!/usr/bin/env node
/**
 * @file install.mjs
 * @description Plattformübergreifender Kern-Installer und Updater für Kontakt-Import (`bin/install.mjs`).
 *
 * Architektur und Zusammenspiel:
 * - Einstiegspunkt sowohl für direkte Aufrufe (`npm start` / `node bin/install.mjs`) als auch für die
 *   Zero-Prerequisite-Wrapper `install.ps1` (Windows) und `install.sh` (macOS/Linux).
 * - Beim In-App-Auto-Update ruft `apps/desktop/electron/updater.ts` (`installGitHubUpdate`) im Hintergrund
 *   `install.ps1` bzw. `install.sh` mit `KI_DESKTOP_SHORTCUT=keep` auf, die wiederum dieses Skript starten.
 *
 * Ablauf in vier Schritten:
 * 1. CLI-Argumente und Zielverzeichnis bestimmen, bestehende Quell-/Build-Artefakte bereinigt aktualisieren
 *    (unter Erhalt von `node_modules`, `.env` und portabler `runtime`).
 * 2. Abhängigkeiten via `npm install` einrichten.
 * 3. Electron-Desktop-Binary prüfen bzw. notfalls per direktem GitHub-Fallback inkl. SHA-256 laden und
 *    alle Workspaces (`@kontakt-import/shared`, `@kontakt-import/backend`, `@kontakt-import/desktop`) bauen.
 * 4. Optional Startmenü-/Desktop-Verknüpfung anlegen und die Desktop-Anwendung entkoppelt starten.
 */

import { spawn, spawnSync } from 'node:child_process';
import crypto from 'node:crypto';
import fs from 'node:fs';
import { createRequire } from 'node:module';
import os from 'node:os';
import path from 'node:path';
import readline from 'node:readline';
import { fileURLToPath } from 'node:url';

// Absoluten Pfad zum Skript und zum Wurzelverzeichnis des Pakets auflösen (unabhängig vom aktuellen CWD)
const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const pkgRoot = path.resolve(__dirname, '..');

/**
 * Parst die übergebenen Kommandozeilen-Parameter für den Installer-Durchlauf.
 *
 * @param {string[]} argv Argumentliste ohne Node- und Skriptpfad (`process.argv.slice(2)`).
 * @returns {{ desktopShortcut: 'yes' | 'no' | 'keep' | null, noLaunch: boolean, skipWinShortcuts: boolean, installDir: string | null }}
 *          Strukturierte Installationsoptionen; `keep` verhindert beim Auto-Update das Wiederanlegen gelöschter Icons,
 *          `skipWinShortcuts` überlässt Schritt [4/4] unter Windows dem bereits laufenden `install.ps1`.
 */
function parseArgs(argv) {
  const opts = {
    desktopShortcut: /** @type {'yes' | 'no' | 'keep' | null} */ (null),
    noLaunch: false,
    skipWinShortcuts: false,
    installDir: /** @type {string | null} */ (null),
  };

  // Alle übergebenen Kommandozeilen-Flags sequenziell auswerten
  for (const arg of argv) {
    // Prüfen, ob der automatische App-Start am Ende der Installation unterdrückt werden soll
    if (arg === '--no-launch') {
      opts.noLaunch = true;
    } else if (arg === '--skip-win-shortcuts') {
      // Wenn install.ps1 selbst läuft, werden Verknüpfungen und App-Start prozessintern ohne Kind-powershell.exe erledigt
      opts.skipWinShortcuts = true;
    } else if (arg.startsWith('--desktop-shortcut=')) {
      const val = arg.split('=')[1]?.trim().toLowerCase();
      // Deutsche und englische Bejahungen einheitlich auf 'yes' abbilden
      if (val === 'yes' || val === 'ja' || val === 'true' || val === '1') {
        opts.desktopShortcut = 'yes';
      } else if (val === 'no' || val === 'nein' || val === 'false' || val === '0') {
        // Explizite Ablehnung von Desktop-Verknüpfungen abbilden
        opts.desktopShortcut = 'no';
      } else if (val === 'keep') {
        // 'keep' wird von updater.ts gesetzt: nur bereits existierende Verknüpfungen aktualisieren
        opts.desktopShortcut = 'keep';
      }
    } else if (arg.startsWith('--install-dir=')) {
      const val = arg.slice('--install-dir='.length).trim();
      // Nur nicht-leere Zielpfade absolut auflösen
      if (val) opts.installDir = path.resolve(val);
    }
  }
  return opts;
}

/**
 * Ermittelt das Standard-Installationsverzeichnis passend zum Betriebssystem,
 * sodass die Installation vollständig ohne Administrator-Rechte im Benutzerprofil läuft.
 *
 * @returns {string} Absoluter Standard-Zielpfad (`%LOCALAPPDATA%\Kontakt-Import` unter Windows, sonst `~/.kontakt-import`).
 */
function getDefaultInstallDir() {
  // Windows nutzt das lokale Benutzer-AppData-Verzeichnis, Unix-Systeme einen versteckten Home-Ordner
  if (process.platform === 'win32') {
    const base = process.env.LOCALAPPDATA || path.join(os.homedir(), 'AppData', 'Local');
    return path.join(base, 'Kontakt-Import');
  }
  return path.join(os.homedir(), '.kontakt-import');
}

/**
 * Stellt dem Benutzer auf einem interaktiven Terminal eine Ja/Nein-Frage.
 * In nicht-interaktiven Umgebungen (z. B. CI oder umgeleitete Pipes) wird sicherheitshalber `true` zurückgegeben.
 *
 * @param {string} question Anzuzeigender Fragetext.
 * @returns {Promise<boolean>} `true` bei Zustimmung (oder leerer Eingabe/nicht-interaktiv), sonst `false`.
 */
function askYesNo(question) {
  // Ohne echtes Terminal darf readline nicht auf Eingaben blockieren
  if (!process.stdin.isTTY) {
    return Promise.resolve(true);
  }
  const rl = readline.createInterface({
    input: process.stdin,
    output: process.stdout,
  });
  return new Promise((resolve) => {
    rl.question(question, (answer) => {
      rl.close();
      const norm = answer.trim().toLowerCase();
      // Leere Enter-Bestätigung sowie j/ja/y/yes gelten als Zustimmung (Default = Ja)
      if (!norm || norm === 'j' || norm === 'ja' || norm === 'y' || norm === 'yes') {
        resolve(true);
      } else {
        resolve(false);
      }
    });
  });
}

// Verzeichnisnamen, die beim Kopieren frischer Quellen niemals übertragen werden dürfen (Abhängigkeiten/Artefakte/Git)
const SKIP_DIRS = new Set(['node_modules', 'dist', 'dist-electron', 'release', '.git', 'coverage']);

/**
 * Kopiert ein Quellverzeichnis rekursiv in das Zielverzeichnis und überspringt dabei
 * Build-Ausgaben, `node_modules` sowie Versionskontroll-Ordner.
 *
 * @param {string} src Absoluter Pfad zum Quellordner.
 * @param {string} dest Absoluter Pfad zum Zielordner.
 */
function copyDirClean(src, dest) {
  fs.mkdirSync(dest, { recursive: true });
  const entries = fs.readdirSync(src, { withFileTypes: true });
  // Alle Einträge des aktuellen Ordners durchgehen und selektiv rekursiv kopieren
  for (const entry of entries) {
    // Generierte/schwere Ordner überspringen, um sauberen Build im Ziel sicherzustellen
    if (SKIP_DIRS.has(entry.name)) continue;
    const srcPath = path.join(src, entry.name);
    const destPath = path.join(dest, entry.name);
    // Unterordner rekursiv verarbeiten, reguläre Dateien direkt kopieren
    if (entry.isDirectory()) {
      copyDirClean(srcPath, destPath);
    } else if (entry.isFile()) {
      fs.copyFileSync(srcPath, destPath);
    }
  }
}

/**
 * Synchronisiert den frischen Quellstand in das Ziel-Installationsverzeichnis.
 * Entfernt vorab veraltete Quell-, Skript- und Build-Verzeichnisse, um umbenannte oder gelöschte
 * Dateien sauber abzuräumen, bewahrt aber zwingend `node_modules`, `.env` und `runtime`.
 *
 * @param {string} sourceRoot Entpacktes Quell- oder Repo-Stammverzeichnis.
 * @param {string} installDir Zielordner der Installation.
 */
function copyProjectFiles(sourceRoot, installDir) {
  // Wenn das Skript bereits direkt aus dem Zielordner gestartet wurde, ist kein Kopieren nötig
  if (path.resolve(sourceRoot) === path.resolve(installDir)) {
    return;
  }

  fs.mkdirSync(installDir, { recursive: true });

  // Veraltete Quell-, Skript- und Build-Verzeichnisse vor dem Kopieren entfernen (node_modules, .env und runtime bleiben erhalten)
  const cleanRelDirs = [
    'bin',
    path.join('packages', 'shared', 'src'),
    path.join('packages', 'shared', 'dist'),
    path.join('apps', 'backend', 'src'),
    path.join('apps', 'backend', 'dist'),
    path.join('apps', 'desktop', 'src'),
    path.join('apps', 'desktop', 'electron'),
    path.join('apps', 'desktop', 'scripts'),
    path.join('apps', 'desktop', 'dist'),
    path.join('apps', 'desktop', 'dist-electron'),
  ];
  // Alle potenziell veralteten Unterordner im Zielverzeichnis bereinigen
  for (const rel of cleanRelDirs) {
    const target = path.join(installDir, rel);
    // Nur löschen, wenn der Pfad aktuell existiert
    if (fs.existsSync(target)) {
      fs.rmSync(target, { recursive: true, force: true });
    }
  }

  const rootFiles = [
    'package.json',
    'package-lock.json',
    'tsconfig.base.json',
    '.env.example',
    'README.md',
    'install.ps1',
    'install.sh',
  ];
  // Zentrale Root-Konfigurationen sowie Installer-Skripte (für künftige Offline-Fallback-Updates) kopieren
  for (const file of rootFiles) {
    const src = path.join(sourceRoot, file);
    // Optionale Root-Dateien nur kopieren, wenn sie in der Quelle vorhanden sind
    if (fs.existsSync(src)) {
      fs.copyFileSync(src, path.join(installDir, file));
    }
  }

  // Unter macOS/Linux sicherstellen, dass install.sh im Zielordner ausführbar bleibt
  if (process.platform !== 'win32') {
    const installedSh = path.join(installDir, 'install.sh');
    // Dateirechte nur anpassen, wenn install.sh existiert
    if (fs.existsSync(installedSh)) {
      // chmod-Versuch absichern, falls das Ziel-Dateisystem keine POSIX-Rechte unterstützt
      try {
        fs.chmodSync(installedSh, 0o755);
      } catch {
        // Berechtigungsfehler beim optionalen chmod nicht als Installationsabbruch werten
      }
    }
  }

  // Alle Workspace-Quellordner sowie `bin` rekursiv in das Zielverzeichnis übertragen
  for (const dir of ['bin', 'packages', 'apps']) {
    const srcDir = path.join(sourceRoot, dir);
    // Ordner nur kopieren, wenn er im Quellpaket existiert
    if (fs.existsSync(srcDir)) {
      copyDirClean(srcDir, path.join(installDir, dir));
    }
  }

  const envTarget = path.join(installDir, '.env');
  const envExample = path.join(installDir, '.env.example');
  // Bei Erstinstallation Standard-.env anlegen, bestehende Nutzerkonfiguration jedoch niemals überschreiben
  if (!fs.existsSync(envTarget) && fs.existsSync(envExample)) {
    fs.copyFileSync(envExample, envTarget);
  }
}

/**
 * Erzeugt eine bereinigte Umgebung für `node`- und `npm`-Kindprozesse.
 * Verhindert, dass gesetzte Variablen wie `NODE_ENV=production` DevDependencies (Vite/TypeScript)
 * überspringen oder `ELECTRON_SKIP_BINARY_DOWNLOAD` den Electron-Download blockiert.
 *
 * @returns {NodeJS.ProcessEnv} Bereinigtes Environment-Objekt mit aktiviertem `npm_config_ignore_scripts=false`.
 */
function buildCleanEnv() {
  const cleanEnv = { ...process.env };
  delete cleanEnv.NODE_ENV;
  delete cleanEnv.ELECTRON_SKIP_BINARY_DOWNLOAD;
  delete cleanEnv.ELECTRON_OVERRIDE_DIST_PATH;
  delete cleanEnv.npm_config_platform;
  delete cleanEnv.npm_config_arch;
  cleanEnv.npm_config_ignore_scripts = 'false';
  return cleanEnv;
}

/**
 * Führt die aktuelle Node.js-Binary synchron mit den angegebenen Argumenten aus und wirft bei Fehlern.
 *
 * @param {string[]} args Kommandozeilen-Argumente für `node`.
 * @param {string} cwd Arbeitsverzeichnis des Kindprozesses.
 * @throws {Error} Wenn der Prozess nicht gestartet werden konnte oder einen Exit-Code ungleich 0 liefert.
 */
function runNodeOrThrow(args, cwd) {
  const res = spawnSync(process.execPath, args, {
    cwd,
    env: buildCleanEnv(),
    stdio: 'inherit',
    shell: false,
  });

  // Startfehler (z. B. fehlende Berechtigung oder ungültige Binary) direkt weiterwerfen
  if (res.error) {
    throw res.error;
  }
  // Jeden Nicht-Null-Exit-Code als klaren Installationsfehler melden
  if (res.status !== 0) {
    throw new Error(`Befehl "node ${args.join(' ')}" fehlgeschlagen (Exit-Code ${res.status}).`);
  }
}

/**
 * Sucht nach der gebündelten `npm-cli.js` relativ zum aktuell laufenden Node.js-Binary.
 * Dadurch funktioniert `npm` auch dann zuverlässig, wenn die portable Runtime aus `runtime/node`
 * noch nicht systemweit im PATH liegt.
 *
 * @returns {string | null} Absoluter Pfad zu `npm-cli.js` oder `null` als Fallback auf System-`npm`.
 */
function findNpmCli() {
  const nodeDir = path.dirname(process.execPath);
  const candidates = [
    path.join(nodeDir, 'node_modules', 'npm', 'bin', 'npm-cli.js'),
    path.join(nodeDir, '..', 'lib', 'node_modules', 'npm', 'bin', 'npm-cli.js'),
  ];
  // Ersten existierenden Windows- oder POSIX-Pfad zur gebündelten npm-CLI zurückgeben
  return candidates.find((p) => fs.existsSync(p)) || null;
}

/**
 * Führt einen `npm`-Befehl im Installationsverzeichnis aus; bevorzugt direkten Node-Aufruf von `npm-cli.js`,
 * um Windows-Shell-Quoting-Probleme (`npm.cmd`) zu vermeiden.
 *
 * @param {string[]} args Argumentliste für `npm` (z. B. `['install', ...]`).
 * @param {string} cwd Ziel-Arbeitsverzeichnis.
 * @throws {Error} Wenn der `npm`-Aufruf fehlschlägt.
 */
function runNpmOrThrow(args, cwd) {
  const npmCli = findNpmCli();
  // Falls `npm-cli.js` direkt gefunden wurde, ohne Shell-Umweg über Node ausführen
  if (npmCli) {
    runNodeOrThrow([npmCli, ...args], cwd);
    return;
  }

  const command = process.platform === 'win32' ? 'npm.cmd' : 'npm';
  const res = spawnSync(command, args, {
    cwd,
    env: buildCleanEnv(),
    stdio: 'inherit',
    shell: process.platform === 'win32',
  });

  // Prozessstartfehler sofort weiterreichen
  if (res.error) {
    throw res.error;
  }
  // Fehlerhafte npm-Beendigung mit Exit-Code melden
  if (res.status !== 0) {
    throw new Error(`Befehl "${command} ${args.join(' ')}" fehlgeschlagen (Exit-Code ${res.status}).`);
  }
}

/**
 * Gibt den relativen Pfad zur Electron-Programmdatei innerhalb von `node_modules/electron/dist`
 * passend zur aktuellen Plattform zurück.
 *
 * @returns {string} Relativer Pfad (z. B. `electron.exe` oder `Electron.app/Contents/MacOS/Electron`).
 */
function getElectronPlatformExecutable() {
  // Dateinamen und Bundle-Struktur unterscheiden sich je nach Zielbetriebssystem
  switch (process.platform) {
    // Windows-Executable im Root von electron/dist
    case 'win32':
      return 'electron.exe';
    // macOS-Binary innerhalb des .app-Bundles
    case 'darwin':
      return 'Electron.app/Contents/MacOS/Electron';
    // Linux und sonstige POSIX-Plattformen
    default:
      return 'electron';
  }
}

/**
 * Lädt die passende Electron-ZIP-Datei direkt von GitHub Releases herunter, verifiziert wenn vorhanden
 * deren SHA-256-Prüfsumme gegen `checksums.json` und entpackt sie nach `electron/dist`.
 * Wichtig als Ausfallsicherheit, falls das reguläre `electron/install.js`-Postinstall-Skript
 * durch Proxy-, Firewall- oder Antiviren-Regeln blockiert wurde.
 *
 * @param {string} electronDir Absoluter Pfad zum installierten `node_modules/electron`-Ordner.
 * @returns {Promise<void>}
 */
async function downloadElectronBinaryDirectly(electronDir) {
  const pkgPath = path.join(electronDir, 'package.json');
  const pkg = JSON.parse(fs.readFileSync(pkgPath, 'utf8'));
  const version = String(pkg.version || '').replace(/^v/, '').trim();
  // Ohne exakte Versionsangabe aus package.json kann kein passendes Release-Archiv bestimmt werden
  if (!version) {
    throw new Error('Electron-Version konnte nicht aus package.json gelesen werden.');
  }

  const zipName = `electron-v${version}-${process.platform}-${process.arch}.zip`;
  const url = `https://github.com/electron/electron/releases/download/v${version}/${zipName}`;

  let expectedHash = null;
  const checksumsPath = path.join(electronDir, 'checksums.json');
  // Falls das Electron-Paket eine lokale Checksummendatei mitliefert, erwarteten Hash auslesen
  if (fs.existsSync(checksumsPath)) {
    // JSON-Parsing der optionalen Prüfsummendatei absichern
    try {
      const checksums = JSON.parse(fs.readFileSync(checksumsPath, 'utf8'));
      // Nur gültige String-Hashes übernehmen
      if (typeof checksums?.[zipName] === 'string') {
        expectedHash = checksums[zipName].trim().toLowerCase();
      }
    } catch {
      // Beschädigte oder fehlende checksums.json blockiert den Fallback nicht zwingend
    }
  }

  const tempZip = path.join(os.tmpdir(), `electron-fallback-${process.pid}-${Date.now()}.zip`);
  console.log(`[Kontakt-Import] Direkter Fallback-Download für Desktop-Runtime (${zipName})...`);

  // Sicherstellen, dass das temporäre ZIP-Archiv im Erfolgs- wie Fehlerfall wieder gelöscht wird
  try {
    const res = await fetch(url, { redirect: 'follow' });
    // HTTP-Fehlercodes beim GitHub-Release-Download sofort abfangen
    if (!res.ok) {
      throw new Error(`Download fehlgeschlagen (${url} -> HTTP ${res.status}).`);
    }

    const reader = res.body?.getReader();
    // Stream-Reader wird für speicherschonendes Schreiben und paralleles Hashing benötigt
    if (!reader) {
      throw new Error('Leerer Antwort-Stream beim Electron-Download.');
    }

    const hash = crypto.createHash('sha256');
    const fd = fs.openSync(tempZip, 'w');
    // Dateideskriptor nach dem Streamen unabhängig von Fehlern sicher schließen
    try {
      // Antwort-Chunks fortlaufend in Datei schreiben und gleichzeitig für SHA-256 hashen
      while (true) {
        const { done, value } = await reader.read();
        // Streamende erreicht
        if (done) break;
        const chunk = Buffer.from(value);
        hash.update(chunk);
        fs.writeSync(fd, chunk);
      }
    } finally {
      fs.closeSync(fd);
    }

    const actualHash = hash.digest('hex').toLowerCase();
    // Manipulierte oder abgebrochene Downloads anhand der SHA-256-Prüfsumme verwerfen
    if (expectedHash && actualHash !== expectedHash) {
      throw new Error(`SHA-256 Prüfsumme für ${zipName} stimmt nicht überein (${actualHash} != ${expectedHash}).`);
    }

    const distDir = path.join(electronDir, 'dist');
    // Eventuelle Teilreste vorheriger Entpack-Versuche vor Neuaufbau löschen
    if (fs.existsSync(distDir)) {
      fs.rmSync(distDir, { recursive: true, force: true });
    }
    fs.mkdirSync(distDir, { recursive: true });

    // Plattformgerecht entpacken, damit Dateirechte und macOS-App-Symlinks intakt bleiben
    if (process.platform === 'win32') {
      const absDistDir = path.resolve(distDir);
      let extracted = false;
      const req = createRequire(path.join(electronDir, 'package.json'));

      // 1. Primär reines Node.js (`extract-zip`, direkte Abhängigkeit von electron) nutzen — 0 powershell.exe-Aufrufe
      try {
        const extractZip = req('extract-zip');
        await extractZip(tempZip, { dir: absDistDir });
        extracted = true;
      } catch (err) {
        console.warn(
          '[Kontakt-Import] Hinweis: Node-Entpacken fehlgeschlagen, versuche Windows tar.exe:',
          err instanceof Error ? err.message : err,
        );
      }

      // 2. Fallback 1: Windows-Bordmittel `tar.exe` (ab Windows 10 1803 / Windows 11 enthalten) ohne PowerShell
      if (!extracted) {
        const tarEx = spawnSync('tar.exe', ['-xf', tempZip, '-C', absDistDir], {
          stdio: ['ignore', 'pipe', 'pipe'],
        });
        // Erfolg nur akzeptieren, wenn tar.exe ohne Startfehler und mit Exit-Code 0 beendet wurde
        if (!tarEx.error && tarEx.status === 0) {
          extracted = true;
        }
      }

      // 3. Fallback 2: PowerShell-ZipFile ohne `-ExecutionPolicy Bypass` (nur nötig, falls beide oberen Wege scheitern)
      if (!extracted) {
        const ex = spawnSync(
          'powershell.exe',
          [
            '-NoProfile',
            '-NonInteractive',
            '-WindowStyle',
            'Hidden',
            '-Command',
            'Add-Type -AssemblyName System.IO.Compression.FileSystem; [System.IO.Compression.ZipFile]::ExtractToDirectory($env:KI_ZIP, $env:KI_DEST)',
          ],
          {
            env: { ...buildCleanEnv(), KI_ZIP: tempZip, KI_DEST: absDistDir },
            stdio: ['ignore', 'pipe', 'pipe'],
          },
        );
        // Entpackfehler unter Windows inklusive Start- oder PowerShell-Fehlermeldung melden
        if (ex.error || ex.status !== 0) {
          const detail = ex.error ? ex.error.message : String(ex.stderr || ex.stdout || '');
          throw new Error(`Entpacken von ${zipName} fehlgeschlagen: ${detail}`);
        }
      }
    } else if (process.platform === 'darwin') {
      const ex = spawnSync('ditto', ['-xk', tempZip, distDir], { stdio: 'inherit' });
      // macOS benötigt `ditto`, um Framework-Symlinks innerhalb von Electron.app korrekt zu erhalten
      if (ex.status !== 0) {
        throw new Error(`Entpacken von ${zipName} mit ditto fehlgeschlagen.`);
      }
    } else {
      const ex = spawnSync('unzip', ['-oq', tempZip, '-d', distDir], { stdio: 'inherit' });
      // Falls `unzip` auf minimalen Linux-Systemen fehlt, auf das relativ zu electron aufgelöste `extract-zip` ausweichen
      if (ex.error || ex.status !== 0) {
        const req = createRequire(path.join(electronDir, 'package.json'));
        const extractZip = req('extract-zip');
        await extractZip(tempZip, { dir: path.resolve(distDir) });
      }
    }

    const platformRel = getElectronPlatformExecutable();
    fs.writeFileSync(path.join(electronDir, 'path.txt'), platformRel, 'utf8');

    const fullBin = path.join(distDir, ...platformRel.split('/'));
    // Auf Unix-Systemen sicherstellen, dass die entpackte Electron-Binary ausführbar ist
    if (process.platform !== 'win32' && fs.existsSync(fullBin)) {
      fs.chmodSync(fullBin, 0o755);
    }
  } finally {
    // Temporäre ZIP-Datei stets aufräumen
    if (fs.existsSync(tempZip)) {
      fs.rmSync(tempZip, { force: true });
    }
  }
}

/**
 * Stellt sicher, dass das Electron-Desktop-Binary vorhanden und startbereit ist, und gibt dessen
 * absoluten Pfad zurück. Nutzt mehrstufige Fallbacks (`path.txt` -> `electron/install.js` -> Direkt-Download).
 *
 * @param {string} installDir Installations-Wurzelverzeichnis.
 * @returns {Promise<string>} Absoluter Pfad zur ausführbaren Electron-Binary.
 */
async function resolveElectronBinary(installDir) {
  const candidates = [
    path.join(installDir, 'node_modules', 'electron'),
    path.join(installDir, 'apps', 'desktop', 'node_modules', 'electron'),
  ];

  // Sowohl Workspace-Hoisting im Root als auch lokale Installation unter apps/desktop prüfen
  const electronDir = candidates.find((dir) => fs.existsSync(path.join(dir, 'package.json')));
  // Ohne installiertes `electron`-npm-Paket kann keine Desktop-Runtime aufgelöst werden
  if (!electronDir) {
    throw new Error('Electron-Paket wurde nach npm install nicht gefunden.');
  }

  const pathTxt = path.join(electronDir, 'path.txt');
  const installScript = path.join(electronDir, 'install.js');
  const platformRel = getElectronPlatformExecutable();

  // Hilfsfunktion: prüft zuerst `path.txt`, ansonsten den erwarteten Standardpfad unter `dist`
  const readBin = () => {
    // Existierende `path.txt`-Referenz auf gültige Binary prüfen
    if (fs.existsSync(pathTxt)) {
      const rel = fs.readFileSync(pathTxt, 'utf8').trim();
      // Relativen Pfad plattformneutral auflösen und Existenz prüfen
      if (rel) {
        const full = path.join(electronDir, 'dist', ...rel.split(/[\\/]/));
        // Treffer nur zurückgeben, wenn die Binary tatsächlich vorhanden ist
        if (fs.existsSync(full)) return full;
      }
    }
    const defaultFull = path.join(electronDir, 'dist', ...platformRel.split('/'));
    // Falls `dist` bereits entpackt wurde, `path.txt` konsistent nachpflegen
    if (fs.existsSync(defaultFull)) {
      fs.writeFileSync(pathTxt, platformRel, 'utf8');
      return defaultFull;
    }
    return null;
  };

  let binPath = readBin();
  // Falls die Binary nach npm install noch fehlt, zuerst offizielles electron/install.js anstoßen
  if (!binPath && fs.existsSync(installScript)) {
    console.log('\n[Kontakt-Import] Lade Desktop-Runtime (Electron) herunter...');
    // Fehlgeschlagener Standard-Installer soll nicht hart abbrechen, sondern den direkten Fallback auslösen
    try {
      runNodeOrThrow([installScript], electronDir);
    } catch (err) {
      console.warn(
        '[Kontakt-Import] Hinweis: Standard-Electron-Installer fehlgeschlagen, starte direkten Fallback:',
        err instanceof Error ? err.message : err,
      );
    }
    binPath = readBin();
  }

  // Wenn das offizielle install.js gescheitert ist, direkt von GitHub Releases nachladen
  if (!binPath) {
    await downloadElectronBinaryDirectly(electronDir);
    binPath = readBin();
  }

  // Endgültige Prüfung inkl. Hinweis auf mögliche Blockierung durch Sicherheitssoftware
  if (!binPath) {
    const hasPathTxt = fs.existsSync(pathTxt);
    const hasDist = fs.existsSync(path.join(electronDir, 'dist'));
    throw new Error(
      `Electron-Binary konnte nicht aufgelöst werden (Pfad: ${electronDir}, path.txt=${hasPathTxt}, dist=${hasDist}). ` +
        'Falls auf dem System ein Virenscanner / Windows Defender aktiv ist, prüfe bitte ob electron.exe blockiert wurde.',
    );
  }
  return binPath;
}

/**
 * Erstellt plattformspezifische Programmverknüpfungen bzw. Starter (Windows Startmenü & `.lnk`,
 * macOS `.app`-Bundle, Linux `.desktop`-Datei).
 * Beachtet dabei zwingend den `mode` (`'yes'`, `'no'`, `'keep'`), damit stille Updates keine vom
 * Benutzer bewusst entfernten Desktop-Icons neu anlegen.
 *
 * @param {string} installDir Installations-Wurzelverzeichnis.
 * @param {string} electronBin Absoluter Pfad zur Electron-Binary.
 * @param {string} pkgVersion Aktuelle Paketversion für das macOS-Bundle (`Info.plist`).
 * @param {'yes' | 'no' | 'keep'} mode Gewünschtes Verhalten für das Desktop-Symbol.
 * @returns {boolean} `true`, wenn ein Desktop-Button erstellt/aktualisiert wurde, sonst `false`.
 */
function createDesktopShortcut(installDir, electronBin, pkgVersion, mode) {
  const desktopAppDir = path.join(installDir, 'apps', 'desktop');

  // Windows: Startmenü-Verknüpfung stets aktualisieren, Desktop-Shortcut abhängig von KI_SHORTCUT_MODE
  if (process.platform === 'win32') {
    const icoPath = path.join(desktopAppDir, 'build', 'icon.ico');
    const psScript = [
      '$ErrorActionPreference = "Stop"',
      '$shell = New-Object -ComObject WScript.Shell',
      '$programs = [Environment]::GetFolderPath("Programs")',
      'if ($programs) {',
      '  $startLnk = Join-Path $programs "Kontakt-Import.lnk"',
      '  $scStart = $shell.CreateShortcut($startLnk)',
      '  $scStart.TargetPath = $env:KI_TARGET',
      '  $scStart.Arguments = $env:KI_ARGS',
      '  $scStart.WorkingDirectory = $env:KI_WORKDIR',
      '  $scStart.Description = "Kontakt-Import — Outlook Kontakte in einem Klick"',
      '  if (Test-Path -LiteralPath $env:KI_ICON) { $scStart.IconLocation = $env:KI_ICON }',
      '  $scStart.Save()',
      '}',
      '$desktop = [Environment]::GetFolderPath("Desktop")',
      '$lnkPath = Join-Path $desktop "Kontakt-Import.lnk"',
      '$shouldDesktop = ($env:KI_SHORTCUT_MODE -eq "yes") -or (($env:KI_SHORTCUT_MODE -eq "keep") -and (Test-Path -LiteralPath $lnkPath))',
      'if ($shouldDesktop) {',
      '  $shortcut = $shell.CreateShortcut($lnkPath)',
      '  $shortcut.TargetPath = $env:KI_TARGET',
      '  $shortcut.Arguments = $env:KI_ARGS',
      '  $shortcut.WorkingDirectory = $env:KI_WORKDIR',
      '  $shortcut.Description = "Kontakt-Import — Outlook Kontakte in einem Klick"',
      '  if (Test-Path -LiteralPath $env:KI_ICON) { $shortcut.IconLocation = $env:KI_ICON }',
      '  $shortcut.Save()',
      '  Write-Output "DESKTOP_CREATED"',
      '}',
    ].join('; ');

    // Parameter über Umgebungsvariablen übergeben, um PowerShell-Injection/Quoting-Fehler mit Pfaden auszuschließen
    const psArgs = ['-NoProfile', '-NonInteractive', '-WindowStyle', 'Hidden', '-Command', psScript];
    const psOptions = {
      env: {
        ...process.env,
        KI_TARGET: electronBin,
        KI_ARGS: `"${desktopAppDir}"`,
        KI_WORKDIR: desktopAppDir,
        KI_ICON: icoPath,
        KI_SHORTCUT_MODE: mode,
      },
      stdio: /** @type {['ignore', 'pipe', 'pipe']} */ (['ignore', 'pipe', 'pipe']),
    };
    let res = spawnSync('powershell.exe', psArgs, psOptions);
    // Falls powershell.exe blockiert oder nicht verfügbar ist, PowerShell 7 (`pwsh.exe`) als Fallback versuchen
    if (res.error || res.status !== 0) {
      res = spawnSync('pwsh.exe', psArgs, psOptions);
    }
    // Fehlgeschlagene Shortcut-Erstellung lediglich als Warnung protokollieren, nicht als Installationsabbruch
    if (res.error || res.status !== 0) {
      console.warn('Hinweis: Verknüpfung konnte nicht automatisch erstellt werden.');
      return false;
    }
    return String(res.stdout || '').includes('DESKTOP_CREATED');
  }

  // macOS: minimales .app-Bundle auf dem Schreibtisch erzeugen, sofern gewünscht oder bereits vorhanden
  if (process.platform === 'darwin') {
    const appBundle = path.join(os.homedir(), 'Desktop', 'Kontakt-Import.app');
    const shouldCreate = mode === 'yes' || (mode === 'keep' && fs.existsSync(appBundle));
    // Abbrechen, falls kein Desktop-Bundle erzeugt oder beibehalten werden soll
    if (!shouldCreate) return false;

    const contentsDir = path.join(appBundle, 'Contents');
    const macOsDir = path.join(contentsDir, 'MacOS');
    fs.mkdirSync(macOsDir, { recursive: true });

    const plist = `<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
  <key>CFBundleExecutable</key>
  <string>Kontakt-Import</string>
  <key>CFBundleIdentifier</key>
  <string>de.kontaktimport.desktop</string>
  <key>CFBundleName</key>
  <string>Kontakt-Import</string>
  <key>CFBundlePackageType</key>
  <string>APPL</string>
  <key>CFBundleVersion</key>
  <string>${pkgVersion}</string>
</dict>
</plist>
`;
    fs.writeFileSync(path.join(contentsDir, 'Info.plist'), plist, 'utf8');

    const launcherPath = path.join(macOsDir, 'Kontakt-Import');
    // exec ersetzt den Launcher-Prozess direkt durch Electron (sauberes Dock-/LaunchServices-Tracking unter macOS)
    const launcher = `#!/bin/bash\nexec "${electronBin}" "${desktopAppDir}"\n`;
    fs.writeFileSync(launcherPath, launcher, 'utf8');
    fs.chmodSync(launcherPath, 0o755);
    return true;
  }

  // Linux: XDG-.desktop-Datei im Benutzer-Desktopordner ablegen
  const desktopDir = path.join(os.homedir(), 'Desktop');
  // Nur anlegen, wenn auf dem System tatsächlich ein Desktop-Verzeichnis existiert
  if (fs.existsSync(desktopDir)) {
    const desktopFile = path.join(desktopDir, 'Kontakt-Import.desktop');
    const shouldCreate = mode === 'yes' || (mode === 'keep' && fs.existsSync(desktopFile));
    // Bei Ablehnung oder nicht vorhandenem Bestand bei 'keep' überspringen
    if (!shouldCreate) return false;

    const iconPath = path.join(desktopAppDir, 'build', 'icon.png');
    const content = [
      '[Desktop Entry]',
      'Type=Application',
      'Name=Kontakt-Import',
      'Comment=Outlook Kontakte in einem Klick speichern',
      `Exec="${electronBin}" "${desktopAppDir}"`,
      `Icon=${iconPath}`,
      'Terminal=false',
      'Categories=Office;',
      '',
    ].join('\n');
    fs.writeFileSync(desktopFile, content, 'utf8');
    fs.chmodSync(desktopFile, 0o755);
    return true;
  }
  return false;
}

/**
 * Startet die fertige Electron-Desktop-App vollständig entkoppelt (`detached` + `unref`),
 * sodass das Terminal- bzw. Installer-Skript direkt danach beenden kann.
 *
 * @param {string} installDir Installations-Wurzelverzeichnis.
 * @param {string} electronBin Absoluter Pfad zur Electron-Binary.
 */
function launchDesktopApp(installDir, electronBin) {
  const desktopAppDir = path.join(installDir, 'apps', 'desktop');
  const child = spawn(electronBin, [desktopAppDir], {
    cwd: desktopAppDir,
    detached: true,
    stdio: 'ignore',
  });
  child.unref();
}

/**
 * Hauptablauf des plattformübergreifenden Installers:
 * Prüft Node.js >= 20, kopiert Quelldateien sauber, installiert Pakete, baut alle Workspaces,
 * erstellt gewünschte Verknüpfungen und startet optional Kontakt-Import.
 */
async function main() {
  const majorNode = Number(process.versions.node.split('.')[0]);
  // Node.js < 20 abfangen (für native fetch, moderne TS/Vite-Toolchains und Electron-Build erforderlich)
  if (Number.isNaN(majorNode) || majorNode < 20) {
    console.error(
      `Node.js 20+ wird benötigt (gefunden: v${process.versions.node}).\n` +
        'Nutze den automatischen Installer ohne Voraussetzungen:\n' +
        '  Windows (PowerShell): irm https://raw.githubusercontent.com/nicolasb-wq/Kontakt-Import/main/install.ps1 | iex\n' +
        '  macOS/Linux: curl -fsSL https://raw.githubusercontent.com/nicolasb-wq/Kontakt-Import/main/install.sh | bash',
    );
    process.exit(1);
  }

  const opts = parseArgs(process.argv.slice(2));
  const installDir = opts.installDir || getDefaultInstallDir();
  let pkgVersion = '1.2.4';
  // Aktuelle App-Version für Banner und macOS-Info.plist aus package.json lesen
  try {
    const rawPkg = JSON.parse(fs.readFileSync(path.join(pkgRoot, 'package.json'), 'utf8'));
    // Gefundene Version als String übernehmen
    if (rawPkg?.version) pkgVersion = String(rawPkg.version);
  } catch {
    // Fallback auf Standardversion, falls package.json wider Erwarten nicht lesbar ist
  }

  console.log('');
  console.log('====================================================');
  console.log(`  Kontakt-Import v${pkgVersion} — Universelle Installation`);
  console.log('====================================================');
  console.log(`Zielordner: ${installDir}`);
  console.log('');

  // Wenn kein Shortcut-Modus übergeben wurde, interaktiv einmalig nach dem Desktop-Button fragen
  const shortcutMode =
    opts.desktopShortcut !== null
      ? opts.desktopShortcut
      : (await askYesNo('Soll ein Desktop-Button erstellt werden? (Ja / Nein) [Ja]: '))
        ? 'yes'
        : 'no';

  console.log('\n[1/4] Kopiere Kontakt-Import in den Programmordner...');
  copyProjectFiles(pkgRoot, installDir);

  console.log('[2/4] Installiere Abhängigkeiten (dies kann einen Moment dauern)...');
  runNpmOrThrow(['install', '--no-audit', '--no-fund', '--include=optional'], installDir);

  console.log('[3/4] Prüfe Desktop-Runtime & baue Anwendung...');
  const electronBin = await resolveElectronBinary(installDir);
  runNpmOrThrow(['run', 'build'], installDir);

  // Wenn `install.ps1` diesen Installer aufruft, übernimmt PowerShell Schritt [4/4] direkt prozessintern ohne Kind-powershell.exe
  if (process.platform === 'win32' && opts.skipWinShortcuts) {
    return;
  }

  console.log('[4/4] Schließe Einrichtung ab...');
  const createdDesktop = createDesktopShortcut(installDir, electronBin, pkgVersion, shortcutMode);
  // Status der Desktop-Verknüpfung passend zur Benutzerentscheidung protokollieren
  if (createdDesktop) {
    console.log('✓ Desktop-Button „Kontakt-Import“ erstellt.');
  } else if (shortcutMode === 'no') {
    console.log('• Kein Desktop-Button erstellt.');
  }

  // Anwendung direkt starten, sofern `--no-launch` nicht ausdrücklich gesetzt wurde
  if (!opts.noLaunch) {
    console.log('✓ Starte Kontakt-Import...');
    launchDesktopApp(installDir, electronBin);
  }

  console.log('\nFertig! Kontakt-Import ist einsatzbereit.\n');
}

// Unbehandelte Fehler im Hauptablauf sauber protokollieren und mit Exit-Code 1 beenden
main().catch((err) => {
  console.error('\nFehler bei der Installation:', err instanceof Error ? err.message : err);
  process.exit(1);
});
