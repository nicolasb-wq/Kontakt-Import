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

/** Basis-URL zum Raw-Inhalt des offiziellen GitHub-Repositories (Branch `main`). */
const REPO_RAW_BASE = 'https://raw.githubusercontent.com/nicolasb-wq/Kontakt-Import/main';
/** URL zur zentralen Root-`package.json`, aus der die aktuell veröffentlichte Versionsnummer gelesen wird. */
const REMOTE_PKG_URL = `${REPO_RAW_BASE}/package.json`;

/**
 * Status-Payload für die Fortschritts- und Schaltflächensteuerung im Header (`Header.tsx` über `App.tsx`).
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
  /** Zeigt der UI an, ob ein Klick direkt installiert werden kann (Source-Updater bzw. fertig geladenes Paket). */
  canInstallDirect?: boolean;
}

/**
 * Liest die aktuell installierte App-Version aus den lokalen `package.json`-Kandidaten.
 * Wichtig, weil im Entwicklungs- und Monorepo-Modus `app.getVersion()` oft nur die Electron-Version liefert.
 * @returns Installierte Versionszeichenkette (Fallback auf `app.getVersion()` bzw. `'1.2.5'`).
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
  return app.getVersion() || '1.2.5';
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
 * Startet die Update-Installation entweder per `electron-updater` (gepackte App) oder
 * über das plattformspezifische Installationsskript (`install.ps1` / `install.sh`) in einem isolierten Temp-Unterordner.
 * Schützt lokale `.git`-Entwickler-Checkouts vor versehentlichem Überschreiben ungesicherter Änderungen.
 * @param emit Status-Emitter zum Aktualisieren der UI.
 * @returns Angabe, ob der Update-Vorgang erfolgreich angestoßen wurde.
 */
export async function installGitHubUpdate(
  emit: (payload: UpdateStatusPayload) => void,
): Promise<{ started: boolean; message?: string }> {
  const currentVersion = getInstalledVersion();

  // Im gepackten Installer übernimmt electron-updater den Neustart samt Paket-Installation
  if (app.isPackaged) {
    emit({ status: 'installing', currentVersion });
    autoUpdater.quitAndInstall(false, true);
    return { started: true };
  }

  const installDir = getRepoRootDir();

  // Entwickler-Git-Repositories niemals still mit dem Web-Installer überschreiben
  if (fs.existsSync(path.join(installDir, '.git'))) {
    const msg =
      'Entwickler-Git-Repository erkannt (.git). Bitte aktualisiere lokal über "git pull && npm run build" statt über den Auto-Installer.';
    emit({
      status: 'error',
      currentVersion,
      message: msg,
    });
    return { started: false, message: msg };
  }

  const isWin = process.platform === 'win32';
  const scriptName = isWin ? 'install.ps1' : 'install.sh';

  emit({
    status: 'downloading',
    currentVersion,
    message: 'Bereite Update-Paket von GitHub vor...',
  });

  let scriptContent = '';
  // Aktuelles Installationsskript von GitHub laden (bei Offline-Zustand unten Fallback auf lokale Kopie)
  try {
    const res = await fetch(`${REPO_RAW_BASE}/${scriptName}?t=${Date.now()}`, {
      cache: 'no-store',
      signal: AbortSignal.timeout(15000),
    });
    if (res.ok) {
      scriptContent = await res.text();
    }
  } catch {
    // Fallback auf lokale Skriptkopie im Installationsordner
  }

  // Falls GitHub nicht erreichbar war oder leer antwortete, lokale Installer-Kopie aus dem Installationsordner nutzen
  if (!scriptContent) {
    const localScript = path.join(installDir, scriptName);
    if (fs.existsSync(localScript)) {
      scriptContent = fs.readFileSync(localScript, 'utf8');
    }
  }

  // Ohne verfügbares Update-Skript Vorgang kontrolliert mit Fehlermeldung abbrechen
  if (!scriptContent) {
    const payload: UpdateStatusPayload = {
      status: 'error',
      currentVersion,
      message: 'Updater-Skript konnte nicht von GitHub geladen werden.',
    };
    emit(payload);
    return { started: false, message: payload.message };
  }

  // Alte Temp-Reste bereinigen und Skript in eigenem Update-Ordner ablegen
  cleanupOldUpdateArtifacts();
  const updateDir = fs.mkdtempSync(path.join(os.tmpdir(), 'kontakt-import-update-'));
  const tempScript = path.join(updateDir, scriptName);

  // Für Windows PowerShell 5.1 als reines ASCII schreiben, unter macOS/Linux UTF-8 + Ausführungsrecht setzen
  fs.writeFileSync(tempScript, scriptContent, isWin ? 'ascii' : 'utf8');
  if (!isWin) {
    fs.chmodSync(tempScript, 0o755);
  }

  emit({
    status: 'restarting',
    currentVersion,
    message: 'Update wird im Hintergrund installiert — Kontakt-Import startet gleich automatisch neu...',
  });

  const childEnv: NodeJS.ProcessEnv = {
    ...process.env,
    KI_INSTALL_DIR: installDir,
    KI_DESKTOP_SHORTCUT: 'keep',
    KI_NO_LAUNCH: '0',
    KI_WAIT_PID: String(process.pid),
    KI_SELF_DELETE: '1',
    KI_CLEANUP_DIR: updateDir,
  };

  /**
   * Startet den entkoppelten Updater-Kindprozess und wartet kurz auf das `'spawn'`- bzw. `'error'`-Ereignis,
   * damit Startfehler wie `EACCES` (blockierte `powershell.exe`) sauber abgefangen werden können,
   * bevor die laufende App beendet wird.
   * @param command Auszuführende Shell/Binary (z. B. `powershell.exe`, `pwsh.exe` oder `/bin/bash`).
   * @param args Kommandozeilen-Argumente für den Kindprozess.
   * @param env Umgebungsvariablen für das Update-Skript.
   */
  const spawnDetachedChecked = (
    command: string,
    args: string[],
    env: NodeJS.ProcessEnv,
  ): Promise<void> =>
    new Promise((resolve, reject) => {
      const child = spawn(command, args, {
        cwd: os.tmpdir(),
        env,
        detached: true,
        windowsHide: true,
        shell: false,
        stdio: 'ignore',
      });
      // Nach erfolgreichem Prozessstart etwaige spätere Fehler abfangen, entkoppeln und auflösen
      child.once('spawn', () => {
        child.on('error', () => {
          // Entkoppelte Fehler nach dem Start dürfen den Elternprozess kurz vor dem Beenden nicht mehr stören
        });
        child.unref();
        resolve();
      });
      // Startfehler wie ENOENT oder EACCES direkt an den Aufrufer zurückgeben
      child.once('error', (err) => {
        reject(err);
      });
    });

  // Abgekoppelten (detached) Kindprozess starten und Startfehler vor app.exit(0) abfangen
  try {
    // Unter Windows primär powershell.exe nutzen und bei Blockierung/Fehlen auf pwsh.exe ausweichen
    if (isWin) {
      const winArgs = [
        '-NoProfile',
        '-ExecutionPolicy',
        'Bypass',
        '-WindowStyle',
        'Hidden',
        '-File',
        tempScript,
      ];
      try {
        await spawnDetachedChecked('powershell.exe', winArgs, childEnv);
      } catch {
        // Fallback auf PowerShell 7 (`pwsh.exe`), falls `powershell.exe` durch Sicherheitsrichtlinien blockiert ist
        await spawnDetachedChecked('pwsh.exe', winArgs, childEnv);
      }
    } else {
      await spawnDetachedChecked('/bin/bash', [tempScript], childEnv);
    }
  } catch (err) {
    // Bei fehlgeschlagenem Prozessstart den temporären Update-Ordner sofort wieder aufräumen
    try {
      fs.rmSync(updateDir, { recursive: true, force: true });
    } catch {
      // Aufräumfehler nach bereits fehlgeschlagenem Start ignorieren
    }
    const detail = err instanceof Error ? err.message : String(err);
    const manualCmd = isWin
      ? 'irm https://raw.githubusercontent.com/nicolasb-wq/Kontakt-Import/main/install.ps1 | iex'
      : 'curl -fsSL https://raw.githubusercontent.com/nicolasb-wq/Kontakt-Import/main/install.sh | bash';
    const msg =
      `Der Hintergrund-Updater konnte nicht gestartet werden (${detail}). ` +
      `Bitte führe die Aktualisierung manuell aus: ${manualCmd}`;
    emit({
      status: 'error',
      currentVersion,
      message: msg,
    });
    return { started: false, message: msg };
  }

  // Laufende Instanz erst nach bestätigtem Kindprozess-Start und kurzer Status-Auslieferung beenden
  setTimeout(() => {
    app.exit(0);
  }, 500);

  return { started: true };
}
