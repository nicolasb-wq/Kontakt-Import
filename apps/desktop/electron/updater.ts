import { app } from 'electron';
import { autoUpdater } from 'electron-updater';
import { spawn } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';

const REPO_RAW_BASE = 'https://raw.githubusercontent.com/nicolasb-wq/Kontakt-Import/main';
const REMOTE_PKG_URL = `${REPO_RAW_BASE}/package.json`;

export interface UpdateStatusPayload {
  status:
    | 'checking'
    | 'available'
    | 'up-to-date'
    | 'downloading'
    | 'installing'
    | 'downloaded'
    | 'restarting'
    | 'error';
  currentVersion?: string;
  version?: string;
  message?: string;
}

export function getInstalledVersion(): string {
  const candidates = [
    path.resolve(__dirname, '../package.json'),
    path.resolve(__dirname, '../../../package.json'),
  ];
  for (const p of candidates) {
    try {
      if (fs.existsSync(p)) {
        const parsed = JSON.parse(fs.readFileSync(p, 'utf8')) as { version?: string };
        if (parsed.version) return parsed.version;
      }
    } catch {
      // Fallback
    }
  }
  return app.getVersion() || '1.2.2';
}

export function compareSemver(a: string, b: string): number {
  const pa = a.replace(/^v/i, '').split('.').map((n) => parseInt(n, 10) || 0);
  const pb = b.replace(/^v/i, '').split('.').map((n) => parseInt(n, 10) || 0);
  const len = Math.max(pa.length, pb.length, 3);
  for (let i = 0; i < len; i++) {
    const va = pa[i] ?? 0;
    const vb = pb[i] ?? 0;
    if (va > vb) return 1;
    if (va < vb) return -1;
  }
  return 0;
}

function getRepoRootDir(): string {
  // apps/desktop/dist-electron -> repo root is 3 levels up
  return path.resolve(__dirname, '../../..');
}

export async function checkForGitHubUpdate(
  emit: (payload: UpdateStatusPayload) => void,
): Promise<UpdateStatusPayload> {
  const currentVersion = getInstalledVersion();
  emit({ status: 'checking', currentVersion });

  try {
    const res = await fetch(`${REMOTE_PKG_URL}?t=${Date.now()}`, {
      cache: 'no-store',
      headers: { Accept: 'application/json' },
    });
    if (!res.ok) {
      throw new Error(`GitHub Update-Prüfung fehlgeschlagen (HTTP ${res.status}).`);
    }
    const remote = (await res.json()) as { version?: string };
    const latest = remote.version?.trim();
    if (!latest) {
      throw new Error('Keine Versionsnummer auf GitHub gefunden.');
    }

    if (compareSemver(latest, currentVersion) > 0) {
      const payload: UpdateStatusPayload = {
        status: 'available',
        currentVersion,
        version: latest,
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
    const payload: UpdateStatusPayload = {
      status: 'error',
      currentVersion,
      message: err instanceof Error ? err.message : String(err),
    };
    emit(payload);
    return payload;
  }
}

export async function installGitHubUpdate(
  emit: (payload: UpdateStatusPayload) => void,
): Promise<{ started: boolean; message?: string }> {
  const currentVersion = getInstalledVersion();

  if (app.isPackaged) {
    emit({ status: 'installing', currentVersion });
    autoUpdater.quitAndInstall(false, true);
    return { started: true };
  }

  const installDir = getRepoRootDir();
  const isWin = process.platform === 'win32';
  const scriptName = isWin ? 'install.ps1' : 'install.sh';
  const tempScript = path.join(os.tmpdir(), `kontakt-import-update-${Date.now()}-${scriptName}`);

  emit({
    status: 'downloading',
    currentVersion,
    message: 'Bereite Update-Paket von GitHub vor...',
  });

  let scriptContent = '';
  try {
    const res = await fetch(`${REPO_RAW_BASE}/${scriptName}?t=${Date.now()}`, {
      cache: 'no-store',
    });
    if (res.ok) {
      scriptContent = await res.text();
    }
  } catch {
    // Fallback auf lokale Skriptkopie im Installationsordner
  }

  if (!scriptContent) {
    const localScript = path.join(installDir, scriptName);
    if (fs.existsSync(localScript)) {
      scriptContent = fs.readFileSync(localScript, 'utf8');
    }
  }

  if (!scriptContent) {
    const payload: UpdateStatusPayload = {
      status: 'error',
      currentVersion,
      message: 'Updater-Skript konnte nicht von GitHub geladen werden.',
    };
    emit(payload);
    return { started: false, message: payload.message };
  }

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
  };

  const child = isWin
    ? spawn(
        'powershell.exe',
        ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-WindowStyle', 'Hidden', '-File', tempScript],
        {
          cwd: os.tmpdir(),
          env: childEnv,
          detached: true,
          windowsHide: true,
          shell: false,
          stdio: 'ignore',
        },
      )
    : spawn('/bin/bash', [tempScript], {
        cwd: os.tmpdir(),
        env: childEnv,
        detached: true,
        shell: false,
        stdio: 'ignore',
      });

  child.unref();

  // Laufende Instanz sauber beenden, damit Dateisperren (z. B. unter Windows) freigegeben werden
  setTimeout(() => {
    app.exit(0);
  }, 500);

  return { started: true };
}
