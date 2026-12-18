import { app } from 'electron';
import { autoUpdater } from 'electron-updater';
import { spawn } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';

const REMOTE_PKG_URL =
  'https://raw.githubusercontent.com/nicolasb-wq/Kontakt-Import/main/package.json';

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
  return app.getVersion() || '1.2.0';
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
  const npxCmd = process.platform === 'win32' ? 'npx.cmd' : 'npx';

  emit({
    status: 'downloading',
    currentVersion,
    message: 'Lade neueste Version von GitHub herunter und baue Anwendung neu...',
  });

  await new Promise<void>((resolve, reject) => {
    const child = spawn(
      npxCmd,
      [
        '-y',
        '--prefer-online',
        'github:nicolasb-wq/Kontakt-Import',
        '--desktop-shortcut=no',
        '--no-launch',
        `--install-dir=${installDir}`,
      ],
      {
        cwd: installDir,
        windowsHide: true,
        shell: process.platform === 'win32',
        stdio: 'pipe',
      },
    );

    let errOut = '';
    child.stderr?.on('data', (chunk) => {
      errOut += String(chunk);
    });

    child.on('error', (err) => reject(err));
    child.on('close', (code) => {
      if (code === 0) {
        resolve();
      } else {
        reject(
          new Error(
            `Update-Installation fehlgeschlagen (Code ${code}): ${errOut.slice(-300).trim()}`,
          ),
        );
      }
    });
  });

  emit({
    status: 'restarting',
    currentVersion,
    message: 'Update abgeschlossen — Kontakt-Import wird neu gestartet...',
  });

  setTimeout(() => {
    app.relaunch();
    app.exit(0);
  }, 600);

  return { started: true };
}
