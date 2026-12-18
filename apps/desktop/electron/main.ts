import { app, BrowserWindow, dialog, ipcMain, shell } from 'electron';
import { autoUpdater } from 'electron-updater';
import crypto from 'node:crypto';
import fs from 'node:fs/promises';
import http from 'node:http';
import path from 'node:path';
import {
  sendDirectSmtpVCard,
  verifyEmailPasswordLogin,
  type EmailAccountCredentials,
} from './directEmail';
import { extractUniversalDocument, inspectAccessDatabase } from './documentExtractor';
import {
  connectLocalOutlook,
  createLocalOutlookFolder,
  listLocalOutlookContacts,
  listLocalOutlookFolders,
  syncLocalOutlookContacts,
  undoLocalOutlookSync,
  type LocalSyncRequestItem,
} from './localOutlook';
import {
  checkForGitHubUpdate,
  getInstalledVersion,
  installGitHubUpdate,
  type UpdateStatusPayload,
} from './updater';

const OAUTH_PORT = 45892;
const REDIRECT_URI = `http://localhost:${OAUTH_PORT}/callback`;

const SUPPORTED_FOLDER_EXTS = new Set([
  '.xlsx',
  '.xls',
  '.xlsm',
  '.xlsb',
  '.ods',
  '.accdb',
  '.mdb',
  '.csv',
  '.tsv',
  '.vcf',
  '.vcard',
  '.ldif',
  '.json',
  '.xml',
  '.pdf',
  '.docx',
  '.odt',
  '.pptx',
  '.rtf',
  '.msg',
  '.eml',
  '.html',
  '.htm',
  '.txt',
  '.jpg',
  '.jpeg',
  '.png',
  '.webp',
]);

let mainWindow: BrowserWindow | null = null;

function getMimeType(ext: string): string {
  switch (ext.toLowerCase()) {
    case '.jpg':
    case '.jpeg':
      return 'image/jpeg';
    case '.png':
      return 'image/png';
    case '.webp':
      return 'image/webp';
    case '.pdf':
      return 'application/pdf';
    case '.docx':
      return 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
    case '.xlsx':
      return 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    case '.csv':
      return 'text/csv';
    case '.vcf':
    case '.vcard':
      return 'text/vcard';
    default:
      return 'application/octet-stream';
  }
}

function emitUpdateStatus(payload: UpdateStatusPayload): void {
  mainWindow?.webContents.send('update:status', payload);
}

function setupAutoUpdater(): void {
  if (app.isPackaged) {
    try {
      autoUpdater.autoDownload = true;
      autoUpdater.autoInstallOnAppQuit = true;

      autoUpdater.on('update-available', (info) => {
        emitUpdateStatus({
          status: 'available',
          currentVersion: getInstalledVersion(),
          version: info.version,
        });
      });
      autoUpdater.on('update-downloaded', (info) => {
        emitUpdateStatus({
          status: 'downloaded',
          currentVersion: getInstalledVersion(),
          version: info.version,
        });
      });
      autoUpdater.on('error', (err) => {
        emitUpdateStatus({
          status: 'error',
          currentVersion: getInstalledVersion(),
          message: err?.message || 'Update check failed',
        });
      });

      setTimeout(() => {
        autoUpdater.checkForUpdatesAndNotify().catch(() => {});
      }, 4500);
      return;
    } catch {
      // Fallback auf GitHub-Check
    }
  }

  // Bei npx-/Quell-Installation automatisch gegen GitHub prüfen
  setTimeout(() => {
    checkForGitHubUpdate(emitUpdateStatus).catch(() => {});
  }, 4000);
}

function createWindow(): void {
  mainWindow = new BrowserWindow({
    width: 1280,
    height: 860,
    minWidth: 960,
    minHeight: 640,
    title: 'Kontakt-Import',
    icon: path.join(__dirname, '../build/icon.png'),
    backgroundColor: '#f3f4f6',
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
    },
  });

  if (process.env.VITE_DEV_SERVER_URL || process.argv.includes('--dev')) {
    const devUrl = process.env.VITE_DEV_SERVER_URL || 'http://localhost:5173';
    mainWindow.loadURL(devUrl).catch(() => {
      mainWindow?.loadFile(path.join(__dirname, '../dist/index.html'));
    });
  } else {
    mainWindow.loadFile(path.join(__dirname, '../dist/index.html'));
  }
}

app.whenReady().then(() => {
  createWindow();
  setupAutoUpdater();

  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});

function base64UrlEncode(buf: Buffer): string {
  return buf.toString('base64').replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}

/**
 * Offizieller Microsoft OAuth 2.0 PKCE Login im Systembrowser mit lokalem Loopback-Callback.
 */
ipcMain.handle(
  'auth:microsoft-login',
  async (
    _event,
    {
      clientId,
      tenantId = 'common',
      loginHint,
    }: { clientId: string; tenantId?: string; loginHint?: string },
  ) => {
    if (!clientId) {
      throw new Error('Keine Microsoft Client ID konfiguriert.');
    }

    const codeVerifier = base64UrlEncode(crypto.randomBytes(32));
    const codeChallenge = base64UrlEncode(
      crypto.createHash('sha256').update(codeVerifier).digest(),
    );
    const state = base64UrlEncode(crypto.randomBytes(16));

    const scopes = ['openid', 'profile', 'email', 'offline_access', 'User.Read', 'Contacts.ReadWrite'];

    const authUrl = new URL(
      `https://login.microsoftonline.com/${encodeURIComponent(tenantId)}/oauth2/v2.0/authorize`,
    );
    authUrl.searchParams.set('client_id', clientId);
    authUrl.searchParams.set('response_type', 'code');
    authUrl.searchParams.set('redirect_uri', REDIRECT_URI);
    authUrl.searchParams.set('response_mode', 'query');
    authUrl.searchParams.set('scope', scopes.join(' '));
    authUrl.searchParams.set('state', state);
    authUrl.searchParams.set('code_challenge', codeChallenge);
    authUrl.searchParams.set('code_challenge_method', 'S256');
    if (loginHint?.trim()) {
      authUrl.searchParams.set('login_hint', loginHint.trim());
    }

    const authCode = await new Promise<string>((resolve, reject) => {
      const server = http.createServer((req, res) => {
        if (!req.url?.startsWith('/callback')) {
          res.writeHead(404);
          res.end('Not found');
          return;
        }
        const url = new URL(req.url, `http://localhost:${OAUTH_PORT}`);
        const code = url.searchParams.get('code');
        const returnedState = url.searchParams.get('state');
        const error = url.searchParams.get('error_description') || url.searchParams.get('error');

        res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
        if (error || !code || returnedState !== state) {
          res.end(
            '<html><body style="font-family:Segoe UI,sans-serif;padding:40px;text-align:center;"><h2>Anmeldung abgebrochen</h2><p>Du kannst dieses Fenster schließen und zu Kontakt-Import zurückkehren.</p></body></html>',
          );
          server.close();
          reject(new Error(error || 'Ungültige OAuth-Antwort von Microsoft.'));
          return;
        }

        res.end(
          '<html><body style="font-family:Segoe UI,sans-serif;padding:40px;text-align:center;"><h2 style="color:#0078d4;">Erfolgreich mit Microsoft verbunden!</h2><p>Du kannst dieses Browserfenster schließen und zu Kontakt-Import zurückkehren.</p></body></html>',
        );
        server.close();
        mainWindow?.focus();
        resolve(code);
      });

      server.listen(OAUTH_PORT, '127.0.0.1', () => {
        shell.openExternal(authUrl.toString());
      });

      server.on('error', (err) => {
        reject(err);
      });

      setTimeout(() => {
        server.close();
        reject(new Error('Zeitüberschreitung bei der Microsoft-Anmeldung.'));
      }, 180_000);
    });

    const tokenUrl = `https://login.microsoftonline.com/${encodeURIComponent(tenantId)}/oauth2/v2.0/token`;
    const body = new URLSearchParams({
      client_id: clientId,
      grant_type: 'authorization_code',
      code: authCode,
      redirect_uri: REDIRECT_URI,
      code_verifier: codeVerifier,
      scope: scopes.join(' '),
    });

    const tokenRes = await fetch(tokenUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body,
    });

    const tokenData = (await tokenRes.json()) as {
      access_token?: string;
      expires_in?: number;
      error_description?: string;
    };

    if (!tokenRes.ok || !tokenData.access_token) {
      throw new Error(tokenData.error_description || 'Token-Austausch mit Microsoft fehlgeschlagen.');
    }

    return {
      accessToken: tokenData.access_token,
      expiresIn: tokenData.expires_in ?? 3600,
    };
  },
);

/**
 * Unsichtbare lokale Dokumentauslese (.pdf, .docx, .odt, .pptx, .msg, .eml, .rtf, .html, Text) im Main-Process.
 */
ipcMain.handle(
  'file:extract-document',
  async (_event, { fileName, bytes }: { fileName: string; bytes: number[] | Uint8Array }) => {
    const buffer = Buffer.from(bytes);
    return await extractUniversalDocument(fileName, buffer);
  },
);

/**
 * Lokale Offline-Auslese für Microsoft Access (.accdb / .mdb) Datenbanktabellen.
 */
ipcMain.handle(
  'file:inspect-accdb',
  async (
    _event,
    {
      fileName,
      bytes,
      password,
    }: { fileName: string; bytes: number[] | Uint8Array; password?: string },
  ) => {
    const buffer = Buffer.from(bytes);
    const sheets = await inspectAccessDatabase(fileName, buffer, password);
    return { sheets };
  },
);

/**
 * Direkte Verbindung zu lokal installiertem Windows Outlook Classic (ohne Azure App Registration).
 */
ipcMain.handle('outlook:local-connect', async () => {
  return await connectLocalOutlook();
});

ipcMain.handle('outlook:local-list-folders', async () => {
  return await listLocalOutlookFolders();
});

ipcMain.handle('outlook:local-create-folder', async (_event, { displayName }: { displayName: string }) => {
  return await createLocalOutlookFolder(displayName);
});

ipcMain.handle('outlook:local-list-contacts', async () => {
  return await listLocalOutlookContacts();
});

ipcMain.handle(
  'outlook:local-sync',
  async (_event, params: { folderId: string; items: LocalSyncRequestItem[] }) => {
    return await syncLocalOutlookContacts(params);
  },
);

ipcMain.handle(
  'outlook:local-undo',
  async (
    _event,
    params: {
      deleteIds: string[];
      restoreItems: Array<{ entryId: string; payload: Record<string, unknown> }>;
    },
  ) => {
    return await undoLocalOutlookSync(params);
  },
);

/**
 * Rekursiver Ordner-Import bis zu 100 unterstützten Kontaktdateien.
 */
ipcMain.handle('file:pick-folder', async () => {
  const result = await dialog.showOpenDialog({
    properties: ['openDirectory'],
  });
  if (result.canceled || result.filePaths.length === 0) {
    return [];
  }

  const rootDir = result.filePaths[0];
  const collected: Array<{ name: string; bytes: number[]; mimeType: string }> = [];

  async function walk(dir: string): Promise<void> {
    if (collected.length >= 100) return;
    const entries = await fs.readdir(dir, { withFileTypes: true });
    for (const entry of entries) {
      if (collected.length >= 100) break;
      const fullPath = path.join(dir, entry.name);
      if (entry.isDirectory()) {
        await walk(fullPath);
      } else if (entry.isFile()) {
        const ext = path.extname(entry.name).toLowerCase();
        if (!SUPPORTED_FOLDER_EXTS.has(ext)) continue;
        const buf = await fs.readFile(fullPath);
        collected.push({
          name: path.relative(rootDir, fullPath) || entry.name,
          bytes: Array.from(buf),
          mimeType: getMimeType(ext),
        });
      }
    }
  }

  await walk(rootDir);
  return collected;
});

ipcMain.handle(
  'file:save-text',
  async (
    _event,
    {
      defaultName,
      content,
      filterName,
      extension,
    }: { defaultName: string; content: string; filterName: string; extension: string },
  ) => {
    const result = await dialog.showSaveDialog({
      defaultPath: defaultName,
      filters: [{ name: filterName, extensions: [extension] }],
    });

    if (result.canceled || !result.filePath) {
      return { saved: false };
    }

    await fs.writeFile(result.filePath, content, 'utf-8');
    return { saved: true, filePath: result.filePath };
  },
);

ipcMain.handle(
  'file:save-binary',
  async (
    _event,
    {
      defaultName,
      bytes,
      filterName,
      extension,
    }: { defaultName: string; bytes: number[] | Uint8Array; filterName: string; extension: string },
  ) => {
    const result = await dialog.showSaveDialog({
      defaultPath: defaultName,
      filters: [{ name: filterName, extensions: [extension] }],
    });

    if (result.canceled || !result.filePath) {
      return { saved: false };
    }

    await fs.writeFile(result.filePath, Buffer.from(bytes));
    return { saved: true, filePath: result.filePath };
  },
);

ipcMain.handle(
  'file:print-html-to-pdf',
  async (_event, { defaultName, html }: { defaultName: string; html: string }) => {
    const result = await dialog.showSaveDialog({
      defaultPath: defaultName,
      filters: [{ name: 'PDF Dokument', extensions: ['pdf'] }],
    });

    if (result.canceled || !result.filePath) {
      return { saved: false };
    }

    const printWin = new BrowserWindow({
      show: false,
      webPreferences: {
        contextIsolation: true,
        nodeIntegration: false,
      },
    });

    try {
      await printWin.loadURL(`data:text/html;charset=utf-8,${encodeURIComponent(html)}`);
      const pdfBuf = await printWin.webContents.printToPDF({
        printBackground: true,
        pageSize: 'A4',
      });
      await fs.writeFile(result.filePath, pdfBuf);
      return { saved: true, filePath: result.filePath };
    } finally {
      printWin.destroy();
    }
  },
);

function getHistoryFilePath(): string {
  return path.join(app.getPath('userData'), 'import-history.json');
}

ipcMain.handle('history:load', async () => {
  try {
    const raw = await fs.readFile(getHistoryFilePath(), 'utf-8');
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
});

ipcMain.handle('history:save', async (_event, entries: unknown[]) => {
  const filePath = getHistoryFilePath();
  await fs.mkdir(path.dirname(filePath), { recursive: true });
  await fs.writeFile(filePath, JSON.stringify(entries, null, 2), 'utf-8');
  return { saved: true };
});

/**
 * Direkte Anmeldung mit normaler E-Mail & Passwort (lokale SMTP-Verifizierung, bleibt nur im RAM).
 */
ipcMain.handle(
  'auth:email-verify',
  async (_event, creds: EmailAccountCredentials) => {
    return await verifyEmailPasswordLogin(creds);
  },
);

ipcMain.handle(
  'mail:send-direct-smtp',
  async (
    _event,
    params: {
      creds: EmailAccountCredentials;
      to: string;
      contactCount: number;
      vcardContent: string;
      language?: 'de' | 'en';
    },
  ) => {
    return await sendDirectSmtpVCard(params);
  },
);

ipcMain.handle('app:get-version', () => {
  return getInstalledVersion();
});

ipcMain.handle('update:check', async () => {
  if (app.isPackaged) {
    try {
      await autoUpdater.checkForUpdatesAndNotify();
      return { status: 'checking', currentVersion: getInstalledVersion() };
    } catch (err) {
      return {
        status: 'error',
        currentVersion: getInstalledVersion(),
        message: err instanceof Error ? err.message : String(err),
      };
    }
  }
  return await checkForGitHubUpdate(emitUpdateStatus);
});

ipcMain.handle('update:install', async () => {
  if (app.isPackaged) {
    autoUpdater.quitAndInstall(false, true);
    return { started: true };
  }
  return await installGitHubUpdate(emitUpdateStatus);
});
