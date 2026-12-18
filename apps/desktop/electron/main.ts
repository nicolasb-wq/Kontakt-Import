import { app, BrowserWindow, dialog, ipcMain, shell } from 'electron';
import crypto from 'node:crypto';
import fs from 'node:fs/promises';
import http from 'node:http';
import path from 'node:path';

const OAUTH_PORT = 45892;
const REDIRECT_URI = `http://localhost:${OAUTH_PORT}/callback`;

let mainWindow: BrowserWindow | null = null;

function createWindow(): void {
  mainWindow = new BrowserWindow({
    width: 1240,
    height: 840,
    minWidth: 960,
    minHeight: 640,
    title: 'Kontakt-Import',
    backgroundColor: '#f3f4f6',
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
    },
  });

  if (process.env.VITE_DEV_SERVER_URL || !app.isPackaged) {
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
 * Startet den offiziellen Microsoft OAuth 2.0 PKCE Login im Systembrowser
 * mit lokalem Loopback-Callback (http://localhost:45892/callback).
 */
ipcMain.handle(
  'auth:microsoft-login',
  async (_event, { clientId, tenantId = 'common' }: { clientId: string; tenantId?: string }) => {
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

      // Timeout nach 3 Minuten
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
