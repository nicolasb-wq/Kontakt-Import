#!/usr/bin/env node
import { spawn, spawnSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import readline from 'node:readline';
import { fileURLToPath } from 'node:url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const pkgRoot = path.resolve(__dirname, '..');

function parseArgs(argv) {
  const opts = {
    desktopShortcut: /** @type {boolean | null} */ (null),
    noLaunch: false,
    installDir: /** @type {string | null} */ (null),
  };

  for (const arg of argv) {
    if (arg === '--no-launch') {
      opts.noLaunch = true;
    } else if (arg.startsWith('--desktop-shortcut=')) {
      const val = arg.split('=')[1]?.trim().toLowerCase();
      if (val === 'yes' || val === 'ja' || val === 'true' || val === '1') {
        opts.desktopShortcut = true;
      } else if (val === 'no' || val === 'nein' || val === 'false' || val === '0') {
        opts.desktopShortcut = false;
      }
    } else if (arg.startsWith('--install-dir=')) {
      const val = arg.slice('--install-dir='.length).trim();
      if (val) opts.installDir = path.resolve(val);
    }
  }
  return opts;
}

function getDefaultInstallDir() {
  if (process.platform === 'win32') {
    const base = process.env.LOCALAPPDATA || path.join(os.homedir(), 'AppData', 'Local');
    return path.join(base, 'Kontakt-Import');
  }
  return path.join(os.homedir(), '.kontakt-import');
}

function askYesNo(question) {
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
      if (!norm || norm === 'j' || norm === 'ja' || norm === 'y' || norm === 'yes') {
        resolve(true);
      } else {
        resolve(false);
      }
    });
  });
}

const SKIP_DIRS = new Set(['node_modules', 'dist', 'dist-electron', 'release', '.git', 'coverage']);

function copyDirClean(src, dest) {
  fs.mkdirSync(dest, { recursive: true });
  const entries = fs.readdirSync(src, { withFileTypes: true });
  for (const entry of entries) {
    if (SKIP_DIRS.has(entry.name)) continue;
    const srcPath = path.join(src, entry.name);
    const destPath = path.join(dest, entry.name);
    if (entry.isDirectory()) {
      copyDirClean(srcPath, destPath);
    } else if (entry.isFile()) {
      fs.copyFileSync(srcPath, destPath);
    }
  }
}

function copyProjectFiles(sourceRoot, installDir) {
  if (path.resolve(sourceRoot) === path.resolve(installDir)) {
    return;
  }

  fs.mkdirSync(installDir, { recursive: true });

  const rootFiles = ['package.json', 'package-lock.json', 'tsconfig.base.json', '.env.example', 'README.md'];
  for (const file of rootFiles) {
    const src = path.join(sourceRoot, file);
    if (fs.existsSync(src)) {
      fs.copyFileSync(src, path.join(installDir, file));
    }
  }

  for (const dir of ['bin', 'packages', 'apps']) {
    const srcDir = path.join(sourceRoot, dir);
    if (fs.existsSync(srcDir)) {
      copyDirClean(srcDir, path.join(installDir, dir));
    }
  }

  const envTarget = path.join(installDir, '.env');
  const envExample = path.join(installDir, '.env.example');
  if (!fs.existsSync(envTarget) && fs.existsSync(envExample)) {
    fs.copyFileSync(envExample, envTarget);
  }
}

function runSyncOrThrow(command, args, cwd) {
  const cleanEnv = { ...process.env };
  delete cleanEnv.NODE_ENV;

  const res = spawnSync(command, args, {
    cwd,
    env: cleanEnv,
    stdio: 'inherit',
    shell: process.platform === 'win32',
  });

  if (res.error) {
    throw res.error;
  }
  if (res.status !== 0) {
    throw new Error(`Befehl "${command} ${args.join(' ')}" fehlgeschlagen (Exit-Code ${res.status}).`);
  }
}

function resolveElectronBinary(installDir) {
  const candidates = [
    path.join(installDir, 'node_modules', 'electron'),
    path.join(installDir, 'apps', 'desktop', 'node_modules', 'electron'),
  ];

  const electronDir = candidates.find((dir) => fs.existsSync(path.join(dir, 'package.json')));
  if (!electronDir) {
    throw new Error('Electron-Paket wurde nach npm install nicht gefunden.');
  }

  const pathTxt = path.join(electronDir, 'path.txt');
  const installScript = path.join(electronDir, 'install.js');

  const readBin = () => {
    if (!fs.existsSync(pathTxt)) return null;
    const rel = fs.readFileSync(pathTxt, 'utf8').trim();
    if (!rel) return null;
    const full = path.join(electronDir, 'dist', rel);
    return fs.existsSync(full) ? full : null;
  };

  let binPath = readBin();
  if (!binPath && fs.existsSync(installScript)) {
    console.log('\n[Kontakt-Import] Lade Desktop-Runtime (Electron) herunter...');
    runSyncOrThrow(process.execPath, [installScript], electronDir);
    binPath = readBin();
  }

  if (!binPath) {
    throw new Error('Electron-Binary konnte nicht aufgelöst werden.');
  }
  return binPath;
}

function createDesktopShortcut(installDir, electronBin) {
  const desktopAppDir = path.join(installDir, 'apps', 'desktop');

  if (process.platform === 'win32') {
    const icoPath = path.join(desktopAppDir, 'build', 'icon.ico');
    const psScript = [
      '$ErrorActionPreference = "Stop"',
      '$desktop = [Environment]::GetFolderPath("Desktop")',
      '$lnkPath = Join-Path $desktop "Kontakt-Import.lnk"',
      '$shell = New-Object -ComObject WScript.Shell',
      '$shortcut = $shell.CreateShortcut($lnkPath)',
      '$shortcut.TargetPath = $env:KI_TARGET',
      '$shortcut.Arguments = $env:KI_ARGS',
      '$shortcut.WorkingDirectory = $env:KI_WORKDIR',
      '$shortcut.Description = "Kontakt-Import — Outlook Kontakte in einem Klick"',
      'if (Test-Path $env:KI_ICON) { $shortcut.IconLocation = $env:KI_ICON }',
      '$shortcut.Save()',
    ].join('; ');

    const res = spawnSync(
      'powershell.exe',
      ['-NoProfile', '-NonInteractive', '-WindowStyle', 'Hidden', '-Command', psScript],
      {
        env: {
          ...process.env,
          KI_TARGET: electronBin,
          KI_ARGS: `"${desktopAppDir}"`,
          KI_WORKDIR: desktopAppDir,
          KI_ICON: icoPath,
        },
        stdio: 'pipe',
      },
    );
    if (res.status !== 0) {
      console.warn('Hinweis: Desktop-Button konnte nicht automatisch erstellt werden.');
    }
    return;
  }

  if (process.platform === 'darwin') {
    const appBundle = path.join(os.homedir(), 'Desktop', 'Kontakt-Import.app');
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
  <string>1.0.0</string>
</dict>
</plist>
`;
    fs.writeFileSync(path.join(contentsDir, 'Info.plist'), plist, 'utf8');

    const launcherPath = path.join(macOsDir, 'Kontakt-Import');
    const launcher = `#!/bin/bash\nnohup "${electronBin}" "${desktopAppDir}" >/dev/null 2>&1 &\n`;
    fs.writeFileSync(launcherPath, launcher, 'utf8');
    fs.chmodSync(launcherPath, 0o755);
    return;
  }

  // Linux
  const desktopDir = path.join(os.homedir(), 'Desktop');
  if (fs.existsSync(desktopDir)) {
    const desktopFile = path.join(desktopDir, 'Kontakt-Import.desktop');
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
  }
}

function launchDesktopApp(installDir, electronBin) {
  const desktopAppDir = path.join(installDir, 'apps', 'desktop');
  const child = spawn(electronBin, [desktopAppDir], {
    cwd: desktopAppDir,
    detached: true,
    stdio: 'ignore',
  });
  child.unref();
}

async function main() {
  const majorNode = Number(process.versions.node.split('.')[0]);
  if (Number.isNaN(majorNode) || majorNode < 18) {
    console.error(`Node.js 18+ wird benötigt (gefunden: v${process.versions.node}).`);
    process.exit(1);
  }

  const opts = parseArgs(process.argv.slice(2));
  const installDir = opts.installDir || getDefaultInstallDir();
  let pkgVersion = '1.1.0';
  try {
    const rawPkg = JSON.parse(fs.readFileSync(path.join(pkgRoot, 'package.json'), 'utf8'));
    if (rawPkg?.version) pkgVersion = String(rawPkg.version);
  } catch {
    // Version fallback
  }

  console.log('');
  console.log('====================================================');
  console.log(`  Kontakt-Import v${pkgVersion} — Universelle Installation`);
  console.log('====================================================');
  console.log(`Zielordner: ${installDir}`);
  console.log('');

  const createShortcut =
    opts.desktopShortcut !== null
      ? opts.desktopShortcut
      : await askYesNo('Soll ein Desktop-Button erstellt werden? (Ja / Nein) [Ja]: ');

  console.log('\n[1/4] Kopiere Kontakt-Import in den Programmordner...');
  copyProjectFiles(pkgRoot, installDir);

  console.log('[2/4] Installiere Abhängigkeiten (dies kann einen Moment dauern)...');
  runSyncOrThrow('npm', ['install', '--no-audit', '--no-fund'], installDir);

  console.log('[3/4] Prüfe Desktop-Runtime & baue Anwendung...');
  const electronBin = resolveElectronBinary(installDir);
  runSyncOrThrow('npm', ['run', 'build'], installDir);

  console.log('[4/4] Schließe Einrichtung ab...');
  if (createShortcut) {
    createDesktopShortcut(installDir, electronBin);
    console.log('✓ Desktop-Button „Kontakt-Import“ erstellt.');
  } else {
    console.log('• Kein Desktop-Button erstellt.');
  }

  if (!opts.noLaunch) {
    console.log('✓ Starte Kontakt-Import...');
    launchDesktopApp(installDir, electronBin);
  }

  console.log('\nFertig! Kontakt-Import ist einsatzbereit.\n');
}

main().catch((err) => {
  console.error('\nFehler bei der Installation:', err instanceof Error ? err.message : err);
  process.exit(1);
});
