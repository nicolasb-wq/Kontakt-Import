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
    desktopShortcut: /** @type {'yes' | 'no' | 'keep' | null} */ (null),
    noLaunch: false,
    installDir: /** @type {string | null} */ (null),
  };

  for (const arg of argv) {
    if (arg === '--no-launch') {
      opts.noLaunch = true;
    } else if (arg.startsWith('--desktop-shortcut=')) {
      const val = arg.split('=')[1]?.trim().toLowerCase();
      if (val === 'yes' || val === 'ja' || val === 'true' || val === '1') {
        opts.desktopShortcut = 'yes';
      } else if (val === 'no' || val === 'nein' || val === 'false' || val === '0') {
        opts.desktopShortcut = 'no';
      } else if (val === 'keep') {
        opts.desktopShortcut = 'keep';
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

  // Veraltete Quell- und Build-Verzeichnisse vorher entfernen (node_modules, .env und runtime bleiben erhalten)
  const cleanRelDirs = [
    path.join('packages', 'shared', 'src'),
    path.join('packages', 'shared', 'dist'),
    path.join('apps', 'backend', 'src'),
    path.join('apps', 'backend', 'dist'),
    path.join('apps', 'desktop', 'src'),
    path.join('apps', 'desktop', 'electron'),
    path.join('apps', 'desktop', 'dist'),
    path.join('apps', 'desktop', 'dist-electron'),
  ];
  for (const rel of cleanRelDirs) {
    const target = path.join(installDir, rel);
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
  for (const file of rootFiles) {
    const src = path.join(sourceRoot, file);
    if (fs.existsSync(src)) {
      fs.copyFileSync(src, path.join(installDir, file));
    }
  }

  if (process.platform !== 'win32') {
    const installedSh = path.join(installDir, 'install.sh');
    if (fs.existsSync(installedSh)) {
      try {
        fs.chmodSync(installedSh, 0o755);
      } catch {
        // optional
      }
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

function buildCleanEnv() {
  const cleanEnv = { ...process.env };
  delete cleanEnv.NODE_ENV;
  cleanEnv.npm_config_ignore_scripts = 'false';
  return cleanEnv;
}

function runNodeOrThrow(args, cwd) {
  const res = spawnSync(process.execPath, args, {
    cwd,
    env: buildCleanEnv(),
    stdio: 'inherit',
    shell: false,
  });

  if (res.error) {
    throw res.error;
  }
  if (res.status !== 0) {
    throw new Error(`Befehl "node ${args.join(' ')}" fehlgeschlagen (Exit-Code ${res.status}).`);
  }
}

function findNpmCli() {
  const nodeDir = path.dirname(process.execPath);
  const candidates = [
    path.join(nodeDir, 'node_modules', 'npm', 'bin', 'npm-cli.js'),
    path.join(nodeDir, '..', 'lib', 'node_modules', 'npm', 'bin', 'npm-cli.js'),
  ];
  return candidates.find((p) => fs.existsSync(p)) || null;
}

function runNpmOrThrow(args, cwd) {
  const npmCli = findNpmCli();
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
    runNodeOrThrow([installScript], electronDir);
    binPath = readBin();
  }

  if (!binPath) {
    throw new Error('Electron-Binary konnte nicht aufgelöst werden.');
  }
  return binPath;
}

function createDesktopShortcut(installDir, electronBin, pkgVersion, mode) {
  const desktopAppDir = path.join(installDir, 'apps', 'desktop');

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

    const res = spawnSync(
      'powershell.exe',
      ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-NonInteractive', '-WindowStyle', 'Hidden', '-Command', psScript],
      {
        env: {
          ...process.env,
          KI_TARGET: electronBin,
          KI_ARGS: `"${desktopAppDir}"`,
          KI_WORKDIR: desktopAppDir,
          KI_ICON: icoPath,
          KI_SHORTCUT_MODE: mode,
        },
        stdio: ['ignore', 'pipe', 'pipe'],
      },
    );
    if (res.status !== 0) {
      console.warn('Hinweis: Verknüpfung konnte nicht automatisch erstellt werden.');
      return false;
    }
    return String(res.stdout || '').includes('DESKTOP_CREATED');
  }

  if (process.platform === 'darwin') {
    const appBundle = path.join(os.homedir(), 'Desktop', 'Kontakt-Import.app');
    const shouldCreate = mode === 'yes' || (mode === 'keep' && fs.existsSync(appBundle));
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
    const launcher = `#!/bin/bash\nnohup "${electronBin}" "${desktopAppDir}" >/dev/null 2>&1 &\n`;
    fs.writeFileSync(launcherPath, launcher, 'utf8');
    fs.chmodSync(launcherPath, 0o755);
    return true;
  }

  // Linux
  const desktopDir = path.join(os.homedir(), 'Desktop');
  if (fs.existsSync(desktopDir)) {
    const desktopFile = path.join(desktopDir, 'Kontakt-Import.desktop');
    const shouldCreate = mode === 'yes' || (mode === 'keep' && fs.existsSync(desktopFile));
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
  if (Number.isNaN(majorNode) || majorNode < 20) {
    console.error(
      `Node.js 20+ wird benötigt (gefunden: v${process.versions.node}).\n` +
        'Nutze den automatischen Installer ohne Voraussetzungen:\n' +
        '  Windows: powershell -nop -ep Bypass -c "irm https://raw.githubusercontent.com/nicolasb-wq/Kontakt-Import/main/install.ps1 | iex"\n' +
        '  macOS/Linux: curl -fsSL https://raw.githubusercontent.com/nicolasb-wq/Kontakt-Import/main/install.sh | bash',
    );
    process.exit(1);
  }

  const opts = parseArgs(process.argv.slice(2));
  const installDir = opts.installDir || getDefaultInstallDir();
  let pkgVersion = '1.2.2';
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
  const electronBin = resolveElectronBinary(installDir);
  runNpmOrThrow(['run', 'build'], installDir);

  console.log('[4/4] Schließe Einrichtung ab...');
  const createdDesktop = createDesktopShortcut(installDir, electronBin, pkgVersion, shortcutMode);
  if (createdDesktop) {
    console.log('✓ Desktop-Button „Kontakt-Import“ erstellt.');
  } else if (shortcutMode === 'no') {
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
