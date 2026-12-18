# @file install.ps1
# @description Windows-Installer und Auto-Updater fuer Kontakt-Import (Zero-Prerequisite).
#
# Architektur und Zusammenspiel:
# - Einstiegspunkt sowohl fuer manuelle Erstinstallationen via `irm ... | iex` oder `-File` als auch
#   fuer stille Hintergrund-Updates, die `apps/desktop/electron/updater.ts` (`installGitHubUpdate`) startet.
# - Beim Selbst-Update uebergibt `updater.ts` Umgebungsvariablen (`KI_INSTALL_DIR`,
#   `KI_DESKTOP_SHORTCUT=keep`, `KI_NO_LAUNCH`, `KI_WAIT_PID`, `KI_SELF_DELETE`, `KI_CLEANUP_DIR`).
# - Nach Vorbereitung einer verifizierten Node.js-20+-Runtime und Entpacken des GitHub-Archivs
#   delegiert dieses Skript Kopieren, npm install, Electron-Pruefung und Build an `bin/install.mjs`
#   (`--skip-win-shortcuts`). Schritt [4/4] (Startmenue-/Desktop-Verknuepfungen per COM `WScript.Shell`
#   sowie der App-Start) laeuft direkt prozessintern in `install.ps1`, damit unter Windows kein einziger
#   Kindprozess `powershell.exe` gestartet werden muss (vermeidet AV-/ASR-Fehler "Zugriff verweigert").
#
# WICHTIG:
# - Diese Datei muss zwingend 100% reines ASCII ohne UTF-8-BOM bleiben (nur ae/oe/ue/ss und - nutzen).
# - Vor `param(...)` duerfen in PowerShell ausschliesslich `#`-Kommentare und Leerzeilen stehen.
param(
  [string]$InstallDir = "",
  [string]$DesktopShortcut = "",
  [switch]$NoLaunch,
  [int]$WaitPid = 0
)

$ErrorActionPreference = "Stop"
$ProgressPreference = "SilentlyContinue"

# Umlaute ueber [char], damit dieses Skript fuer PowerShell 5.1 immer 100% reines ASCII ohne BOM bleibt
$ae = [char]0x00E4
$oe = [char]0x00F6
$ue = [char]0x00FC
$sz = [char]0x00DF

# TLS 1.2 explizit aktivieren, da PowerShell 5.1 sonst alte TLS-Versionen fuer GitHub/nodejs.org ablehnen kann
try {
  [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
} catch {}
# TLS 1.3 optional hinzuschalten (12288 = Tls13; wird auf aelteren .NET-Frameworks ignoriert)
try {
  [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor 12288
} catch {}

# Zielverzeichnis bestimmen: CLI-Parameter > KI_INSTALL_DIR (von updater.ts) > %LOCALAPPDATA% > Benutzerprofil
if ([string]::IsNullOrWhiteSpace($InstallDir)) {
  # Zuerst Umgebungsvariable des Auto-Updaters pruefen, danach lokale Benutzerpfade
  if (-not [string]::IsNullOrWhiteSpace($env:KI_INSTALL_DIR)) {
    $InstallDir = $env:KI_INSTALL_DIR.Trim()
  } elseif (-not [string]::IsNullOrWhiteSpace($env:LOCALAPPDATA)) {
    $InstallDir = Join-Path $env:LOCALAPPDATA "Kontakt-Import"
  } else {
    $InstallDir = Join-Path $HOME "AppData\Local\Kontakt-Import"
  }
}

# Gewuenschten Desktop-Shortcut-Modus aus CLI-Parameter oder Umgebungsvariable KI_DESKTOP_SHORTCUT uebernehmen
$effectiveShortcut = $DesktopShortcut
# Falls kein CLI-Parameter gesetzt wurde, Vorgabe aus KI_DESKTOP_SHORTCUT uebernehmen
if ([string]::IsNullOrWhiteSpace($effectiveShortcut) -and -not [string]::IsNullOrWhiteSpace($env:KI_DESKTOP_SHORTCUT)) {
  $effectiveShortcut = $env:KI_DESKTOP_SHORTCUT.Trim()
}
$effectiveShortcut = $effectiveShortcut.Trim().ToLowerInvariant()

# Optionale Steuerflags fuer automatischen App-Start und Warten auf den Elternprozess normalisieren
$effectiveNoLaunch = $NoLaunch.IsPresent -or ($env:KI_NO_LAUNCH -eq "1")
$effectiveWaitPid = $WaitPid
# Wenn kein WaitPid-Parameter uebergeben wurde, rein numerische KI_WAIT_PID aus updater.ts uebernehmen
if ($effectiveWaitPid -le 0 -and $env:KI_WAIT_PID -match "^\d+$") {
  $effectiveWaitPid = [int]$env:KI_WAIT_PID
}

#
# Gibt eine einheitliche farbige Statusmeldung in der PowerShell-Konsole aus.
# Parameter: $msg - Auszugebender Statustext.
#
function Write-Info([string]$msg) {
  Write-Host "[Kontakt-Import] $msg" -ForegroundColor Cyan
}

#
# Wartet beim Selbst-Update auf das Beenden des Elternprozesses und schliesst anschliessend
# verbleibende Electron-Prozesse, deren Executable im Zielordner liegt.
# Wichtig unter Windows, weil laufende `.exe`- oder `.node`-Dateien sonst Dateisperren erzeugen.
# Parameter:
#   $targetDir - Installationsverzeichnis (nur Prozesse aus diesem Pfad werden beendet)
#   $parentPid - PID der vorherigen App-Instanz (0, falls kein Warten noetig ist)
#
function Stop-RunningAppInstances([string]$targetDir, [int]$parentPid) {
  # Falls updater.ts eine Eltern-PID uebergeben hat, bis zu 15 Sekunden auf sauberes Beenden warten
  if ($parentPid -gt 0) {
    # Maximal 60 * 250ms = 15 Sekunden auf geordnetes Beenden warten
    for ($i = 0; $i -lt 60; $i++) {
      $p = Get-Process -Id $parentPid -ErrorAction SilentlyContinue
      # Sobald der Prozess verschwunden ist, Warteschleife sofort verlassen
      if (-not $p) { break }
      Start-Sleep -Milliseconds 250
    }
  }

  $normDir = ""
  # Zielpfad normalisieren, um Pfadvergleiche sicher und ohne abschliessenden Backslash durchzufuehren
  try {
    $normDir = [System.IO.Path]::GetFullPath($targetDir).TrimEnd("\")
  } catch {
    $normDir = $targetDir.TrimEnd("\")
  }

  # Ohne gueltigen Zielpfad duerfen keinesfalls fremde Electron-Prozesse beendet werden
  if ([string]::IsNullOrWhiteSpace($normDir)) { return }

  # Primaer ueber WMI/CIM gezielt nur electron.exe-Prozesse innerhalb von $normDir beenden (fremde Apps bleiben unberuehrt)
  try {
    $procs = Get-CimInstance Win32_Process -Filter "Name='electron.exe'" -ErrorAction SilentlyContinue
    # Wenn passende Prozesse ermittelt wurden, einzeln gegen das Zielverzeichnis pruefen
    if ($procs) {
      # Alle gefundenen electron.exe-Instanzen pruefen
      foreach ($proc in $procs) {
        # Nur Prozesse mit passendem Installationspfad hart schliessen
        if ($proc.ExecutablePath -and $proc.ExecutablePath.StartsWith($normDir, [System.StringComparison]::OrdinalIgnoreCase)) {
          Stop-Process -Id $proc.ProcessId -Force -ErrorAction SilentlyContinue
        }
      }
      Start-Sleep -Milliseconds 500
      return
    }
  } catch {}

  # Fallback ueber Get-Process, falls CIM/WMI auf dem Zielsystem eingeschraenkt ist
  try {
    $electronProcs = Get-Process -Name "electron" -ErrorAction SilentlyContinue
    # Alle laufenden Electron-Prozesse ueber ihren Dateipfad filtern
    foreach ($ep in $electronProcs) {
      # Ausschliesslich Instanzen aus dem eigenen Installationsverzeichnis beenden
      if ($ep.Path -and $ep.Path.StartsWith($normDir, [System.StringComparison]::OrdinalIgnoreCase)) {
        Stop-Process -Id $ep.Id -Force -ErrorAction SilentlyContinue
      }
    }
    Start-Sleep -Milliseconds 500
  } catch {}
}

#
# Prueft, ob eine Node.js-Binary existiert, mindestens Major-Version 20 besitzt und npm mitbringt.
# Parameter: $nodePath - Vollstaendiger Dateipfad zu `node.exe`.
# Rueckgabe: $true bei gueltiger Runtime, sonst $false.
#
function Test-ValidNode([string]$nodePath) {
  # Leere Pfade sofort ablehnen
  if ([string]::IsNullOrWhiteSpace($nodePath)) { return $false }
  # Pruefen, ob die angegebene Datei physisch auf der Platte liegt
  if (-not (Test-Path -LiteralPath $nodePath -PathType Leaf)) { return $false }

  $nodeDir = Split-Path -Parent $nodePath
  $npmCli = Join-Path $nodeDir "node_modules\npm\bin\npm-cli.js"
  # Sicherstellen, dass npm direkt neben dieser Node-Installation verfuegbar ist
  if (-not (Test-Path -LiteralPath $npmCli -PathType Leaf)) { return $false }

  # Versionsabfrage geschuetzt ausfuehren, da blockierte oder defekte Binaries Ausnahmen werfen koennen
  try {
    $verOut = (& $nodePath -p "process.versions.node" 2>$null | Out-String).Trim()
    # Fehlerhaften Aufruf oder leere Ausgabe als ungueltig werten
    if ($LASTEXITCODE -ne 0 -or [string]::IsNullOrWhiteSpace($verOut)) { return $false }
    $major = [int]($verOut.Split(".")[0])
    return ($major -ge 20)
  } catch {
    return $false
  }
}

#
# Kopiert einen Verzeichnisinhalt rekursiv in ein Zielverzeichnis.
# Wird als Fallback genutzt, wenn `Move-Item` ueber unterschiedliche Laufwerke (z. B. Temp auf C: nach D:) fehlschlaegt.
# Parameter: $srcDir - Quellordner, $destDir - Zielordner.
#
function Copy-DirectoryContents([string]$srcDir, [string]$destDir) {
  New-Item -ItemType Directory -Force -Path $destDir | Out-Null
  # Alle direkten Dateien und Unterordner des entpackten Verzeichnisses rekursiv uebertragen
  Get-ChildItem -LiteralPath $srcDir -Force | ForEach-Object {
    Copy-Item -LiteralPath $_.FullName -Destination $destDir -Recurse -Force
  }
}

#
# Liefert eine gepruefte Node.js-20+-Runtime ohne Admin-Rechte.
# Suchstrategie: 1. lokale portable Runtime unter `runtime\node`, 2. System-Installationen,
# 3. Download des offiziellen Node-v22-ZIP-Archivs mit Fail-Closed-SHA-256-Verifizierung.
# Parameter: $targetInstallDir - Installationszielordner, $tempRoot - Temporaeres Arbeitsverzeichnis.
# Rueckgabe: Absoluter Pfad zur geprueften `node.exe`.
#
function Ensure-NodeRuntime([string]$targetInstallDir, [string]$tempRoot) {
  $runtimeNodeDir = Join-Path $targetInstallDir "runtime\node"
  $localNodeExe = Join-Path $runtimeNodeDir "node.exe"
  # 1. Bereits eingerichtete lokale Node-Runtime bevorzugen
  if (Test-ValidNode $localNodeExe) {
    return $localNodeExe
  }

  $candidates = @()
  $cmdNode = Get-Command node.exe -ErrorAction SilentlyContinue
  # 2a. Eventuell bereits im PATH verfuegbare node.exe vormerken
  if ($cmdNode -and $cmdNode.Source) { $candidates += $cmdNode.Source }
  # 2b. Systemweite Standardinstallation unter Programme vormerken
  if ($env:ProgramFiles) { $candidates += (Join-Path $env:ProgramFiles "nodejs\node.exe") }
  # 2c. Benutzerbezogene Installation unter AppData\Local\Programs vormerken
  if ($env:LOCALAPPDATA) { $candidates += (Join-Path $env:LOCALAPPDATA "Programs\nodejs\node.exe") }

  # Alle gesammelten System-Kandidaten der Reihe nach validieren
  foreach ($candidate in $candidates) {
    # Ersten gueltigen Node-20+-Treffer direkt verwenden
    if (Test-ValidNode $candidate) {
      return $candidate
    }
  }

  # Architektur erkennen (beachtet auch WOW64-PowerShell unter Windows ARM64 via PROCESSOR_ARCHITEW6432)
  $rawArch = "$($env:PROCESSOR_ARCHITECTURE)$($env:PROCESSOR_ARCHITEW6432)"
  $arch = if ($rawArch -match "ARM64") { "arm64" } else { "x64" }

  Write-Info "Node.js 20+ wird f${ue}r diesen Benutzer automatisch eingerichtet (ohne Admin-Rechte)..."

  # Fest verifizierte offizielle SHA-256-Pruefsummen fuer Node.js v22.14.0 als Fail-Closed-Anker
  $pinnedHashes = @{
    "x64"   = "55b639295920b219bb2acbcfa00f90393a2789095b7323f79475c9f34795f217"
    "arm64" = "2d71f5f9b2fffa33baa108c07d74b0d24e0c3dd8f441d567772ae0e3dd4b1a22"
  }

  $fallbackVer = "v22.14.0"
  $nodeFileName = "node-$fallbackVer-win-$arch.zip"
  $nodeUrl = "https://nodejs.org/dist/$fallbackVer/$nodeFileName"
  $expectedHash = ""

  # Aktuellen v22-Release-Hash aus der offiziellen SHASUMS256.txt von nodejs.org ermitteln
  try {
    $shaResp = Invoke-WebRequest -UseBasicParsing -Uri "https://nodejs.org/dist/latest-v22.x/SHASUMS256.txt"
    $pattern = "(?m)^([0-9a-fA-F]{64})\s+\*?(node-(v22\.\d+\.\d+)-win-$arch\.zip)\r?$"
    # Wenn das passende Windows-ZIP in SHASUMS256.txt steht, Version, URL und erwarteten Hash uebernehmen
    if ($shaResp.Content -match $pattern) {
      $expectedHash = $Matches[1].ToLowerInvariant()
      $nodeFileName = $Matches[2]
      $resolvedVer = $Matches[3]
      $nodeUrl = "https://nodejs.org/dist/$resolvedVer/$nodeFileName"
    }
  } catch {
    # Fallback auf gepinntes LTS-Release v22.14.0 und dessen offizielle SHASUMS256.txt
    try {
      $shaResp2 = Invoke-WebRequest -UseBasicParsing -Uri "https://nodejs.org/dist/$fallbackVer/SHASUMS256.txt"
      $pattern2 = "(?m)^([0-9a-fA-F]{64})\s+\*?$([regex]::Escape($nodeFileName))\r?$"
      # Erwarteten Hash fuer das gepinnte Archiv extrahieren
      if ($shaResp2.Content -match $pattern2) {
        $expectedHash = $Matches[1].ToLowerInvariant()
      }
    } catch {}
  }

  # Falls kein Online-SHASUMS256 geladen werden konnte, gepinnten v22.14.0-Hash erzwingen (Fail-Closed)
  if ([string]::IsNullOrWhiteSpace($expectedHash)) {
    $expectedHash = $pinnedHashes[$arch]
  }
  # Ohne vertrauenswuerdige Pruefsumme niemals ein Binary herunterladen bzw. ausfuehren
  if ([string]::IsNullOrWhiteSpace($expectedHash)) {
    throw "Keine vertrauensw${ue}rdige SHA-256-Pr${ue}fsumme f${ue}r Node.js ermittelt."
  }

  $nodeZipPath = Join-Path $tempRoot $nodeFileName
  Write-Info "Lade Node.js Runtime ($nodeFileName)..."
  Invoke-WebRequest -UseBasicParsing -Uri $nodeUrl -OutFile $nodeZipPath

  # Download immer gegen den erwarteten SHA-256-Hash verifizieren
  $actualHash = (Get-FileHash -LiteralPath $nodeZipPath -Algorithm SHA256).Hash.ToLowerInvariant()
  # Bei Hash-Abweichung oder fehlendem Hash sofort mit Sicherheitsfehler abbrechen
  if ([string]::IsNullOrWhiteSpace($actualHash) -or $actualHash -ne $expectedHash) {
    throw "SHA-256 Pr${ue}fung f${ue}r Node.js fehlgeschlagen ($actualHash != $expectedHash)."
  }

  $nodeExtractDir = Join-Path $tempRoot "node-extract"
  New-Item -ItemType Directory -Force -Path $nodeExtractDir | Out-Null
  Add-Type -AssemblyName System.IO.Compression.FileSystem
  [System.IO.Compression.ZipFile]::ExtractToDirectory($nodeZipPath, $nodeExtractDir)

  # Entpackten Node-Unterordner suchen, der direkt `node.exe` enthaelt
  $extractedSubdir = Get-ChildItem -LiteralPath $nodeExtractDir -Directory | Where-Object {
    Test-Path -LiteralPath (Join-Path $_.FullName "node.exe")
  } | Select-Object -First 1

  # Beschaedigtes oder unerwartet strukturiertes Archiv abfangen
  if (-not $extractedSubdir) {
    throw "Entpacktes Node.js Verzeichnis enth${ae}lt keine node.exe."
  }

  # Eventuell kaputte Altreste vor dem Verschieben entfernen
  if (Test-Path -LiteralPath $runtimeNodeDir) {
    Remove-Item -LiteralPath $runtimeNodeDir -Recurse -Force -ErrorAction SilentlyContinue
  }
  New-Item -ItemType Directory -Force -Path (Split-Path -Parent $runtimeNodeDir) | Out-Null
  # Entpacktes Verzeichnis moeglichst atomar verschieben; bei Laufwerksgrenzen auf Kopie ausweichen
  try {
    Move-Item -LiteralPath $extractedSubdir.FullName -Destination $runtimeNodeDir -Force
  } catch {
    Copy-DirectoryContents $extractedSubdir.FullName $runtimeNodeDir
  }

  # Abschliessende Integritaetspruefung der portablen Node-Installation
  if (-not (Test-ValidNode $localNodeExe)) {
    throw "Automatische Einrichtung von Node.js fehlgeschlagen."
  }

  return $localNodeExe
}

#
# Fragt den Nutzer einmalig nach einem Desktop-Button (nur in interaktiven Sitzungen, sonst sicher 'yes').
# Nutzt primaer ein Windows-Forms-Dialogfenster im Vordergrund und faellt bei Headless-/SSH-Sitzungen
# auf eine Konsolenabfrage via `Read-Host` zurueck.
# Rueckgabe: `"yes"` oder `"no"`.
#
function Ask-DesktopShortcut() {
  # Nicht-interaktive Umgebungen (CI, Dienst, SSH ohne GUI) niemals blockieren
  if (-not [Environment]::UserInteractive) {
    return "yes"
  }

  # Grafischen Ja/Nein-Dialog anzeigen und bei Fehlschlag (z. B. Server Core) auf Konsole ausweichen
  try {
    Add-Type -AssemblyName System.Windows.Forms
    $owner = New-Object System.Windows.Forms.Form
    # Unsichtbares TopMost-Hilfsfenster nach Anzeige sauber freigeben
    try {
      $owner.TopMost = $true
      $owner.ShowInTaskbar = $false
      $owner.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
      $promptText = "Soll ein Desktop-Button f${ue}r Kontakt-Import erstellt werden?"
      $res = [System.Windows.Forms.MessageBox]::Show(
        $owner,
        $promptText,
        "Kontakt-Import Installation",
        [System.Windows.Forms.MessageBoxButtons]::YesNo,
        [System.Windows.Forms.MessageBoxIcon]::Question
      )
      # Klick auf Ja gibt 'yes' zurueck, sonst 'no'
      if ($res -eq [System.Windows.Forms.DialogResult]::Yes) {
        return "yes"
      }
      return "no"
    } finally {
      # Hilfsfenster-Ressource immer freigeben, wenn sie angelegt wurde
      if ($owner) { $owner.Dispose() }
    }
  } catch {
    # Wenn stdin umgeleitet ist (z. B. Pipe), ohne Blockierung mit 'yes' fortfahren
    try {
      # Umgeleiteten Eingabestrom erkennen, damit Read-Host nicht blockiert
      if ([Console]::IsInputRedirected) { return "yes" }
    } catch {}
    $ans = Read-Host "Soll ein Desktop-Button erstellt werden? (Ja / Nein) [Ja]"
    $norm = "$ans".Trim().ToLowerInvariant()
    # Explizite Ablehnung erkennen; leere Eingabe und alles andere bestaetigt
    if ($norm -eq "n" -or $norm -eq "no" -or $norm -eq "nein") {
      return "no"
    }
    return "yes"
  }
}

#
# Ermittelt den absoluten Pfad zur installierten Electron-Programmdatei (`electron.exe`).
# Prueft sowohl das Root-Workspace-Hoisting (`node_modules\electron`) als auch die lokale
# Ablage unter `apps\desktop\node_modules\electron` inklusive `path.txt` und Fallback `dist\electron.exe`.
# Parameter: $targetInstallDir - Installationszielordner.
# Rueckgabe: Absoluter Pfad zu `electron.exe`.
#
function Resolve-ElectronExe([string]$targetInstallDir) {
  $minBytes = 10485760
  $candidates = @(
    (Join-Path $targetInstallDir "node_modules\electron"),
    (Join-Path $targetInstallDir "apps\desktop\node_modules\electron")
  )
  # Beide moeglichen Installationsorte von electron durchsuchen
  foreach ($electronDir in $candidates) {
    # Zuerst pruefen, ob das Paket-Verzeichnis ueberhaupt existiert
    if (-not (Test-Path -LiteralPath $electronDir -PathType Container)) { continue }
    $pathTxt = Join-Path $electronDir "path.txt"
    # Bevorzugt den in path.txt hinterlegten relativen Binary-Pfad auswerten
    if (Test-Path -LiteralPath $pathTxt -PathType Leaf) {
      $rel = (Get-Content -LiteralPath $pathTxt -Raw -ErrorAction SilentlyContinue)
      # Nur nicht-leere Pfadangaben gegen das dist-Verzeichnis aufloesen
      if (-not [string]::IsNullOrWhiteSpace($rel)) {
        $relWin = $rel.Trim().Replace("/", "\")
        $full = Join-Path (Join-Path $electronDir "dist") $relWin
        # Treffer nur akzeptieren, wenn die Datei existiert und mindestens 10 MB gross ist (nicht abgeschnitten)
        if ((Test-Path -LiteralPath $full -PathType Leaf) -and ((Get-Item -LiteralPath $full).Length -ge $minBytes)) {
          return $full
        }
      }
    }
    $fallback = Join-Path $electronDir "dist\electron.exe"
    # Fallback auf den Standardpfad dist\electron.exe inklusive 10-MB-Mindestgroessenpruefung
    if ((Test-Path -LiteralPath $fallback -PathType Leaf) -and ((Get-Item -LiteralPath $fallback).Length -ge $minBytes)) {
      return $fallback
    }
  }
  throw "Electron-Binary (electron.exe) wurde im Installationsordner nicht gefunden oder ist unvollst${ae}ndig."
}

#
# Erstellt bzw. aktualisiert die Windows-Verknuepfungen im Startmenue und optional auf dem Desktop
# direkt prozessintern ueber `WScript.Shell` COM. Dadurch muss kein Kindprozess `powershell.exe`
# gestartet werden, was AV-/ASR-Blockierungen ("Zugriff verweigert") zuverlaessig verhindert.
# Parameter:
#   $targetInstallDir - Installationszielordner
#   $electronExe      - Absoluter Pfad zu `electron.exe`
#   $shortcutMode     - `"yes"`, `"no"` oder `"keep"` (nur bestehende Desktop-Icons aktualisieren)
# Rueckgabe: `$true`, wenn der Desktop-Button erstellt oder aktualisiert wurde, sonst `$false`.
#
function Set-WindowsShortcuts([string]$targetInstallDir, [string]$electronExe, [string]$shortcutMode) {
  $desktopAppDir = Join-Path $targetInstallDir "apps\desktop"
  $icoPath = Join-Path $desktopAppDir "build\icon.ico"
  # COM-Aufruf absichern, damit Verknuepfungsfehler niemals die gesamte Installation abbrechen
  try {
    $shell = New-Object -ComObject WScript.Shell
    $programs = [Environment]::GetFolderPath("Programs")
    # Startmenue-Verknuepfung stets anlegen bzw. aktualisieren, wenn der Pfad ermittelbar ist
    if (-not [string]::IsNullOrWhiteSpace($programs)) {
      $startLnk = Join-Path $programs "Kontakt-Import.lnk"
      $scStart = $shell.CreateShortcut($startLnk)
      $scStart.TargetPath = $electronExe
      $scStart.Arguments = "`"$desktopAppDir`""
      $scStart.WorkingDirectory = $desktopAppDir
      $scStart.Description = "Kontakt-Import - Outlook Kontakte in einem Klick"
      # Icon nur setzen, wenn die .ico-Datei im Desktop-Ordner vorhanden ist
      if (Test-Path -LiteralPath $icoPath -PathType Leaf) { $scStart.IconLocation = $icoPath }
      $scStart.Save()
    }

    $desktop = [Environment]::GetFolderPath("Desktop")
    # Ohne gueltigen Desktop-Pfad kann kein Desktop-Button erstellt werden
    if ([string]::IsNullOrWhiteSpace($desktop)) {
      return $false
    }
    $lnkPath = Join-Path $desktop "Kontakt-Import.lnk"
    $shouldDesktop = ($shortcutMode -eq "yes") -or (($shortcutMode -eq "keep") -and (Test-Path -LiteralPath $lnkPath))
    # Desktop-Verknuepfung nur bei explizitem Wunsch ('yes') oder bestehendem Symbol ('keep') schreiben
    if ($shouldDesktop) {
      $scDesktop = $shell.CreateShortcut($lnkPath)
      $scDesktop.TargetPath = $electronExe
      $scDesktop.Arguments = "`"$desktopAppDir`""
      $scDesktop.WorkingDirectory = $desktopAppDir
      $scDesktop.Description = "Kontakt-Import - Outlook Kontakte in einem Klick"
      # Eigenes Anwendungsicon hinterlegen, sofern vorhanden
      if (Test-Path -LiteralPath $icoPath -PathType Leaf) { $scDesktop.IconLocation = $icoPath }
      $scDesktop.Save()
      return $true
    }
    return $false
  } catch {
    Write-Info "Hinweis: Verkn${ue}pfung konnte nicht automatisch erstellt werden: $($_.Exception.Message)"
    return $false
  }
}

$tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("kontakt-import-setup-" + [guid]::NewGuid().ToString("N"))

# Hauptablauf in try/catch/finally kapseln, damit Temp-Dateien bei jedem Ausgang aufgeraeumt werden
try {
  New-Item -ItemType Directory -Force -Path $tempRoot | Out-Null
  New-Item -ItemType Directory -Force -Path $InstallDir | Out-Null

  Write-Host ""
  Write-Host "====================================================" -ForegroundColor Cyan
  Write-Host "  Kontakt-Import - Automatische Windows-Installation" -ForegroundColor Cyan
  Write-Host "====================================================" -ForegroundColor Cyan
  Write-Host ""

  Stop-RunningAppInstances $InstallDir $effectiveWaitPid

  $nodeExe = Ensure-NodeRuntime $InstallDir $tempRoot
  $nodeDir = Split-Path -Parent $nodeExe
  $env:PATH = "$nodeDir;$env:PATH"

  $ticks = (Get-Date).Ticks
  $repoZipUrl = "https://github.com/nicolasb-wq/Kontakt-Import/archive/refs/heads/main.zip?t=$ticks"
  $repoZipPath = Join-Path $tempRoot "kontakt-import.zip"
  $repoExtractDir = Join-Path $tempRoot "repo-extract"

  Write-Info "Lade neueste Version von Kontakt-Import von GitHub..."
  Invoke-WebRequest -UseBasicParsing -Uri $repoZipUrl -OutFile $repoZipPath

  New-Item -ItemType Directory -Force -Path $repoExtractDir | Out-Null
  Add-Type -AssemblyName System.IO.Compression.FileSystem
  [System.IO.Compression.ZipFile]::ExtractToDirectory($repoZipPath, $repoExtractDir)

  # Entpackten GitHub-Archiv-Unterordner ueber die enthaltene `bin\install.mjs` lokalisieren
  $sourceDir = Get-ChildItem -LiteralPath $repoExtractDir -Directory | Where-Object {
    Test-Path -LiteralPath (Join-Path $_.FullName "bin\install.mjs")
  } | Select-Object -First 1

  # Abbruch bei unvollstaendigem oder unerwartetem ZIP-Inhalt
  if (-not $sourceDir) {
    throw "Heruntergeladenes Archiv ist unvollst${ae}ndig (bin\install.mjs fehlt)."
  }

  # Falls weder CLI-Flag noch Umgebungsvariable einen gueltigen Shortcut-Modus setzen, einmalig nachfragen
  if ($effectiveShortcut -notin @("yes", "no", "keep")) {
    $effectiveShortcut = Ask-DesktopShortcut
  }

  $installMjs = Join-Path $sourceDir.FullName "bin\install.mjs"
  $mjsArgs = @(
    "--desktop-shortcut=$effectiveShortcut",
    "--install-dir=$InstallDir",
    "--skip-win-shortcuts"
  )
  # Optionale Flag-Weitergabe, um den automatischen Start der Desktop-App zu unterdruecken
  if ($effectiveNoLaunch) {
    $mjsArgs += "--no-launch"
  }

  # Stoerende globale npm/Electron-Variablen vor dem Aufruf von `bin/install.mjs` bereinigen
  Remove-Item Env:ELECTRON_SKIP_BINARY_DOWNLOAD -ErrorAction SilentlyContinue
  Remove-Item Env:ELECTRON_OVERRIDE_DIST_PATH -ErrorAction SilentlyContinue
  Remove-Item Env:npm_config_platform -ErrorAction SilentlyContinue
  Remove-Item Env:npm_config_arch -ErrorAction SilentlyContinue

  & $nodeExe $installMjs @mjsArgs
  # Fehlercode aus `bin/install.mjs` unveraendert als Installationsabbruch weiterreichen
  if ($LASTEXITCODE -ne 0) {
    throw "Die Installation wurde mit Fehlercode $LASTEXITCODE beendet."
  }

  # Explizit pruefen, ob der Build wirklich abgeschlossen wurde (verhindert stille Vorab-Exits von Node)
  $rendererIndex = Join-Path $InstallDir "apps\desktop\dist\index.html"
  $electronMain = Join-Path $InstallDir "apps\desktop\dist-electron\main.js"
  if (-not (Test-Path -LiteralPath $rendererIndex -PathType Leaf) -or -not (Test-Path -LiteralPath $electronMain -PathType Leaf)) {
    throw "Die Desktop-Anwendung wurde nicht vollst${ae}ndig gebaut (dist\index.html oder dist-electron\main.js fehlt)."
  }

  # Schritt [4/4] direkt im laufenden PowerShell-Prozess erledigen (0 Kind-powershell.exe-Aufrufe)
  Write-Host "[4/4] Schlie${sz}e Einrichtung ab..."
  $electronExe = Resolve-ElectronExe $InstallDir
  $createdDesktop = Set-WindowsShortcuts $InstallDir $electronExe $effectiveShortcut
  # Status der Desktop-Verknuepfung passend zur Benutzerentscheidung protokollieren
  if ($createdDesktop) {
    Write-Host "[OK] Desktop-Button 'Kontakt-Import' erstellt."
  } elseif ($effectiveShortcut -eq "no") {
    Write-Host "- Kein Desktop-Button erstellt."
  }

  # Anwendung direkt starten, sofern NoLaunch nicht gesetzt wurde
  if (-not $effectiveNoLaunch) {
    $desktopAppDir = Join-Path $InstallDir "apps\desktop"
    Write-Host "[OK] Starte Kontakt-Import..."
    Start-Process -FilePath $electronExe -ArgumentList "`"$desktopAppDir`"" -WorkingDirectory $desktopAppDir
  }

  Write-Host ""
  Write-Host "Fertig! Kontakt-Import ist einsatzbereit."
  Write-Host ""
} catch {
  # Fehler verstaendlich in Rot ausgeben und fuer aufrufende Skripte/CI weiterwerfen
  Write-Host ""
  Write-Host "[Kontakt-Import] FEHLER: $($_.Exception.Message)" -ForegroundColor Red
  Write-Host ""
  throw
} finally {
  # Temporaeres Setup-Verzeichnis immer loeschen
  if (Test-Path -LiteralPath $tempRoot) {
    Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
  }
  # Beim Auto-Updater hinterlassene temporaere Update-Skriptordner selbststaendig entfernen
  if ($env:KI_SELF_DELETE -eq "1") {
    # Zuerst den kompletten von updater.ts erstellten Temp-Ordner bereinigen, sonst zumindest die Skriptdatei
    if (-not [string]::IsNullOrWhiteSpace($env:KI_CLEANUP_DIR) -and (Test-Path -LiteralPath $env:KI_CLEANUP_DIR)) {
      Remove-Item -LiteralPath $env:KI_CLEANUP_DIR -Recurse -Force -ErrorAction SilentlyContinue
    } elseif ($PSCommandPath -and (Test-Path -LiteralPath $PSCommandPath)) {
      Remove-Item -LiteralPath $PSCommandPath -Force -ErrorAction SilentlyContinue
    }
  }
}
