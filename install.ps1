# Kontakt-Import - Zero-Prerequisite Windows Installer & Updater
param(
  [string]$InstallDir = "",
  [string]$DesktopShortcut = "",
  [switch]$NoLaunch,
  [int]$WaitPid = 0
)

$ErrorActionPreference = "Stop"
$ProgressPreference = "SilentlyContinue"

# Umlauts via [char] so this script stays 100% pure ASCII without BOM
$ae = [char]0x00E4
$oe = [char]0x00F6
$ue = [char]0x00FC
$sz = [char]0x00DF

try {
  [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
} catch {}
try {
  # 12288 = Tls13 (optional on older .NET Frameworks)
  [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor 12288
} catch {}

if ([string]::IsNullOrWhiteSpace($InstallDir)) {
  if (-not [string]::IsNullOrWhiteSpace($env:KI_INSTALL_DIR)) {
    $InstallDir = $env:KI_INSTALL_DIR.Trim()
  } elseif (-not [string]::IsNullOrWhiteSpace($env:LOCALAPPDATA)) {
    $InstallDir = Join-Path $env:LOCALAPPDATA "Kontakt-Import"
  } else {
    $InstallDir = Join-Path $HOME "AppData\Local\Kontakt-Import"
  }
}

$effectiveShortcut = $DesktopShortcut
if ([string]::IsNullOrWhiteSpace($effectiveShortcut) -and -not [string]::IsNullOrWhiteSpace($env:KI_DESKTOP_SHORTCUT)) {
  $effectiveShortcut = $env:KI_DESKTOP_SHORTCUT.Trim()
}
$effectiveShortcut = $effectiveShortcut.Trim().ToLowerInvariant()

$effectiveNoLaunch = $NoLaunch.IsPresent -or ($env:KI_NO_LAUNCH -eq "1")
$effectiveWaitPid = $WaitPid
if ($effectiveWaitPid -le 0 -and $env:KI_WAIT_PID -match "^\d+$") {
  $effectiveWaitPid = [int]$env:KI_WAIT_PID
}

function Write-Info([string]$msg) {
  Write-Host "[Kontakt-Import] $msg" -ForegroundColor Cyan
}

function Stop-RunningAppInstances([string]$targetDir, [int]$parentPid) {
  if ($parentPid -gt 0) {
    for ($i = 0; $i -lt 60; $i++) {
      $p = Get-Process -Id $parentPid -ErrorAction SilentlyContinue
      if (-not $p) { break }
      Start-Sleep -Milliseconds 250
    }
  }

  $normDir = ""
  try {
    $normDir = [System.IO.Path]::GetFullPath($targetDir).TrimEnd("\")
  } catch {
    $normDir = $targetDir.TrimEnd("\")
  }

  if ([string]::IsNullOrWhiteSpace($normDir)) { return }

  try {
    $procs = Get-CimInstance Win32_Process -Filter "Name='electron.exe'" -ErrorAction SilentlyContinue
    if ($procs) {
      foreach ($proc in $procs) {
        if ($proc.ExecutablePath -and $proc.ExecutablePath.StartsWith($normDir, [System.StringComparison]::OrdinalIgnoreCase)) {
          Stop-Process -Id $proc.ProcessId -Force -ErrorAction SilentlyContinue
        }
      }
      Start-Sleep -Milliseconds 500
      return
    }
  } catch {}

  try {
    $electronProcs = Get-Process -Name "electron" -ErrorAction SilentlyContinue
    foreach ($ep in $electronProcs) {
      if ($ep.Path -and $ep.Path.StartsWith($normDir, [System.StringComparison]::OrdinalIgnoreCase)) {
        Stop-Process -Id $ep.Id -Force -ErrorAction SilentlyContinue
      }
    }
    Start-Sleep -Milliseconds 500
  } catch {}
}

function Test-ValidNode([string]$nodePath) {
  if ([string]::IsNullOrWhiteSpace($nodePath)) { return $false }
  if (-not (Test-Path -LiteralPath $nodePath -PathType Leaf)) { return $false }

  $nodeDir = Split-Path -Parent $nodePath
  $npmCli = Join-Path $nodeDir "node_modules\npm\bin\npm-cli.js"
  if (-not (Test-Path -LiteralPath $npmCli -PathType Leaf)) { return $false }

  try {
    $verOut = (& $nodePath -p "process.versions.node" 2>$null | Out-String).Trim()
    if ($LASTEXITCODE -ne 0 -or [string]::IsNullOrWhiteSpace($verOut)) { return $false }
    $major = [int]($verOut.Split(".")[0])
    return ($major -ge 20)
  } catch {
    return $false
  }
}

function Copy-DirectoryContents([string]$srcDir, [string]$destDir) {
  New-Item -ItemType Directory -Force -Path $destDir | Out-Null
  Get-ChildItem -LiteralPath $srcDir -Force | ForEach-Object {
    Copy-Item -LiteralPath $_.FullName -Destination $destDir -Recurse -Force
  }
}

function Ensure-NodeRuntime([string]$targetInstallDir, [string]$tempRoot) {
  $runtimeNodeDir = Join-Path $targetInstallDir "runtime\node"
  $localNodeExe = Join-Path $runtimeNodeDir "node.exe"
  if (Test-ValidNode $localNodeExe) {
    return $localNodeExe
  }

  $candidates = @()
  $cmdNode = Get-Command node.exe -ErrorAction SilentlyContinue
  if ($cmdNode -and $cmdNode.Source) { $candidates += $cmdNode.Source }
  if ($env:ProgramFiles) { $candidates += (Join-Path $env:ProgramFiles "nodejs\node.exe") }
  if ($env:LOCALAPPDATA) { $candidates += (Join-Path $env:LOCALAPPDATA "Programs\nodejs\node.exe") }

  foreach ($candidate in $candidates) {
    if (Test-ValidNode $candidate) {
      return $candidate
    }
  }

  $rawArch = "$($env:PROCESSOR_ARCHITECTURE)$($env:PROCESSOR_ARCHITEW6432)"
  $arch = if ($rawArch -match "ARM64") { "arm64" } else { "x64" }

  Write-Info "Node.js 20+ wird f${ue}r diesen Benutzer automatisch eingerichtet (ohne Admin-Rechte)..."

  $fallbackVer = "v22.14.0"
  $nodeFileName = "node-$fallbackVer-win-$arch.zip"
  $nodeUrl = "https://nodejs.org/dist/$fallbackVer/$nodeFileName"
  $expectedHash = ""

  try {
    $shaResp = Invoke-WebRequest -UseBasicParsing -Uri "https://nodejs.org/dist/latest-v22.x/SHASUMS256.txt"
    $pattern = "(?m)^([0-9a-fA-F]{64})\s+\*?(node-(v22\.\d+\.\d+)-win-$arch\.zip)\r?$"
    if ($shaResp.Content -match $pattern) {
      $expectedHash = $Matches[1].ToLowerInvariant()
      $nodeFileName = $Matches[2]
      $resolvedVer = $Matches[3]
      $nodeUrl = "https://nodejs.org/dist/$resolvedVer/$nodeFileName"
    }
  } catch {
    # Fallback to pinned LTS release and try its SHASUMS256.txt
    try {
      $shaResp2 = Invoke-WebRequest -UseBasicParsing -Uri "https://nodejs.org/dist/$fallbackVer/SHASUMS256.txt"
      $pattern2 = "(?m)^([0-9a-fA-F]{64})\s+\*?$([regex]::Escape($nodeFileName))\r?$"
      if ($shaResp2.Content -match $pattern2) {
        $expectedHash = $Matches[1].ToLowerInvariant()
      }
    } catch {}
  }

  $nodeZipPath = Join-Path $tempRoot $nodeFileName
  Write-Info "Lade Node.js Runtime ($nodeFileName)..."
  Invoke-WebRequest -UseBasicParsing -Uri $nodeUrl -OutFile $nodeZipPath

  if (-not [string]::IsNullOrWhiteSpace($expectedHash)) {
    $actualHash = (Get-FileHash -LiteralPath $nodeZipPath -Algorithm SHA256).Hash.ToLowerInvariant()
    if ($actualHash -ne $expectedHash) {
      throw "SHA-256 Pr${ue}fung f${ue}r Node.js fehlgeschlagen ($actualHash != $expectedHash)."
    }
  }

  $nodeExtractDir = Join-Path $tempRoot "node-extract"
  New-Item -ItemType Directory -Force -Path $nodeExtractDir | Out-Null
  Add-Type -AssemblyName System.IO.Compression.FileSystem
  [System.IO.Compression.ZipFile]::ExtractToDirectory($nodeZipPath, $nodeExtractDir)

  $extractedSubdir = Get-ChildItem -LiteralPath $nodeExtractDir -Directory | Where-Object {
    Test-Path -LiteralPath (Join-Path $_.FullName "node.exe")
  } | Select-Object -First 1

  if (-not $extractedSubdir) {
    throw "Entpacktes Node.js Verzeichnis enth${ae}lt keine node.exe."
  }

  if (Test-Path -LiteralPath $runtimeNodeDir) {
    Remove-Item -LiteralPath $runtimeNodeDir -Recurse -Force -ErrorAction SilentlyContinue
  }
  New-Item -ItemType Directory -Force -Path (Split-Path -Parent $runtimeNodeDir) | Out-Null
  try {
    Move-Item -LiteralPath $extractedSubdir.FullName -Destination $runtimeNodeDir -Force
  } catch {
    Copy-DirectoryContents $extractedSubdir.FullName $runtimeNodeDir
  }

  if (-not (Test-ValidNode $localNodeExe)) {
    throw "Automatische Einrichtung von Node.js fehlgeschlagen."
  }

  return $localNodeExe
}

function Ask-DesktopShortcut() {
  try {
    Add-Type -AssemblyName System.Windows.Forms
    $owner = New-Object System.Windows.Forms.Form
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
      if ($res -eq [System.Windows.Forms.DialogResult]::Yes) {
        return "yes"
      }
      return "no"
    } finally {
      if ($owner) { $owner.Dispose() }
    }
  } catch {
    $ans = Read-Host "Soll ein Desktop-Button erstellt werden? (Ja / Nein) [Ja]"
    $norm = "$ans".Trim().ToLowerInvariant()
    if ($norm -eq "n" -or $norm -eq "no" -or $norm -eq "nein") {
      return "no"
    }
    return "yes"
  }
}

$tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("kontakt-import-setup-" + [guid]::NewGuid().ToString("N"))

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

  $sourceDir = Get-ChildItem -LiteralPath $repoExtractDir -Directory | Where-Object {
    Test-Path -LiteralPath (Join-Path $_.FullName "bin\install.mjs")
  } | Select-Object -First 1

  if (-not $sourceDir) {
    throw "Heruntergeladenes Archiv ist unvollst${ae}ndig (bin\install.mjs fehlt)."
  }

  if ($effectiveShortcut -notin @("yes", "no", "keep")) {
    $effectiveShortcut = Ask-DesktopShortcut
  }

  $installMjs = Join-Path $sourceDir.FullName "bin\install.mjs"
  $mjsArgs = @(
    "--desktop-shortcut=$effectiveShortcut",
    "--install-dir=$InstallDir"
  )
  if ($effectiveNoLaunch) {
    $mjsArgs += "--no-launch"
  }

  & $nodeExe $installMjs @mjsArgs
  if ($LASTEXITCODE -ne 0) {
    throw "Die Installation wurde mit Fehlercode $LASTEXITCODE beendet."
  }
} catch {
  Write-Host ""
  Write-Host "[Kontakt-Import] FEHLER: $($_.Exception.Message)" -ForegroundColor Red
  Write-Host ""
  throw
} finally {
  if (Test-Path -LiteralPath $tempRoot) {
    Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
  }
}
