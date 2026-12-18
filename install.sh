#!/usr/bin/env bash
#
# @file install.sh
# @description Linux/macOS-Zero-Prerequisite-Installer und Auto-Updater für Kontakt-Import (`install.sh`).
#
# Architektur und Zusammenspiel:
# - Wird vom Nutzer als Einzeiler (`curl ... | bash`) oder lokal über `apps/desktop/electron/updater.ts`
#   (`installGitHubUpdate`) im Hintergrund aufgerufen.
# - `updater.ts` übergibt beim Selbst-Update die Umgebungsvariablen `KI_INSTALL_DIR`,
#   `KI_DESKTOP_SHORTCUT=keep`, `KI_NO_LAUNCH`, `KI_WAIT_PID`, `KI_SELF_DELETE` und `KI_CLEANUP_DIR`.
#
# Ablauf:
# 1. Temporäres Arbeitsverzeichnis anlegen und Aufräum-Trap registrieren.
# 2. Optional auf Beendigung einer laufenden App-Instanz (`KI_WAIT_PID`) warten.
# 3. Vorhandene Node.js-20+-Runtime suchen oder eine portable Node-v22-Runtime per Fail-Closed-SHA-256 laden.
# 4. Aktuelles GitHub-Archiv (`main.tar.gz`) herunterladen, entpacken und `bin/install.mjs` ausführen.
#
set -euo pipefail

# Steuerparameter aus Umgebungsvariablen (von updater.ts oder manuellem Aufruf) mit sinnvollen Defaults einlesen
INSTALL_DIR="${KI_INSTALL_DIR:-$HOME/.kontakt-import}"
SHORTCUT_RAW="${KI_DESKTOP_SHORTCUT:-}"
NO_LAUNCH="${KI_NO_LAUNCH:-0}"
WAIT_PID="${KI_WAIT_PID:-}"
SELF_DELETE="${KI_SELF_DELETE:-0}"
CLEANUP_DIR="${KI_CLEANUP_DIR:-}"

# Isoliertes Temp-Verzeichnis für Downloads, Prüfsummen und entpackte Archive anlegen
TMP_DIR="$(mktemp -d "${TMPDIR:-/tmp}/kontakt-import-setup.XXXXXX")"

#
# Räumt temporäre Arbeitsverzeichnisse beim Beenden oder Abbruch des Skripts auf.
# Bei gesetztem `KI_SELF_DELETE=1` wird zusätzlich das von `updater.ts` angelegte Update-Temp-Verzeichnis gelöscht.
#
cleanup() {
  rm -rf "$TMP_DIR" >/dev/null 2>&1 || true
  # Beim Auto-Update das temporäre Skriptverzeichnis rückstandslos mit entfernen
  if [ "$SELF_DELETE" = "1" ] && [ -n "$CLEANUP_DIR" ] && [ -d "$CLEANUP_DIR" ]; then
    rm -rf "$CLEANUP_DIR" >/dev/null 2>&1 || true
  fi
}
trap cleanup EXIT INT TERM

#
# Wandelt eine Zeichenkette portabel in Kleinbuchstaben um.
# Wichtig für macOS, da dort standardmäßig Bash 3.2 ohne `${var,,}`-Syntax installiert ist.
# Parameter: $1 - Eingabezeichenkette
# Rückgabe: Kleingeschriebene Zeichenkette auf stdout
#
to_lower() {
  printf '%s' "$1" | tr '[:upper:]' '[:lower:]'
}

#
# Lädt eine Datei per HTTPS über `curl` oder alternativ `wget` herunter.
# Parameter: $1 - Quell-URL, $2 - Zieldateipfad
# Beendet das Skript mit Fehlercode 1, falls keines der beiden Werkzeuge verfügbar ist.
#
download_file() {
  local url="$1"
  local dest="$2"
  # Verfügbares Download-Werkzeug prüfen (curl bevorzugt, sonst wget)
  if command -v curl >/dev/null 2>&1; then
    curl -fsSL "$url" -o "$dest"
  elif command -v wget >/dev/null 2>&1; then
    wget -qO "$dest" "$url"
  else
    echo "[Kontakt-Import] Fehler: Weder curl noch wget ist installiert." >&2
    exit 1
  fi
}

#
# Berechnet die SHA-256-Prüfsumme einer lokalen Datei in Kleinbuchstaben.
# Parameter: $1 - Dateipfad
# Rückgabe: 64-stelliger Hex-Hash auf stdout oder leerer String, falls kein Hash-Tool vorhanden ist.
#
sha256_file() {
  local file="$1"
  # Linux stellt meist `sha256sum`, macOS dagegen `shasum -a 256` bereit
  if command -v sha256sum >/dev/null 2>&1; then
    sha256sum "$file" | awk '{print $1}' | tr '[:upper:]' '[:lower:]'
  elif command -v shasum >/dev/null 2>&1; then
    shasum -a 256 "$file" | awk '{print $1}' | tr '[:upper:]' '[:lower:]'
  else
    echo ""
  fi
}

#
# Liefert einen fest im Skript verankerten offiziellen SHA-256-Hash für Node.js v22.14.0.
# Dient als Fail-Closed-Sicherheitsanker, falls `SHASUMS256.txt` von nodejs.org vorübergehend nicht ladbar ist.
# Parameter: $1 - Plattform-Architektur-Schlüssel (z. B. `darwin-arm64`, `linux-x64`)
# Rückgabe: Erwarteter SHA-256-Hash auf stdout oder leerer String bei unbekannter Plattform.
#
pinned_node_sha256() {
  local key="$1"
  # Zuordnung der offiziellen Node.js-v22.14.0-Tarball-Prüfsummen nach Plattform
  case "$key" in
    darwin-arm64) echo "e9404633bc02a5162c5c573b1e2490f5fb44648345d64a958b17e325729a5e42" ;;
    darwin-x64)   echo "6698587713ab565a94a360e091df9f6d91c8fadda6d00f0cf6526e9b40bed250" ;;
    linux-arm64)  echo "8cf30ff7250f9463b53c18f89c6c606dfda70378215b2c905d0a9a8b08bd45e0" ;;
    linux-x64)    echo "9d942932535988091034dc94cc5f42b6dc8784d6366df3a36c4c9ccb3996f0c2" ;;
    *) echo "" ;;
  esac
}

#
# Prüft, ob eine Node.js-Binary ausführbar ist, mindestens Major-Version 20 besitzt und über `npm` verfügt.
# Parameter: $1 - Pfad zur `node`-Binary
# Rückgabecode: 0 bei gültiger Runtime, 1 sonst.
#
is_valid_node() {
  local node_bin="$1"
  # Abbruch, wenn kein Pfad übergeben wurde oder die Datei nicht ausführbar ist
  if [ -z "$node_bin" ] || [ ! -x "$node_bin" ]; then
    return 1
  fi
  local major
  major="$("$node_bin" -p 'process.versions.node.split(".")[0]' 2>/dev/null || true)"
  # Major-Version numerisch auf >= 20 prüfen
  if [ -z "$major" ] || ! [ "$major" -ge 20 ] 2>/dev/null; then
    return 1
  fi

  local bin_dir
  bin_dir="$(cd "$(dirname "$node_bin")" && pwd)"
  # Sicherstellen, dass `npm` entweder gebündelt neben Node oder global im PATH nutzbar ist
  if [ -f "$bin_dir/../lib/node_modules/npm/bin/npm-cli.js" ] || [ -f "$bin_dir/node_modules/npm/bin/npm-cli.js" ] || [ -x "$bin_dir/npm" ] || command -v npm >/dev/null 2>&1; then
    return 0
  fi
  return 1
}

#
# Wartet beim von `updater.ts` ausgelösten Selbst-Update bis zu 15 Sekunden darauf,
# dass sich der Elternprozess der App (`KI_WAIT_PID`) sauber beendet hat, bevor Dateien ersetzt werden.
#
wait_for_parent_pid() {
  # Nur warten, wenn eine gültige positive Eltern-PID gesetzt wurde
  if [ -n "$WAIT_PID" ] && [ "$WAIT_PID" -gt 0 ] 2>/dev/null; then
    local i=0
    # Maximal 60 * 0,25s = 15 Sekunden pollen, solange der Prozess noch lebt
    while [ "$i" -lt 60 ] && kill -0 "$WAIT_PID" 2>/dev/null; do
      sleep 0.25
      i=$((i + 1))
    done
  fi
}

#
# Stellt eine lauffähige Node.js-20+-Runtime bereit (Priorität: lokal in `runtime/node` -> System-PATH ->
# heruntergeladene portable v22-Runtime mit strenger SHA-256-Verifizierung).
# Rückgabe: Absoluter Pfad zur geprüften `node`-Binary auf stdout (Statusmeldungen gehen auf stderr).
#
ensure_node_runtime() {
  local runtime_dir="$INSTALL_DIR/runtime/node"
  local local_node="$runtime_dir/bin/node"

  # 1. Bereits früher heruntergeladene portable Runtime im Zielordner wiederverwenden
  if is_valid_node "$local_node"; then
    printf '%s' "$local_node"
    return 0
  fi

  # 2. Vorhandene System-Node.js-Installation prüfen und übernehmen, falls >= 20
  if command -v node >/dev/null 2>&1; then
    local sys_node
    sys_node="$(command -v node)"
    # System-Binary auf Version >= 20 und npm-Verfügbarkeit validieren
    if is_valid_node "$sys_node"; then
      printf '%s' "$sys_node"
      return 0
    fi
  fi

  local os_raw arch_raw os_name arch_name
  os_raw="$(uname -s)"
  # Betriebssystem auf Node.js-Distributionsnamen abbilden
  case "$os_raw" in
    Darwin) os_name="darwin" ;;
    Linux) os_name="linux" ;;
    *)
      echo "[Kontakt-Import] Nicht unterstütztes Betriebssystem: $os_raw" >&2
      exit 1
      ;;
  esac

  arch_raw="$(uname -m)"
  # CPU-Architektur auf Node.js-Architekturkürzel (`arm64` / `x64`) normieren
  case "$arch_raw" in
    arm64|aarch64) arch_name="arm64" ;;
    x86_64|amd64) arch_name="x64" ;;
    *)
      echo "[Kontakt-Import] Nicht unterstützte CPU-Architektur: $arch_raw" >&2
      exit 1
      ;;
  esac

  echo "[Kontakt-Import] Node.js 20+ wird automatisch eingerichtet..." >&2

  local fallback_ver="v22.14.0"
  local node_file="node-${fallback_ver}-${os_name}-${arch_name}.tar.gz"
  local node_url="https://nodejs.org/dist/${fallback_ver}/${node_file}"
  local expected_hash=""
  local sha_file="$TMP_DIR/SHASUMS256.txt"

  # Aktuellen v22-Release samt offiziellem SHA-256-Prüfsummentext von nodejs.org abrufen
  if download_file "https://nodejs.org/dist/latest-v22.x/SHASUMS256.txt" "$sha_file" 2>/dev/null; then
    local match_line
    match_line="$(grep -E "node-v22\.[0-9]+\.[0-9]+-${os_name}-${arch_name}\.tar\.gz$" "$sha_file" | head -n 1 || true)"
    # Falls ein passender Tarball-Eintrag gefunden wurde, Version, Dateiname und Prüfsumme übernehmen
    if [ -n "$match_line" ]; then
      expected_hash="$(printf '%s' "$match_line" | awk '{print $1}' | tr '[:upper:]' '[:lower:]')"
      node_file="$(printf '%s' "$match_line" | awk '{print $2}' | sed 's/^\*//')"
      local resolved_ver
      resolved_ver="$(printf '%s' "$node_file" | sed -E 's/^node-(v22\.[0-9]+\.[0-9]+)-.*/\1/')"
      node_url="https://nodejs.org/dist/${resolved_ver}/${node_file}"
    fi
  fi

  # Fallback auf fest gepinnten Hash für v22.14.0; ohne gültigen Hash niemals fortfahren (Fail-Closed)
  if [ -z "$expected_hash" ]; then
    expected_hash="$(pinned_node_sha256 "${os_name}-${arch_name}")"
  fi
  # Abbrechen, wenn weder online noch offline eine vertrauenswürdige Prüfsumme vorliegt
  if [ -z "$expected_hash" ]; then
    echo "[Kontakt-Import] Fehler: Keine vertrauenswürdige SHA-256-Prüfsumme für Node.js ermittelt." >&2
    exit 1
  fi

  local node_tar="$TMP_DIR/$node_file"
  echo "[Kontakt-Import] Lade Node.js Runtime ($node_file)..." >&2
  download_file "$node_url" "$node_tar"

  local actual_hash
  actual_hash="$(sha256_file "$node_tar")"
  # Sicherstellen, dass eine Prüfsumme berechnet werden konnte
  if [ -z "$actual_hash" ]; then
    echo "[Kontakt-Import] Fehler: Weder sha256sum noch shasum für die Sicherheitsprüfung verfügbar." >&2
    exit 1
  fi
  # Heruntergeladenes Node-Archiv strikt gegen den erwarteten SHA-256-Hash verifizieren
  if [ "$actual_hash" != "$expected_hash" ]; then
    echo "[Kontakt-Import] Fehler: SHA-256 Prüfung für Node.js fehlgeschlagen ($actual_hash != $expected_hash)." >&2
    exit 1
  fi

  local node_extract="$TMP_DIR/node-extract"
  mkdir -p "$node_extract"
  tar -xzf "$node_tar" -C "$node_extract"

  local extracted_root=""
  # Entpacktes Node-Unterverzeichnis leerzeichen-sicher über ein ausführbares `bin/node` identifizieren
  for dir_entry in "$node_extract"/*; do
    # Nur Verzeichnisse mit gültigem bin/node-Binary akzeptieren
    if [ -d "$dir_entry" ] && [ -x "$dir_entry/bin/node" ]; then
      extracted_root="$dir_entry"
      break
    fi
  done
  # Ungültiges oder leeres Archiv abfangen
  if [ -z "$extracted_root" ]; then
    echo "[Kontakt-Import] Fehler: Entpacktes Node.js Archiv ist ungültig." >&2
    exit 1
  fi

  rm -rf "$runtime_dir"
  mkdir -p "$(dirname "$runtime_dir")"
  mv "$extracted_root" "$runtime_dir"

  # Abschließende Funktionsprüfung der installierten portablen Runtime
  if ! is_valid_node "$local_node"; then
    echo "[Kontakt-Import] Fehler: Node.js Runtime konnte nicht gestartet werden." >&2
    exit 1
  fi

  printf '%s' "$local_node"
}

#
# Fragt den Benutzer einmalig, ob ein Desktop-Button (macOS `.app` / Linux `.desktop`) angelegt werden soll.
# Nutzt unter macOS bevorzugt einen grafischen Dialog via `osascript` und fällt sonst auf `/dev/tty` zurück,
# damit auch gepipte Aufrufe (`curl ... | bash`) interaktiv antworten können.
# Rückgabe: `'yes'` oder `'no'` auf stdout.
#
ask_desktop_shortcut() {
  # Unter macOS einen nativen Dialog anzeigen, sofern osascript verfügbar ist
  if [ "$(uname -s)" = "Darwin" ] && command -v osascript >/dev/null 2>&1; then
    local gui_choice
    gui_choice="$(osascript -e 'button returned of (display dialog "Soll ein Desktop-Button für Kontakt-Import erstellt werden?" buttons {"Nein", "Ja"} default button "Ja" with title "Kontakt-Import")' 2>/dev/null || true)"
    # Auswertung des geklickten macOS-Dialogbuttons
    if [ "$gui_choice" = "Ja" ]; then
      printf 'yes'
      return 0
    elif [ "$gui_choice" = "Nein" ]; then
      printf 'no'
      return 0
    fi
  fi

  # Auf interaktiven Terminals direkt von /dev/tty lesen (funktioniert auch bei `curl | bash`)
  if [ -r /dev/tty ]; then
    local ans=""
    printf 'Soll ein Desktop-Button erstellt werden? (Ja / Nein) [Ja]: ' >/dev/tty
    IFS= read -r ans </dev/tty || ans="Ja"
    ans="$(to_lower "$(printf '%s' "$ans" | xargs)")"
    # Nur explizites Nein ablehnen; leere Eingabe und alles andere bestätigt (Default = Ja)
    case "$ans" in
      n|no|nein) printf 'no' ;;
      *) printf 'yes' ;;
    esac
    return 0
  fi

  # In rein nicht-interaktiven Umgebungen ohne TTY sicherheitshalber 'yes' verwenden
  printf 'yes'
}

echo ""
echo "===================================================="
echo "  Kontakt-Import — Automatische Installation"
echo "===================================================="
echo ""

wait_for_parent_pid
mkdir -p "$INSTALL_DIR"

NODE_BIN="$(ensure_node_runtime)"
export PATH="$(dirname "$NODE_BIN"):$PATH"

REPO_TAR="$TMP_DIR/kontakt-import.tar.gz"
REPO_EXTRACT="$TMP_DIR/repo-extract"
mkdir -p "$REPO_EXTRACT"

echo "[Kontakt-Import] Lade neueste Version von Kontakt-Import von GitHub..."
download_file "https://github.com/nicolasb-wq/Kontakt-Import/archive/refs/heads/main.tar.gz?t=$(date +%s)" "$REPO_TAR"
tar -xzf "$REPO_TAR" -C "$REPO_EXTRACT"

SOURCE_ROOT=""
# Extrahierten Hauptordner leerzeichen-sicher über die enthaltene `bin/install.mjs` finden
for candidate in "$REPO_EXTRACT"/*; do
  # Prüfen, ob der Ordner das eigentliche Repository-Wurzelverzeichnis darstellt
  if [ -d "$candidate" ] && [ -f "$candidate/bin/install.mjs" ]; then
    SOURCE_ROOT="$candidate"
    break
  fi
done
# Abbrechen, falls das GitHub-Archiv unvollständig oder beschädigt entpackt wurde
if [ -z "$SOURCE_ROOT" ]; then
  echo "[Kontakt-Import] Fehler: Heruntergeladenes Archiv ist unvollständig (bin/install.mjs fehlt)." >&2
  exit 1
fi

SHORTCUT_VAL="$(to_lower "$SHORTCUT_RAW")"
# Vorgabewert aus `KI_DESKTOP_SHORTCUT` normalisieren oder bei leerem/unbekanntem Wert den Nutzer fragen
case "$SHORTCUT_VAL" in
  yes|ja|true|1) SHORTCUT_VAL="yes" ;;
  no|nein|false|0) SHORTCUT_VAL="no" ;;
  keep) SHORTCUT_VAL="keep" ;;
  *) SHORTCUT_VAL="$(ask_desktop_shortcut)" ;;
esac

ARGS=("--desktop-shortcut=$SHORTCUT_VAL" "--install-dir=$INSTALL_DIR")
# Wenn `KI_NO_LAUNCH=1` gesetzt wurde, den automatischen App-Start an `bin/install.mjs` deaktivieren
if [ "$NO_LAUNCH" = "1" ]; then
  ARGS+=("--no-launch")
fi

# Kern-Installer in Node.js mit aufbereiteten Argumenten ausführen
"$NODE_BIN" "$SOURCE_ROOT/bin/install.mjs" "${ARGS[@]}"
