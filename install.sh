#!/usr/bin/env bash
set -euo pipefail

INSTALL_DIR="${KI_INSTALL_DIR:-$HOME/.kontakt-import}"
SHORTCUT_RAW="${KI_DESKTOP_SHORTCUT:-}"
NO_LAUNCH="${KI_NO_LAUNCH:-0}"
WAIT_PID="${KI_WAIT_PID:-}"

TMP_DIR="$(mktemp -d "${TMPDIR:-/tmp}/kontakt-import-setup.XXXXXX")"
cleanup() {
  rm -rf "$TMP_DIR" >/dev/null 2>&1 || true
}
trap cleanup EXIT INT TERM

to_lower() {
  printf '%s' "$1" | tr '[:upper:]' '[:lower:]'
}

download_file() {
  local url="$1"
  local dest="$2"
  if command -v curl >/dev/null 2>&1; then
    curl -fsSL "$url" -o "$dest"
  elif command -v wget >/dev/null 2>&1; then
    wget -qO "$dest" "$url"
  else
    echo "[Kontakt-Import] Fehler: Weder curl noch wget ist installiert." >&2
    exit 1
  fi
}

sha256_file() {
  local file="$1"
  if command -v sha256sum >/dev/null 2>&1; then
    sha256sum "$file" | awk '{print $1}' | tr '[:upper:]' '[:lower:]'
  elif command -v shasum >/dev/null 2>&1; then
    shasum -a 256 "$file" | awk '{print $1}' | tr '[:upper:]' '[:lower:]'
  else
    echo ""
  fi
}

is_valid_node() {
  local node_bin="$1"
  if [ -z "$node_bin" ] || [ ! -x "$node_bin" ]; then
    return 1
  fi
  local major
  major="$("$node_bin" -p 'process.versions.node.split(".")[0]' 2>/dev/null || true)"
  if [ -z "$major" ] || ! [ "$major" -ge 20 ] 2>/dev/null; then
    return 1
  fi

  local bin_dir
  bin_dir="$(cd "$(dirname "$node_bin")" && pwd)"
  if [ -f "$bin_dir/../lib/node_modules/npm/bin/npm-cli.js" ] || [ -f "$bin_dir/node_modules/npm/bin/npm-cli.js" ] || [ -x "$bin_dir/npm" ] || command -v npm >/dev/null 2>&1; then
    return 0
  fi
  return 1
}

wait_for_parent_pid() {
  if [ -n "$WAIT_PID" ] && [ "$WAIT_PID" -gt 0 ] 2>/dev/null; then
    local i=0
    while [ "$i" -lt 60 ] && kill -0 "$WAIT_PID" 2>/dev/null; do
      sleep 0.25
      i=$((i + 1))
    done
  fi
}

ensure_node_runtime() {
  local runtime_dir="$INSTALL_DIR/runtime/node"
  local local_node="$runtime_dir/bin/node"

  if is_valid_node "$local_node"; then
    printf '%s' "$local_node"
    return 0
  fi

  if command -v node >/dev/null 2>&1; then
    local sys_node
    sys_node="$(command -v node)"
    if is_valid_node "$sys_node"; then
      printf '%s' "$sys_node"
      return 0
    fi
  fi

  local os_raw arch_raw os_name arch_name
  os_raw="$(uname -s)"
  case "$os_raw" in
    Darwin) os_name="darwin" ;;
    Linux) os_name="linux" ;;
    *)
      echo "[Kontakt-Import] Nicht unterstütztes Betriebssystem: $os_raw" >&2
      exit 1
      ;;
  esac

  arch_raw="$(uname -m)"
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

  if download_file "https://nodejs.org/dist/latest-v22.x/SHASUMS256.txt" "$sha_file" 2>/dev/null; then
    local match_line
    match_line="$(grep -E "node-v22\.[0-9]+\.[0-9]+-${os_name}-${arch_name}\.tar\.gz$" "$sha_file" | head -n 1 || true)"
    if [ -n "$match_line" ]; then
      expected_hash="$(printf '%s' "$match_line" | awk '{print $1}' | tr '[:upper:]' '[:lower:]')"
      node_file="$(printf '%s' "$match_line" | awk '{print $2}' | sed 's/^\*//')"
      local resolved_ver
      resolved_ver="$(printf '%s' "$node_file" | sed -E 's/^node-(v22\.[0-9]+\.[0-9]+)-.*/\1/')"
      node_url="https://nodejs.org/dist/${resolved_ver}/${node_file}"
    fi
  fi

  local node_tar="$TMP_DIR/$node_file"
  echo "[Kontakt-Import] Lade Node.js Runtime ($node_file)..." >&2
  download_file "$node_url" "$node_tar"

  if [ -n "$expected_hash" ]; then
    local actual_hash
    actual_hash="$(sha256_file "$node_tar")"
    if [ -n "$actual_hash" ] && [ "$actual_hash" != "$expected_hash" ]; then
      echo "[Kontakt-Import] Fehler: SHA-256 Prüfung für Node.js fehlgeschlagen." >&2
      exit 1
    fi
  fi

  local node_extract="$TMP_DIR/node-extract"
  mkdir -p "$node_extract"
  tar -xzf "$node_tar" -C "$node_extract"

  local extracted_root
  extracted_root="$(find "$node_extract" -mindepth 1 -maxdepth 1 -type d | head -n 1)"
  if [ -z "$extracted_root" ] || [ ! -x "$extracted_root/bin/node" ]; then
    echo "[Kontakt-Import] Fehler: Entpacktes Node.js Archiv ist ungültig." >&2
    exit 1
  fi

  rm -rf "$runtime_dir"
  mkdir -p "$(dirname "$runtime_dir")"
  mv "$extracted_root" "$runtime_dir"

  if ! is_valid_node "$local_node"; then
    echo "[Kontakt-Import] Fehler: Node.js Runtime konnte nicht gestartet werden." >&2
    exit 1
  fi

  printf '%s' "$local_node"
}

ask_desktop_shortcut() {
  if [ "$(uname -s)" = "Darwin" ] && command -v osascript >/dev/null 2>&1; then
    local gui_choice
    gui_choice="$(osascript -e 'button returned of (display dialog "Soll ein Desktop-Button für Kontakt-Import erstellt werden?" buttons {"Nein", "Ja"} default button "Ja" with title "Kontakt-Import")' 2>/dev/null || true)"
    if [ "$gui_choice" = "Ja" ]; then
      printf 'yes'
      return 0
    elif [ "$gui_choice" = "Nein" ]; then
      printf 'no'
      return 0
    fi
  fi

  if [ -r /dev/tty ]; then
    local ans=""
    printf 'Soll ein Desktop-Button erstellt werden? (Ja / Nein) [Ja]: ' >/dev/tty
    IFS= read -r ans </dev/tty || ans="Ja"
    ans="$(to_lower "$(printf '%s' "$ans" | xargs)")"
    case "$ans" in
      n|no|nein) printf 'no' ;;
      *) printf 'yes' ;;
    esac
    return 0
  fi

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

SOURCE_ROOT="$(find "$REPO_EXTRACT" -mindepth 1 -maxdepth 2 -name 'install.mjs' -exec dirname {} \; | xargs -I{} dirname {} | head -n 1 || true)"
if [ -z "$SOURCE_ROOT" ] || [ ! -f "$SOURCE_ROOT/bin/install.mjs" ]; then
  echo "[Kontakt-Import] Fehler: Heruntergeladenes Archiv ist unvollständig." >&2
  exit 1
fi

SHORTCUT_VAL="$(to_lower "$SHORTCUT_RAW")"
case "$SHORTCUT_VAL" in
  yes|ja|true|1) SHORTCUT_VAL="yes" ;;
  no|nein|false|0) SHORTCUT_VAL="no" ;;
  keep) SHORTCUT_VAL="keep" ;;
  *) SHORTCUT_VAL="$(ask_desktop_shortcut)" ;;
esac

ARGS=("--desktop-shortcut=$SHORTCUT_VAL" "--install-dir=$INSTALL_DIR")
if [ "$NO_LAUNCH" = "1" ]; then
  ARGS+=("--no-launch")
fi

"$NODE_BIN" "$SOURCE_ROOT/bin/install.mjs" "${ARGS[@]}"
