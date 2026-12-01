#!/usr/bin/env bash
set -e

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
ROOT_DIR="$(cd "$SCRIPT_DIR/.." && pwd)"
cd "$ROOT_DIR"

PYTHON_BIN=""
if command -v python3 >/dev/null 2>&1; then
  PYTHON_BIN="python3"
elif command -v python >/dev/null 2>&1; then
  PYTHON_BIN="python"
else
  echo "Python 3 is required. Install from https://www.python.org/downloads/"
  read -r -p "Press Enter to exit..."
  exit 1
fi

if [ ! -d ".venv" ]; then
  echo "[1/4] Creating Python virtual environment (.venv)..."
  "$PYTHON_BIN" -m venv .venv
fi

source .venv/bin/activate
echo "[2/4] Installing dependencies..."
pip install --quiet -r requirements.txt

echo "[3/4] Generating local HTTPS certificate for localhost..."
python -m backend.certs

echo "Trusting local certificate in macOS login keychain (may ask for your Mac password once)..."
security add-trusted-cert -r trustRoot -k "$HOME/Library/Keychains/login.keychain-db" "$ROOT_DIR/certs/localhost.crt" 2>/dev/null || true

WEF_DIR="$HOME/Library/Containers/com.microsoft.Excel/Data/Documents/wef"
mkdir -p "$WEF_DIR"
cp "$ROOT_DIR/addin/manifest.xml" "$WEF_DIR/SheetStudio_manifest.xml"

echo ""
echo "=================================================================="
echo "  [4/4] SheetStudio Add-in installed for Microsoft Excel (macOS)!"
echo ""
echo "  Next steps inside Microsoft Excel:"
echo "  1. Open (or restart) Microsoft Excel and open any workbook."
echo "  2. Go to: Insert -> Add-ins -> My Add-ins (or Home -> Add-ins)."
echo "  3. Click 'SheetStudio' -> 'SheetStudio Studio' appears in Home tab!"
echo "=================================================================="
echo ""

python app.py --addin
