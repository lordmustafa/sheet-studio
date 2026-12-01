#!/usr/bin/env bash
set -e

cd "$(dirname "$0")"

PYTHON_BIN=""
if command -v python3 >/dev/null 2>&1; then
  PYTHON_BIN="python3"
elif command -v python >/dev/null 2>&1; then
  PYTHON_BIN="python"
else
  echo "Python 3 is not installed. Please install Python 3.10+ from https://www.python.org/downloads/"
  read -r -p "Press Enter to exit..."
  exit 1
fi

if [ ! -d ".venv" ]; then
  echo "Creating virtual environment (.venv)..."
  "$PYTHON_BIN" -m venv .venv
fi

source .venv/bin/activate

echo "Checking Python dependencies..."
pip install --quiet -r requirements.txt

echo "Starting SheetStudio..."
python app.py
