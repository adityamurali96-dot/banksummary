#!/usr/bin/env bash
# Double-click this file in Finder to launch Bank Summary on macOS.
# On first run macOS may ask you to confirm via right-click -> Open.

set -e
cd "$(dirname "$0")"

if ! command -v python3 >/dev/null 2>&1; then
  echo
  echo "Python 3 is required but was not found."
  echo "Install it from https://www.python.org/downloads/ or run: brew install python"
  echo
  read -n 1 -r -s -p "Press any key to exit..."
  exit 1
fi

if [ ! -d ".venv" ]; then
  echo "Creating virtual environment..."
  python3 -m venv .venv
fi

echo "Installing dependencies (first run only takes a minute)..."
./.venv/bin/python -m pip install --upgrade pip >/dev/null
./.venv/bin/python -m pip install -q -r requirements.txt

echo
echo "Starting Bank Summary. A browser tab will open shortly."
echo "Press Ctrl+C in this window to stop the server."
echo

exec ./.venv/bin/python app.py
