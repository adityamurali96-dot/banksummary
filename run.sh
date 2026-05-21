#!/usr/bin/env bash
# Linux / generic shell launcher for Bank Summary.
set -e
cd "$(dirname "$0")"

if ! command -v python3 >/dev/null 2>&1; then
  echo "Python 3 is required. Install it via your package manager (e.g. apt install python3 python3-venv)."
  exit 1
fi

if [ ! -d ".venv" ]; then
  python3 -m venv .venv
fi

./.venv/bin/python -m pip install --upgrade pip >/dev/null
./.venv/bin/python -m pip install -q -r requirements.txt

exec ./.venv/bin/python app.py
