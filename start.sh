#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")"

echo ""
echo "  ========================================================"
echo "    IIUM Sanctuary | 100% Local Academic Command Center"
echo "    No API keys, no cloud accounts, no Antigravity needed."
echo "  ========================================================"
echo ""

if ! command -v python3 >/dev/null 2>&1; then
  echo "  [!] Python 3.10+ was not found. Install it from https://www.python.org/downloads/"
  exit 1
fi

if [ ! -d ".venv" ]; then
  echo "  [*] Creating local virtual environment (.venv)..."
  python3 -m venv .venv
fi

if [ ! -f ".venv/.deps_installed" ]; then
  echo "  [*] Installing helper packages (once)..."
  .venv/bin/python -m pip install --upgrade pip -q
  .venv/bin/python -m pip install -r requirements.txt -q
  echo ok > .venv/.deps_installed
fi

echo "  [*] Starting IIUM Sanctuary at http://127.0.0.1:8765"
exec .venv/bin/python app.py --serve
