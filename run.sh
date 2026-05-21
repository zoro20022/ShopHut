#!/usr/bin/env bash
# Should-Cost Dashboard — Mac/Linux launcher
set -e
cd "$(dirname "$0")"

echo
echo "============================================================"
echo "   Should-Cost & Vendor Analysis Dashboard"
echo "============================================================"
echo

# ── Locate Python ─────────────────────────────────────────────
PYCMD=""
if command -v python3 &>/dev/null; then PYCMD="python3"
elif command -v python &>/dev/null; then PYCMD="python"
fi

if [ -z "$PYCMD" ]; then
    echo "ERROR: Python is not installed."
    echo "Install Python 3.10+ from https://python.org and re-run this file."
    read -rp "Press Enter to exit..."
    exit 1
fi

# ── Virtualenv on first run ───────────────────────────────────
if [ ! -d ".venv" ]; then
    echo "First run — creating virtual environment..."
    $PYCMD -m venv .venv
fi

# shellcheck disable=SC1091
source .venv/bin/activate

echo "Checking dependencies..."
python -m pip install --quiet --disable-pip-version-check --upgrade pip
python -m pip install --quiet --disable-pip-version-check -r requirements.txt

echo
echo "============================================================"
echo "   Starting dashboard. Browser will open automatically."
echo "   Press Ctrl+C to stop."
echo "============================================================"
echo

python dashboard.py
