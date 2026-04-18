#!/bin/bash
# SODIC Report Cleaner – convenience wrapper
# Usage: ./run.sh <input.xlsx> [output.xlsx]

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
VENV="$SCRIPT_DIR/.venv"

# Bootstrap venv on first run
if [ ! -f "$VENV/bin/python" ]; then
    echo "Setting up virtual environment…"
    python3 -m venv "$VENV"
    "$VENV/bin/pip" install -q openpyxl
fi

exec "$VENV/bin/python" "$SCRIPT_DIR/cleaner.py" "$@"
