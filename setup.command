#!/bin/bash
# One-time setup: a private Python environment with xlwings, openpyxl and websockets.
cd "$(dirname "$0")" || exit 1
xattr -dr com.apple.quarantine . 2>/dev/null
python3 -m venv .venv || { echo "Install Python 3 from python.org first."; exit 1; }
source .venv/bin/activate
python -m pip install -q --upgrade pip && python -m pip install -q -r requirements.txt && echo "Setup done. Next: bash start.command"
