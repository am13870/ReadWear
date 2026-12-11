#!/bin/bash
cd "$(dirname "$0")" || exit 1
source .venv/bin/activate 2>/dev/null || { echo "Run the setup first: bash setup.command"; exit 1; }
open -a "Microsoft Excel" read_wear_itp.xlsx
sleep 4
python bridge.py
