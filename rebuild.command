#!/bin/bash
# Rebuilds read_wear_itp.xlsx from source/itp_floor_map.xlsx and starts fresh
# (no fallen walls, wear, model data or leaderboard). Close the workbook in Excel first.
cd "$(dirname "$0")" || exit 1
source .venv/bin/activate 2>/dev/null || { echo "Run the setup first: bash setup.command"; exit 1; }
rm -f data/lost.json data/desire.json data/walls.json data/leaderboard.json
python builder.py