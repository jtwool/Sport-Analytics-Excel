#!/bin/bash
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/.." && pwd)"
LOG="$ROOT/Extensions/logs/download_game_data.log"
mkdir -p "$(dirname "$LOG")"
echo "Waiting 15 minutes before starting game scraper ($(date))" >> "$LOG"
sleep 900
echo "Starting game scraper ($(date))" >> "$LOG"
exec "$ROOT/Extensions/.venv/bin/python3" "$ROOT/scripts/download_game_data.py" --delay 31 >> "$LOG" 2>&1
