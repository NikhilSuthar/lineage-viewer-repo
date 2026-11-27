#!/usr/bin/env bash
# Lineage Viewer builder (macOS / Linux).  No arguments = pick from this folder; or pass workbook(s).
set -e
HERE="$(cd "$(dirname "$0")" && pwd)"
python3 -c "import openpyxl" 2>/dev/null || python3 -m pip install -r "$HERE/requirements.txt"
if [ $# -eq 0 ]; then python3 "$HERE/lineage_build.py" --folder "$HERE"; else python3 "$HERE/lineage_build.py" "$@"; fi
