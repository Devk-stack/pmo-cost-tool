#!/bin/zsh
# Double-click to run the tool and open the report. The first run also sets up Python packages.
cd "$(dirname "$0")" || exit 1
if [ ! -x .venv/bin/python ]; then
  PY=/opt/anaconda3/bin/python3
  [ -x "$PY" ] || PY=python3
  echo "First run: setting up..."
  "$PY" -m venv .venv && .venv/bin/python -m pip install -q -r requirements.txt || { rm -rf .venv; echo "Setup failed."; exit 1; }
fi
.venv/bin/python pmo_tool.py && open "output/PMO report.xlsx" "output/Executive dashboard.pdf"
