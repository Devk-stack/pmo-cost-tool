#!/bin/zsh
# Double-click to run the tool and open the report.
cd "$(dirname "$0")"
PY=/opt/anaconda3/bin/python3
[ -x "$PY" ] || PY=python3
"$PY" pmo_tool.py && open "output/PMO report.xlsx"
