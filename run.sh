#!/bin/bash
set -e

# detect python
if command -v python3 &>/dev/null; then
    PY=python3
elif command -v python &>/dev/null; then
    PY=python
else
    echo "Python not found. Install Python 3.10+"
    exit 1
fi

if [ ! -d ".venv" ]; then
    echo "Creating virtual environment..."
    $PY -m venv .venv
    source .venv/bin/activate
    pip install -q -r requirements.txt
    python -m playwright install chromium
else
    source .venv/bin/activate
fi

rm -f output/*.xlsx

python wb_parser.py
