#!/bin/bash
# macOS: double-click (or ./run.command). First run creates a virtualenv and installs packages.
cd "$(dirname "$0")"
if [ ! -d .venv ]; then
  python3 -m venv .venv && ./.venv/bin/pip install --upgrade pip && ./.venv/bin/pip install -r requirements.txt
fi
./.venv/bin/streamlit run app.py
