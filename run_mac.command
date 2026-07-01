#!/bin/bash
# Double-click this file on a Mac to launch the Bank Statement Analyzer.
# The first run sets up a private Python environment (needs internet); later
# runs start instantly.

cd "$(dirname "$0")" || exit 1

PYTHON="python3"
if ! command -v "$PYTHON" >/dev/null 2>&1; then
    osascript -e 'display dialog "Python 3 is not installed.\n\nInstall it from https://www.python.org/downloads/ and try again." buttons {"OK"} with icon stop' >/dev/null 2>&1
    echo "Python 3 not found. Install from https://www.python.org/downloads/"
    read -r -p "Press Enter to close..."
    exit 1
fi

if [ ! -d ".venv" ]; then
    echo "First-time setup — creating environment and downloading components..."
    "$PYTHON" -m venv .venv || { echo "Failed to create environment."; read -r -p "Press Enter to close..."; exit 1; }
    ./.venv/bin/python -m pip install --upgrade pip
    ./.venv/bin/pip install -r requirements.txt || { echo "Failed to install components."; read -r -p "Press Enter to close..."; exit 1; }
    echo "Setup complete."
fi

./.venv/bin/python app.py
