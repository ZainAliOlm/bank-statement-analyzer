#!/bin/bash
# Build a standalone double-click Mac app (no Python needed by the end user).
# Run this once on a Mac; the result appears in dist/.

cd "$(dirname "$0")" || exit 1

python3 -m venv .build-venv
./.build-venv/bin/python -m pip install --upgrade pip
./.build-venv/bin/pip install -r requirements.txt pyinstaller

./.build-venv/bin/pyinstaller \
    --name "Bank Statement Analyzer" \
    --windowed \
    --onedir \
    --noconfirm \
    --collect-all deep_translator \
    --collect-all pdfplumber \
    --collect-all pdfminer \
    app.py

echo ""
echo "Done. Find the app in: dist/Bank Statement Analyzer.app"
echo "You can drag it to /Applications or the Desktop."
