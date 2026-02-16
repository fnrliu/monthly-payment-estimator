#!/usr/bin/env bash
# Build a standalone macOS .app bundle using PyInstaller.
# The output will be in ./dist/Monthly Payment Calculator.app
#
# Prerequisites:  pip install pyinstaller openpyxl
#
set -euo pipefail

echo "🔨  Building standalone app with PyInstaller…"

pyinstaller \
    --noconfirm \
    --windowed \
    --onefile \
    --name "Monthly Payment Calculator" \
    --hidden-import openpyxl \
    --hidden-import openpyxl.styles \
    --hidden-import et_xmlfile \
    estimate.py

echo ""
echo "✅  Done!  Your app is at:"
echo "   dist/Monthly Payment Calculator.app"
echo ""
echo "To share: right-click the .app → Compress → send the .zip file."
