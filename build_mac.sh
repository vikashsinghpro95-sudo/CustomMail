#!/usr/bin/env bash
set -euo pipefail

echo "=== CutomMail macOS Build ==="
python3 --version

if [ ! -d ".venv" ]; then
  python3 -m venv .venv
fi
source .venv/bin/activate

python3 -m pip install --upgrade pip
pip install -r requirements.txt

echo "Running test suite before packaging..."
python3 -m pytest -v

echo "Building PyInstaller app bundle..."
pyinstaller --clean --noconfirm cutommail.spec

echo ""
echo "Build finished: dist/CutomMail.app"
