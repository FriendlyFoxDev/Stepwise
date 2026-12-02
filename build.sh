#!/usr/bin/env bash
# Builds Stepwise as a single Linux executable: dist/linux/Stepwise
# Usage:  bash build.sh        (or with another Python:  PYTHON=python3.12 bash build.sh)
set -e
cd "$(dirname "$0")"
PY="${PYTHON:-python3}"

echo
echo " === Stepwise: building the Linux version ==="
echo

if ! command -v "$PY" >/dev/null 2>&1 || ! "$PY" -c "import tkinter, venv" >/dev/null 2>&1; then
    echo " [ERROR] Python 3 with tkinter and venv is required. Install it e.g. with:"
    echo "   Ubuntu/Debian:  sudo apt install python3 python3-venv python3-tk"
    echo "   Fedora:         sudo dnf install python3 python3-tkinter"
    echo "   Arch:           sudo pacman -S python tk"
    exit 1
fi

VENV=".venv-linux"
if [ ! -x "$VENV/bin/python" ]; then
    echo " Creating virtual environment ..."
    "$PY" -m venv "$VENV"
fi
VPY="$VENV/bin/python"

echo " Installing packages ..."
"$VPY" -m pip install --quiet --upgrade pip
"$VPY" -m pip install --quiet -r requirements.txt pyinstaller

echo " Building executable (takes a minute or two) ..."
"$VPY" -m PyInstaller --noconfirm --clean --onefile --windowed \
    --name Stepwise \
    --distpath dist/linux --workpath build/linux --specpath build/linux \
    --collect-data customtkinter \
    --collect-data docx \
    --collect-data pptx \
    --hidden-import PIL._tkinter_finder \
    stepwise.py

chmod +x dist/linux/Stepwise
echo
echo " ============================================"
echo "  Done:  dist/linux/Stepwise"
echo "  Run:   ./dist/linux/Stepwise"
echo " ============================================"
