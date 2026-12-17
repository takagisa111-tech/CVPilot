#!/bin/bash
# CVPilot launcher for macOS – double-click in Finder.
# First run: creates a private Python environment (.venv) and installs the packages (about 1 minute).
cd "$(dirname "$0")" || exit 1
echo "CVPilot – starting…"

PY=python3
if ! command -v "$PY" >/dev/null 2>&1; then
  echo "Python 3 is not installed. Get it from https://www.python.org/downloads/ and run this again."
  read -n 1 -s -r -p "Press any key to close"; exit 1
fi

if [ ! -x ".venv/bin/python" ]; then
  echo "First run: setting up the Python environment…"
  "$PY" -m venv .venv || { echo "Could not create .venv"; read -n 1 -s -r -p "Press any key to close"; exit 1; }
fi
VPY=".venv/bin/python"

if ! "$VPY" -c "import pandas, openpyxl, docx, pptx, pdfplumber, reportlab, requests, PIL, pypdfium2" >/dev/null 2>&1; then
  echo "Installing packages (one time)…"
  "$VPY" -m pip install --upgrade pip -q
  "$VPY" -m pip install -r requirements.txt -q || { echo "Package install failed – check the internet connection."; read -n 1 -s -r -p "Press any key to close"; exit 1; }
fi

if ! "$VPY" -c "import tkinter" >/dev/null 2>&1; then
  echo "This Python has no tkinter. With Homebrew: brew install python-tk   (or use the python.org installer)"
  read -n 1 -s -r -p "Press any key to close"; exit 1
fi

"$VPY" app.py
