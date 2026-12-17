@echo off
rem CVPilot launcher for Windows - double-click. First run sets up .venv and installs packages.
cd /d "%~dp0"
echo CVPilot - starting...
if not exist ".venv\Scripts\python.exe" (
  echo First run: setting up the Python environment...
  py -3 -m venv .venv 2>nul || python -m venv .venv
)
".venv\Scripts\python.exe" -c "import pandas, openpyxl, docx, pptx, pdfplumber, reportlab, requests, PIL, pypdfium2" 2>nul
if errorlevel 1 (
  echo Installing packages ^(one time^)...
  ".venv\Scripts\python.exe" -m pip install -r requirements.txt -q
)
start "" ".venv\Scripts\pythonw.exe" app.py
