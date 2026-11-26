@echo off
cd /d "%~dp0"
title Creditors Ledger
rem First run: creates .venv and installs requirements. After that it just starts the app.
if not exist ".venv\Scripts\python.exe" (
  echo Setting up Python environment, one time only...
  py -3 -m venv .venv || python -m venv .venv || (echo [STOP] Python 3.10+ is not installed. & pause & exit /b 1)
  ".venv\Scripts\python.exe" -m pip install --upgrade pip >nul
  ".venv\Scripts\python.exe" -m pip install -r requirements.txt || (echo [STOP] Install failed. & pause & exit /b 1)
)
if not exist "samples\Tally_Bills_Payable_30-Jun-2026.xlsx" ".venv\Scripts\python.exe" samples\make_dummy.py
start "" ".venv\Scripts\pythonw.exe" app.py
