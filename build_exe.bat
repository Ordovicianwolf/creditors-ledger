@echo off
cd /d "%~dp0"
title Creditors Ledger - build .exe
rem Builds dist\CreditorsLedger.exe (one file, no console). Run run.bat once first to create .venv.
if not exist ".venv\Scripts\python.exe" (echo [STOP] Run run.bat once first. & pause & exit /b 1)
".venv\Scripts\python.exe" -m PyInstaller --noconfirm --clean --onefile --windowed ^
  --name CreditorsLedger ^
  --collect-data customtkinter ^
  --add-data "config;config" ^
  app.py || (echo [STOP] Build failed, see messages above. & pause & exit /b 1)
rem Ship an editable copy of the column map next to the exe (the exe prefers it over its built-in one)
if not exist "dist\config" mkdir "dist\config"
copy /y "config\column_map.json" "dist\config\" >nul
echo.
echo Built: dist\CreditorsLedger.exe   (data will be saved in dist\data\ beside it)
pause
