@echo off
cd /d "%~dp0"
title Creditors Ledger - build .exe
rem Builds dist\CreditorsLedger.exe (one file, no console). Run run.bat once first to create .venv.
if not exist ".venv\Scripts\python.exe" (echo [STOP] Run run.bat once first. & pause & exit /b 1)
".venv\Scripts\python.exe" -m PyInstaller --noconfirm --clean --onefile --windowed ^
  --name CreditorsLedger ^
  --collect-data customtkinter ^
  --add-data "config;config" ^
  --add-data "assets;assets" ^
  --icon "assets\app.ico" ^
  app.py || (echo [STOP] Build failed, see messages above. & pause & exit /b 1)
rem Ship an editable copy of the column map next to the exe (the exe prefers it over its built-in one)
if not exist "dist\config" mkdir "dist\config"
copy /y "config\column_map.json" "dist\config\" >nul
rem Clean hand-out folder: only the exe and the default column map. Never zip dist\ itself:
rem if you ran the exe from dist\, your own database sits in dist\data\.
if exist "release" rmdir /s /q "release"
mkdir "release\config"
copy /y "dist\CreditorsLedger.exe" "release\" >nul
copy /y "config\column_map.json" "release\config\" >nul
echo.
echo Built: release\CreditorsLedger.exe   (share THIS folder or just the exe; it holds no data)
echo        dist\ is your own working copy - do not share it.
pause
