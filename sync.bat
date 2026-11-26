@echo off
setlocal EnableDelayedExpansion
cd /d "%~dp0"
title Creditors Ledger - sync with GitHub

rem  Run BEFORE you start (gets the newest work from GitHub) and AFTER you finish (sends yours up).
rem  1. saves your changes as a commit named after this computer and the time
rem  2. pulls what the other computers pushed, putting your commit on top (no merge commits)
rem  3. pushes
rem  It never merges a conflict by itself: if two computers changed the same lines it stops, puts
rem  everything back exactly as it was before the pull, and tells you. Nothing is lost.
rem  The database, keys and build folders never travel: .gitignore keeps them out, and step 1 checks again.

where git >nul 2>nul || (echo [STOP] Git is not installed on this computer. Install Git for Windows, then run this again. & goto :fail)
git rev-parse --is-inside-work-tree >nul 2>nul || (echo [STOP] This folder is not a git copy of the project. & goto :fail)
git remote get-url origin >nul 2>nul || (echo [STOP] No GitHub address is set for this copy. See README.md, "Sync between PCs". & goto :fail)

if exist ".git\rebase-merge" goto :halfway
if exist ".git\rebase-apply" goto :halfway
if exist ".git\MERGE_HEAD" goto :halfway

for /f "delims=" %%b in ('git rev-parse --abbrev-ref HEAD') do set "BR=%%b"
if "!BR!"=="HEAD" (echo [STOP] This copy is not on a branch. Ask for help before syncing. & goto :fail)
for /f "delims=" %%t in ('powershell -NoProfile -Command "Get-Date -Format 'yyyy-MM-dd HH:mm'"') do set "NOW=%%t"

echo.
echo === 1/3  Saving your changes on %COMPUTERNAME% ===
git add -A
rem Second guard after .gitignore: refuse to commit anything that looks like data or a secret.
git diff --cached --name-only | findstr /i /r "\.db$ \.db-wal$ \.db-shm$ \.sqlite \.key$ \.pem$ seed \.env$ \.exe$ \.venv/ ^data/ ^dist/ ^build/" > "%TEMP%\credledger_sync_bad.txt"
if not errorlevel 1 (
  git reset -q
  echo [STOP] These files must never go to GitHub ^(data, keys or build output^):
  type "%TEMP%\credledger_sync_bad.txt"
  echo Nothing was committed. Add them to .gitignore or move them out of the project folder, then run sync again.
  goto :fail
)
git diff --cached --quiet
if errorlevel 1 (
  git commit -q -m "sync: %COMPUTERNAME% !NOW!" || (echo [STOP] Could not save your changes. & goto :fail)
  echo Saved: sync: %COMPUTERNAME% !NOW!
) else (
  echo Nothing new on this computer.
)

echo.
echo === 2/3  Getting what the other computers sent ===
git pull --rebase --quiet origin !BR!
if errorlevel 1 (
  echo.
  echo ##################################################################
  echo   [STOP] CONFLICT: GitHub and this computer changed the same lines.
  echo ##################################################################
  echo Files involved:
  git diff --name-only --diff-filter=U
  git rebase --abort >nul 2>nul
  echo.
  echo Nothing was merged and nothing was lost: this computer is back exactly as it was
  echo before the pull, with your work saved as the commit above. Nothing was pushed.
  echo Ask Claude ^(or a developer^) to combine the two versions, then run sync again.
  goto :fail
)

echo.
echo === 3/3  Sending to GitHub ===
git push --quiet -u origin !BR!
if errorlevel 1 (echo [STOP] Push failed. Check the internet connection or GitHub sign-in, then run sync again. & goto :fail)

echo.
echo Latest commit:
git log -1 --oneline
echo ============================================================
echo   In sync with GitHub. Safe to start run.bat or to close.
echo ============================================================
pause
exit /b 0

:halfway
echo [STOP] A previous sync or merge was left half-way on this computer.
echo Ask for help, or if you are sure: run "git rebase --abort" in this folder, then sync again.
goto :fail

:fail
echo.
echo Sync did NOT finish. Read the message above.
pause
exit /b 1
