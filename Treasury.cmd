@echo off
setlocal DisableDelayedExpansion
cd /d "%~dp0" || goto failed
if not exist "%~dp0.venv\Scripts\python.exe" goto fallback
chcp 65001 >nul
set "PYTHONUTF8=1"
set "PYTHONLEGACYWINDOWSSTDIO="
"%~dp0.venv\Scripts\python.exe" -B "%~dp0treasury.pyw"
if errorlevel 1 goto failed
exit /b 0
:fallback
"%~dp0preview.cmd" --gui
exit /b
:failed
pause
exit /b 1
