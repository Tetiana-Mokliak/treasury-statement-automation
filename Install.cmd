@echo off
setlocal DisableDelayedExpansion
chcp 65001 >nul
set "PYTHONUTF8=1"
set "PYTHONLEGACYWINDOWSSTDIO="
if defined TREASURY_PYTHON goto configured
where py.exe >nul 2>&1
if errorlevel 1 goto fallback
py.exe -3 -B "%~dp0tools\install_windows.py"
goto done
:configured
"%TREASURY_PYTHON%" -B "%~dp0tools\install_windows.py"
goto done
:fallback
python.exe -B "%~dp0tools\install_windows.py"
:done
set "result=%errorlevel%"
if not "%result%"=="0" echo Check Python, Excel and Poppler. See docs\windows.md
if /i not "%~1"=="--no-pause" pause
exit /b %result%
