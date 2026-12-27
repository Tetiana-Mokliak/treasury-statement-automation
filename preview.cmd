@echo off
setlocal DisableDelayedExpansion
chcp 65001 >nul
set "PYTHONUTF8=1"
set "entry=%~dp0src\launch_preview.py"
if /i "%~1"=="--gui" set "entry=%~dp0treasury.pyw"
if not defined TREASURY_PYTHON if exist "%~dp0..\venv\Scripts\python.exe" set "TREASURY_PYTHON=%~dp0..\venv\Scripts\python.exe"
if not defined TREASURY_POPPLER if exist "%~dp0..\venv\Scripts\python.exe" for /d %%D in ("%~dp0..\poppler*") do if exist "%%~fD\Library\bin\pdftotext.exe" set "TREASURY_POPPLER=%%~fD\Library\bin"
if exist "%~dp0.venv\Scripts\python.exe" goto local
if defined TREASURY_PYTHON goto configured
where py.exe >nul 2>&1
if errorlevel 1 goto fallback
py.exe -3 -B "%entry%"
goto done
:local
"%~dp0.venv\Scripts\python.exe" -B "%entry%"
goto done
:configured
"%TREASURY_PYTHON%" -B "%entry%"
goto done
:fallback
python.exe -B "%entry%"
:done
if not errorlevel 1 exit /b 0
echo Перевір Python та залежності за інструкцією docs\windows.md.
pause
exit /b 1
