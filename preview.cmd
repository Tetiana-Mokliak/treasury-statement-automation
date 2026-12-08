@echo off
setlocal
chcp 65001 >nul
set "PYTHONUTF8=1"
set "PYTHON=%LOCALAPPDATA%\Programs\Python\Python314\python.exe"
if not exist "%PYTHON%" set "PYTHON=python"
"%PYTHON%" "%~dp0src\launch_preview.py"
if errorlevel 1 pause
