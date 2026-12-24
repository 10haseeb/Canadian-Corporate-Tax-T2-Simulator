@echo off
setlocal
cd /d "%~dp0"
set "PYTHON=python"
if exist "%LOCALAPPDATA%\MapleTaxTool\Python312\python.exe" set "PYTHON=%LOCALAPPDATA%\MapleTaxTool\Python312\python.exe"
if exist ".venv\Scripts\python.exe" set "PYTHON=.venv\Scripts\python.exe"
echo Refreshing your corporate tax report...
"%PYTHON%" -B src\main.py
if errorlevel 1 echo Please review the message above and see README.md.
pause
