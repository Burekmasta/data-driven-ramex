@echo off
rem RAMEX-Befehle ausfuehren, z. B.:  ramex.bat db-check   /   ramex.bat db-init   /   ramex.bat rohre-import "K:\...\Bestandsfuehrung.accdb"
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" ( echo Erst installieren.bat ausfuehren. & exit /b 1 )
set PYTHONPATH=%~dp0src
".venv\Scripts\python.exe" -m ramex --config ramex.toml %*
