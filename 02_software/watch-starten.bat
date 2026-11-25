@echo off
rem Ordnerueberwachung Zwick-Export nach Datenbank starten. Beenden mit Strg+C.
cd /d "%~dp0"
if not exist ".venv\Scripts\ramex.exe" ( echo Erst installieren.bat ausfuehren. & pause & exit /b 1 )
".venv\Scripts\ramex.exe" --config ramex.toml watch
pause
