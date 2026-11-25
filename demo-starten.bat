@echo off
rem Demo mit Beispieldaten, ohne Firmendatenbank: http://localhost:8765/halle  - Beenden mit Strg+C
cd /d "%~dp0\02_software"
if not exist ".venv\Scripts\python.exe" ( echo Erst 02_software\installieren.bat ausfuehren. & pause & exit /b 1 )
start "" cmd /c "timeout /t 4 >/dev/null & start http://localhost:8765/halle"
".venv\Scripts\python.exe" scripts\demo.py
pause
