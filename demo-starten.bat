@echo off
rem Demo mit Beispieldaten (ohne Firmendatenbank): http://localhost:8765/halle
cd /d "%~dp0\02_software"
start "" http://localhost:8765/halle
call conda run --no-capture-output -n ramex python scripts\demo.py
pause
