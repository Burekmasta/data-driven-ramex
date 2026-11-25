@echo off
rem Weboberflaeche starten (Konfiguration: ramex.toml im selben Ordner). Beenden mit Strg+C.
cd /d "%~dp0"
call conda run --no-capture-output -n ramex ramex --config ramex.toml web
pause
