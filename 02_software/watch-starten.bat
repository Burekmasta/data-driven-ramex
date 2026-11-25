@echo off
rem Ordnerueberwachung Zwick-Export -> Datenbank starten. Beenden mit Strg+C.
cd /d "%~dp0"
call conda run --no-capture-output -n ramex ramex --config ramex.toml watch
pause
