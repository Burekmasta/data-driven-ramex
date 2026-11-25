@echo off
rem Weboberflaeche starten (Konfiguration: ramex.toml im selben Ordner). Beenden mit Strg+C.
cd /d "%~dp0"
call ramex.bat web
pause
