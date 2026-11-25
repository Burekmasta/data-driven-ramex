@echo off
rem Legt die Python-Umgebung .venv an und installiert die Bibliotheken aus requirements.txt (pip, ohne conda).
rem Ausfuehren im "Anaconda Prompt" oder in einer Eingabeaufforderung, in der "python" funktioniert.
cd /d "%~dp0"
python -c "import sys; sys.exit(0 if sys.version_info >= (3, 10) else 1)"
if errorlevel 1 (
  echo FEHLER: Python 3.10 oder neuer wird benoetigt. Version pruefen mit: python --version
  pause
  exit /b 1
)
if not exist ".venv\Scripts\python.exe" python -m venv .venv
".venv\Scripts\python.exe" -m pip install --upgrade pip
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 (
  echo.
  echo FEHLER bei der Installation - siehe Meldung oben. Meist der Proxy:
  echo   .venv\Scripts\python -m pip config set global.proxy http://proxy:port
  pause
  exit /b 1
)
".venv\Scripts\python.exe" -c "import sqlalchemy, fastapi, pyodbc; print('OK - Bibliotheken installiert. ODBC-Treiber:', pyodbc.drivers())"
echo.
echo Fertig. Demo starten mit ..\demo-starten.bat
pause
