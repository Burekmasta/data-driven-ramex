@echo off
rem Legt die Python-Umgebung .venv an und installiert die Bibliotheken aus requirements.txt (pip, ohne conda).
rem Sucht automatisch das neueste Python ab 3.10 (Python-Launcher "py", sonst "python").
cd /d "%~dp0"
set PY=
for %%v in (3.13 3.12 3.11 3.14 3.10) do (
  if not defined PY ( py -%%v -c "import sys" >nul 2>&1 && set "PY=py -%%v" )
)
if not defined PY (
  python -c "import sys; sys.exit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>&1 && set "PY=python"
)
if not defined PY (
  echo FEHLER: Kein Python 3.10 oder neuer gefunden.
  echo Installation siehe INBETRIEBNAHME.md, Abschnitt 1 - Softwarecenter oder python.org, nur fuer den eigenen Benutzer.
  pause
  exit /b 1
)
echo Verwende: %PY%
%PY% --version
if exist ".venv\Scripts\python.exe" (
  ".venv\Scripts\python.exe" -c "import sys; sys.exit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>&1
  if errorlevel 1 (
    echo Alte .venv mit zu alter Python-Version wird neu angelegt.
    rmdir /s /q .venv
  )
)
if not exist ".venv\Scripts\python.exe" %PY% -m venv .venv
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
