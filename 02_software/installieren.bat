@echo off
rem Legt die Anaconda-Umgebung "ramex" an bzw. aktualisiert sie. Im "Anaconda Prompt" ausfuehren.
cd /d "%~dp0"
call conda env list | findstr /b "ramex " >nul
if errorlevel 1 (
  call conda env create -f environment.yml
) else (
  call conda env update -f environment.yml --prune
)
call conda run -n ramex python -c "import pyodbc; print('ODBC-Treiber:', pyodbc.drivers())"
pause
