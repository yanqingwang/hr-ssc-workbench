@echo off
REM =====================================================================
REM  Workbench - App run
REM  Starts the web script workbench using the saved profile, or the
REM  default wk layout when no profile has been set. Opens the browser
REM  automatically a few seconds after the server boots.
REM
REM  Optional overrides (set before launching):
REM    set WEBAPP_HOST=0.0.0.0   allow access from other machines
REM    set WEBAPP_PORT=8080       use a different port
REM =====================================================================
setlocal
set "APP_DIR=%~dp0"
set "PY=%APP_DIR%_runtime\python.exe"
if not exist "%PY%" set "PY=%APP_DIR%..\..\python.exe"
if not exist "%PY%" set "PY=C:\Run\Python\python.exe"
if not exist "%PY%" (
  echo [ERROR] Portable Python not found: %PY%
  pause
  exit /b 1
)

set "HOST=127.0.0.1"
set "PORT=5000"
if defined WEBAPP_HOST set "HOST=%WEBAPP_HOST%"
if not defined WEBAPP_PORT set "WEBAPP_PORT=5000"
set "PORT=%WEBAPP_PORT%"

cd /d "%APP_DIR%_app"

echo ============================================================
echo   Workbench
echo   URL : http://%HOST%:%PORT%
echo   Stop: press Ctrl+C in this window
echo ============================================================

start "" /min "%PY%" -c "import time, webbrowser; time.sleep(3); webbrowser.open('http://%HOST%:%PORT%')"

"%PY%" run_workbench.py --host %HOST% --port %PORT%
endlocal
