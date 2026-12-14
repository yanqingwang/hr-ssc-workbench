@echo off
REM =====================================================================
REM  Workbench - Settings run
REM  Opens the settings window where you choose the script directory,
REM  data directory, logo, workbench name, theme and startup menu.
REM  Applies them and writes profile.json so the App run launches
REM  with your profile.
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

cd /d "%APP_DIR%_app"
"%PY%" settings_gui.py %*
endlocal
