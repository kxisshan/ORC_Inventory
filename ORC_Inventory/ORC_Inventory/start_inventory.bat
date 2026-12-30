@echo off
title Lab Inventory
set "ORC_INSTALL_ROOT=C:\Users\Public\Documents\ORC_Inventory"
if /I "%~1"=="--run-local" goto local
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0tools\launcher.ps1" -SourceRoot "%~dp0"
if errorlevel 1 (
  echo.
  echo Could not install or update ORC Inventory. Starting the local copy instead.
  if not exist "%~dp0app\app.py" (
    pause
    exit /b 1
  )
  goto local
)
if not exist "%ORC_INSTALL_ROOT%\start_inventory.bat" (
  echo Installed launcher not found.
  pause
  exit /b 1
)
call "%ORC_INSTALL_ROOT%\start_inventory.bat" --run-local %*
exit /b %errorlevel%

:local
if /I "%~1"=="--run-local" shift
if not exist "%~dp0app\app.py" (
  echo Application folder not found: "%~dp0app"
  pause
  exit /b 1
)
cd /d "%~dp0app"
if errorlevel 1 (
  echo Could not open the application folder.
  pause
  exit /b 1
)
if not exist ".venv\inventory-ready.txt" (
  powershell.exe -NoProfile -File "%~dp0app\tools\bootstrap.ps1" -AppDir "%~dp0app"
  if errorlevel 1 (
    echo.
    echo Application setup failed. See the error above.
    pause
    exit /b 1
  )
)
if /I "%~1"=="--setup" (
  ".venv\Scripts\python.exe" shared_inventory.py initialize
  if errorlevel 1 (
    echo Shared inventory setup failed.
    pause
    exit /b 1
  )
  pause
  exit /b 0
)
if /I "%~1"=="--backup" (
  ".venv\Scripts\python.exe" shared_inventory.py backup
  if errorlevel 1 (
    echo Shared inventory backup failed.
    pause
    exit /b 1
  )
  pause
  exit /b 0
)
".venv\Scripts\python.exe" app.py %*
if errorlevel 1 (
  echo Inventory could not start or stopped with an error.
  pause
  exit /b 1
)
pause
