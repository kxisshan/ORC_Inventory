@echo off
title Lab Inventory
if not exist "%~dp0app\app.py" (
  echo Application folder not found: "%~dp0app"
  pause
  exit /b 1
)
if /I "%~1"=="--shortcut" (
  powershell.exe -NoProfile -File "%~dp0app\tools\create_shortcut.ps1"
  if errorlevel 1 (
    echo Could not create the desktop shortcut.
    pause
    exit /b 1
  )
  pause
  exit /b 0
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
