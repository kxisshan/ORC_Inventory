@echo off
setlocal EnableExtensions EnableDelayedExpansion
title Lab Inventory
set "ORC_INSTALL_ROOT=C:\Users\Public\Documents\ORC_Inventory"
if /I "%~1"=="--run-local" goto local
if not exist "%ORC_INSTALL_ROOT%\start_inventory.bat" (
  echo.
  echo Do you want to install the ORC Inventory management app?
  echo Press Enter to install, or Esc to continue without installing.
  powershell.exe -NoProfile -Command "$key=$Host.UI.RawUI.ReadKey('NoEcho,IncludeKeyDown'); if($key.VirtualKeyCode -ne 13){exit 1}"
  if errorlevel 1 (
    echo Installation skipped.
    if not exist "%~dp0app\app.py" (
      pause
      exit /b 0
    )
    goto local
  )
)
set "ORC_LAUNCHER=%~dp0tools\launcher.ps1"
set "ORC_TEMP_LAUNCHER="
if not exist "%ORC_LAUNCHER%" (
  set "ORC_TEMP_LAUNCHER=%TEMP%\orc-inventory-launcher-%RANDOM%.ps1"
  set "ORC_LAUNCHER=!ORC_TEMP_LAUNCHER!"
  powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='Stop'; [Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12; Invoke-WebRequest -UseBasicParsing -Uri 'https://raw.githubusercontent.com/kxisshan/ORC_Inventory/main/ORC_Inventory/ORC_Inventory/tools/launcher.ps1' -OutFile $env:ORC_LAUNCHER | Out-Null"
  if errorlevel 1 (
    echo Could not download the installation helper from GitHub.
    if not exist "%~dp0app\app.py" (
      pause
      exit /b 1
    )
    goto local
  )
)
set "ORC_SETUP_FAILED=0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "!ORC_LAUNCHER!" -SourceRoot "%~dp0."
if errorlevel 1 set "ORC_SETUP_FAILED=1"
if defined ORC_TEMP_LAUNCHER del /q "!ORC_TEMP_LAUNCHER!" >nul 2>&1
if "!ORC_SETUP_FAILED!"=="1" (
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
