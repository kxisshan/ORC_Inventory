@echo off
setlocal EnableExtensions EnableDelayedExpansion
title Lab Inventory
set "ORC_INSTALL_ROOT=C:\Users\Public\Documents\ORC_Inventory"
if defined ORC_SKIP_UPDATE goto local
if not exist "%ORC_INSTALL_ROOT%\start_inventory.bat" (
  echo.
  echo Do you want to install the ORC Inventory management app?
  echo Press Enter to install, or Esc to continue without installing.
  powershell.exe -NoProfile -Command "$key=$Host.UI.RawUI.ReadKey('NoEcho,IncludeKeyDown'); if($key.VirtualKeyCode -ne 13){exit 1}"
  if errorlevel 1 (
    echo Installation skipped.
    exit /b 0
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
    if exist "%ORC_INSTALL_ROOT%\start_inventory.bat" goto local
    echo No installed ORC Inventory copy was found.
    pause
    exit /b 1
  )
)
set "ORC_SETUP_FAILED=0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "!ORC_LAUNCHER!"
if errorlevel 1 set "ORC_SETUP_FAILED=1"
if defined ORC_TEMP_LAUNCHER del /q "!ORC_TEMP_LAUNCHER!" >nul 2>&1
if "!ORC_SETUP_FAILED!"=="1" (
  echo.
  echo Could not install or update ORC Inventory.
  if exist "%ORC_INSTALL_ROOT%\start_inventory.bat" goto local
  echo No installed ORC Inventory copy was found.
  pause
  exit /b 1
)
if not exist "%ORC_INSTALL_ROOT%\start_inventory.bat" (
  echo Installed launcher not found.
  pause
  exit /b 1
)
set "ORC_SKIP_UPDATE=1"
call "%ORC_INSTALL_ROOT%\start_inventory.bat" %*
exit /b %errorlevel%

:local
set "ORC_APP_ROOT=%ORC_INSTALL_ROOT%\app"
if not exist "%ORC_APP_ROOT%\app.py" (
  echo Installed application folder not found: "%ORC_APP_ROOT%"
  pause
  exit /b 1
)
cd /d "%ORC_APP_ROOT%"
if errorlevel 1 (
  echo Could not open the application folder.
  pause
  exit /b 1
)
if /I "%~1"=="--shortcut" (
  powershell.exe -NoProfile -File "%ORC_APP_ROOT%\tools\create_shortcut.ps1"
  if errorlevel 1 (
    echo Could not create the desktop shortcut.
    pause
    exit /b 1
  )
  pause
  exit /b 0
)
if not exist ".venv\inventory-ready.txt" (
  powershell.exe -NoProfile -File "%ORC_APP_ROOT%\tools\bootstrap.ps1" -AppDir "%ORC_APP_ROOT%"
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
