param(
    [string]$Destination = (Join-Path ([Environment]::GetFolderPath("Desktop")) "Lab Inventory.lnk")
)

$ErrorActionPreference = "Stop"
$app = Split-Path -Parent $PSScriptRoot
$root = Split-Path -Parent $app
$launcher = Join-Path $root "start_inventory.bat"
$icon = Join-Path $app "static\logo.ico"

if (!(Test-Path -LiteralPath $launcher -PathType Leaf)) {
    throw "Inventory launcher not found: $launcher"
}
if (!(Test-Path -LiteralPath $icon -PathType Leaf)) {
    throw "Inventory icon not found: $icon"
}
if (Test-Path -LiteralPath $Destination) {
    throw "Shortcut already exists; choose a different destination: $Destination"
}

$shell = New-Object -ComObject WScript.Shell
$shortcut = $shell.CreateShortcut($Destination)
$shortcut.TargetPath = $launcher
$shortcut.WorkingDirectory = $root
$shortcut.IconLocation = "$icon,0"
$shortcut.Description = "Start Lab Inventory"
$shortcut.Save()
Write-Host "Created shortcut: $Destination"
