param(
    [Parameter(Mandatory = $true)]
    [string]$SourceRoot
)

$ErrorActionPreference = "Stop"
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$Repository = "https://github.com/kxisshan/ORC_Inventory"
$ApiRepository = "https://api.github.com/repos/kxisshan/ORC_Inventory"
$InstallRoot = "C:\Users\Public\Documents\ORC_Inventory"

function Find-PackageRoot {
    param([string]$Root)

    if (!(Test-Path -LiteralPath $Root -PathType Container)) {
        return $null
    }
    $direct = Join-Path $Root "start_inventory.bat"
    if ((Test-Path -LiteralPath $direct) -and
        (Test-Path -LiteralPath (Join-Path $Root "app\app.py"))) {
        return (Resolve-Path -LiteralPath $Root).Path
    }
    $candidate = Get-ChildItem -LiteralPath $Root -Filter "start_inventory.bat" -File -Recurse |
        Where-Object { Test-Path -LiteralPath (Join-Path $_.DirectoryName "app\app.py") } |
        Select-Object -First 1
    if ($candidate) {
        return $candidate.DirectoryName
    }
    return $null
}

function Get-RemoteRevision {
    try {
        $headers = @{ "User-Agent" = "ORC-Inventory-Launcher" }
        $commit = Invoke-RestMethod -UseBasicParsing -Headers $headers `
            -Uri "$ApiRepository/commits/main"
        if (!$commit.sha) {
            throw "GitHub did not return a commit revision."
        }
        return [string]$commit.sha
    }
    catch {
        Write-Host "GitHub is unavailable; continuing with the installed version."
        return $null
    }
}

function Get-InstalledRevision {
    $marker = Join-Path $InstallRoot ".orc-version"
    if (Test-Path -LiteralPath $marker -PathType Leaf) {
        return (Get-Content -LiteralPath $marker -Raw).Trim()
    }
    return $null
}

function Test-PathInside {
    param([string]$RelativePath)
    $parts = $RelativePath -split "[\\/]"
    return ($parts -notcontains ".venv" -and
        $parts -notcontains "data" -and
        $parts -notcontains "__pycache__")
}

function Copy-Package {
    param(
        [string]$PackageRoot,
        [string]$Destination
    )

    $package = Find-PackageRoot $PackageRoot
    if (!$package) {
        throw "The downloaded package does not contain a valid ORC Inventory application."
    }
    New-Item -ItemType Directory -Path $Destination -Force | Out-Null
    foreach ($file in @(Get-ChildItem -LiteralPath $package -File -Recurse -Force)) {
        $relative = $file.FullName.Substring($package.Length).TrimStart("\")
        if (!(Test-PathInside $relative) -or $relative -eq ".orc-version") {
            continue
        }
        $target = Join-Path $Destination $relative
        New-Item -ItemType Directory -Path (Split-Path -Parent $target) -Force | Out-Null
        Copy-Item -LiteralPath $file.FullName -Destination $target -Force
    }
}

function Install-FromGitHub {
    param([string]$Revision)

    $temp = Join-Path ([IO.Path]::GetTempPath()) ("orc-inventory-" + [guid]::NewGuid().ToString("N"))
    New-Item -ItemType Directory -Path $temp -Force | Out-Null
    try {
        $archive = Join-Path $temp "repository.zip"
        Write-Host "Downloading the ORC Inventory update..."
        Invoke-WebRequest -UseBasicParsing -Headers @{ "User-Agent" = "ORC-Inventory-Launcher" } `
            -Uri "$Repository/archive/refs/heads/main.zip" -OutFile $archive
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        [IO.Compression.ZipFile]::ExtractToDirectory($archive, $temp)
        Copy-Package -PackageRoot $temp -Destination $InstallRoot
        Set-Content -LiteralPath (Join-Path $InstallRoot ".orc-version") `
            -Value $Revision -Encoding ASCII
        return $true
    }
    catch {
        Write-Host ("Could not download the GitHub version; continuing with the installed version. " +
            $_.Exception.Message)
        return $false
    }
    finally {
        if (Test-Path -LiteralPath $temp) {
            Remove-Item -LiteralPath $temp -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
}

function New-InventoryShortcut {
    $icon = Join-Path $InstallRoot "app\static\logo.ico"
    $target = Join-Path $InstallRoot "start_inventory.bat"
    if (!(Test-Path -LiteralPath $target -PathType Leaf)) {
        return
    }
    $desktop = [Environment]::GetFolderPath("Desktop")
    if (!$desktop) {
        return
    }
    $shortcutPath = Join-Path $desktop "ORC Inventory.lnk"
    $shell = New-Object -ComObject WScript.Shell
    $shortcut = $shell.CreateShortcut($shortcutPath)
    $shortcut.TargetPath = $target
    $shortcut.WorkingDirectory = $InstallRoot
    if (Test-Path -LiteralPath $icon -PathType Leaf) {
        $shortcut.IconLocation = "$icon,0"
    }
    $shortcut.Description = "Start ORC Inventory"
    $shortcut.Save()
}

$source = Find-PackageRoot $SourceRoot
$sourceIsInstalled = $false
try {
    $sourceIsInstalled = ((Resolve-Path -LiteralPath $SourceRoot).Path.TrimEnd("\") `
        -ieq $InstallRoot.TrimEnd("\"))
}
catch {
    $sourceIsInstalled = $false
}

$installed = Find-PackageRoot $InstallRoot
$remoteRevision = Get-RemoteRevision
$currentRevision = Get-InstalledRevision

if (!$installed) {
    if ($remoteRevision -and (Install-FromGitHub $remoteRevision)) {
        Write-Host "ORC Inventory installed in $InstallRoot."
    }
    elseif ($source) {
        Copy-Package -PackageRoot $source -Destination $InstallRoot
        Set-Content -LiteralPath (Join-Path $InstallRoot ".orc-version") -Value "local" -Encoding ASCII
        Write-Host "GitHub was unavailable; installed the local package instead."
    }
    else {
        throw "No usable ORC Inventory package was found."
    }
}
elseif ($remoteRevision -and (!$currentRevision -or $remoteRevision -ne $currentRevision)) {
    Write-Host ""
    Write-Host "A newer ORC Inventory version is available."
    Write-Host "Press Enter to update, or Esc to continue with the current version."
    $key = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
    if ($key.VirtualKeyCode -eq 13) {
        [void](Install-FromGitHub $remoteRevision)
    }
}
elseif ($remoteRevision -and !$currentRevision -and !$sourceIsInstalled) {
    [void](Install-FromGitHub $remoteRevision)
}

New-InventoryShortcut
