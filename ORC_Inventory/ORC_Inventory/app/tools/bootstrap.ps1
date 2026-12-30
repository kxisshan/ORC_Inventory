param([string]$AppDir)

$ErrorActionPreference = "Stop"

function Test-PythonExecutable {
    param([string]$Executable)

    if (!(Test-Path -LiteralPath $Executable -PathType Leaf)) {
        return $false
    }
    $previous = $ErrorActionPreference
    $ErrorActionPreference = "Continue"
    try {
        $global:LASTEXITCODE = $null
        $output = & $Executable -c "import sys; sys.exit(0 if sys.version_info >= (3, 10) else 1)" 2>&1
        if ($null -eq $LASTEXITCODE) {
            throw "Could not launch Python at $Executable. $($output -join ' ')"
        }
        return ($LASTEXITCODE -eq 0)
    }
    finally {
        $ErrorActionPreference = $previous
    }
}

function Find-ExistingPython {
    if ($env:LOCALAPPDATA) {
        $private = Join-Path $env:LOCALAPPDATA "Programs\ORCInventory\Python314\python.exe"
        if (Test-PythonExecutable $private) {
            return $private
        }
    }

    $commands = @(Get-Command python.exe -CommandType Application -All -ErrorAction SilentlyContinue)
    foreach ($command in $commands) {
        if ($command -and $command.Source -notmatch '[\\/]Microsoft[\\/]WindowsApps[\\/]python\.exe$' -and
            (Test-PythonExecutable $command.Source)) {
            return $command.Source
        }
    }

    $launcher = Get-Command py.exe -CommandType Application -ErrorAction SilentlyContinue
    if ($launcher) {
        $previous = $ErrorActionPreference
        $ErrorActionPreference = "Continue"
        try {
            $global:LASTEXITCODE = $null
            $output = @(& $launcher.Source -0p 2>&1)
            if ($null -eq $LASTEXITCODE) {
                throw "Could not launch the Python launcher. $($output -join ' ')"
            }
            if ($LASTEXITCODE -eq 0) {
                foreach ($line in $output) {
                    $match = [regex]::Match($line.ToString(), '(?i)([a-z]:\\.*?python(?:[0-9.]*)?\.exe)\s*$')
                    if ($match.Success -and (Test-PythonExecutable $match.Groups[1].Value)) {
                        return $match.Groups[1].Value
                    }
                }
            }
        }
        finally {
            $ErrorActionPreference = $previous
        }
    }

    foreach ($root in @(
        "HKCU:\Software\Python\PythonCore",
        "HKLM:\Software\Python\PythonCore",
        "HKLM:\Software\WOW6432Node\Python\PythonCore"
    )) {
        if (!(Test-Path -LiteralPath $root)) {
            continue
        }
        foreach ($version in @(Get-ChildItem -LiteralPath $root | Sort-Object PSChildName -Descending)) {
            $installPath = Join-Path $version.PSPath "InstallPath"
            if (!(Test-Path -LiteralPath $installPath)) {
                continue
            }
            $key = Get-Item -LiteralPath $installPath
            $executable = $key.GetValue("ExecutablePath")
            if (!$executable -and $key.GetValue("")) {
                $executable = Join-Path $key.GetValue("") "python.exe"
            }
            if ($executable -and (Test-PythonExecutable $executable)) {
                return $executable
            }
        }
    }
    return $null
}

function Get-PythonInstaller {
    $architecture = if ($env:PROCESSOR_ARCHITEW6432) {
        $env:PROCESSOR_ARCHITEW6432
    } else {
        $env:PROCESSOR_ARCHITECTURE
    }
    switch ($architecture) {
        "AMD64" {
            return @{ Name = "python-3.14.11-amd64.exe"; Hash = "6151191bc5710e215e92edd214056313415330105e563c8028b78054539dabae" }
        }
        "ARM64" {
            return @{ Name = "python-3.14.11-arm64.exe"; Hash = "8cdefcf24ce2315a4c36d39a635fa89662d361abcf8a4f9409b45643d5e2742e" }
        }
        "x86" {
            return @{ Name = "python-3.14.11.exe"; Hash = "b25337568e107d111c8129b66fb1fb2f264e45149dc4979da00c3212eb670577" }
        }
        default {
            throw "Unsupported Windows architecture: $architecture"
        }
    }
}

function Install-UserPython {
    if (!$env:LOCALAPPDATA) {
        throw "LOCALAPPDATA is not available; cannot install Python for this user."
    }
    $target = Join-Path $env:LOCALAPPDATA "Programs\ORCInventory\Python314"
    if (Test-Path -LiteralPath $target) {
        throw "Python install folder already exists but is unusable: $target. Ask IT for help."
    }
    $installer = Get-PythonInstaller
    $temp = Join-Path ([System.IO.Path]::GetTempPath()) ("orc-python-" + [guid]::NewGuid().ToString("N"))
    New-Item -ItemType Directory -Path $temp -ErrorAction Stop | Out-Null
    $download = Join-Path $temp $installer.Name
    try {
        Write-Host "Python 3.10 or newer was not found. Downloading the official Python 3.14.11 installer..."
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        Invoke-WebRequest -UseBasicParsing -Uri ("https://www.python.org/ftp/python/3.14.11/" + $installer.Name) -OutFile $download
        $actual = (Get-FileHash -LiteralPath $download -Algorithm SHA256).Hash
        if ($actual -ne $installer.Hash) {
            throw "The downloaded Python installer failed its integrity check."
        }
        Write-Host "Installing Python for the current user..."
        $arguments = @(
            "/passive", "InstallAllUsers=0", "Include_launcher=0", "Include_test=0",
            "Include_pip=1", "PrependPath=0", "Shortcuts=0", "AssociateFiles=0",
            ('TargetDir="' + $target + '"')
        )
        $result = Start-Process -FilePath $download -ArgumentList $arguments -Wait -PassThru
        if ($result.ExitCode -ne 0) {
            throw "Python installer failed with exit code $($result.ExitCode)."
        }
        $executable = Join-Path $target "python.exe"
        if (!(Test-PythonExecutable $executable)) {
            throw "Python did not install correctly in $target."
        }
        return $executable
    }
    finally {
        if (Test-Path -LiteralPath $download) {
            Remove-Item -LiteralPath $download -Force
        }
        Remove-Item -LiteralPath $temp -Force
    }
}

function Invoke-Python {
    param([string]$Executable, [string[]]$Arguments)

    $previous = $ErrorActionPreference
    $ErrorActionPreference = "Continue"
    try {
        $global:LASTEXITCODE = $null
        & $Executable @Arguments
        if ($null -eq $LASTEXITCODE -or $LASTEXITCODE -ne 0) {
            throw "Python command failed: $Executable $($Arguments -join ' ')"
        }
    }
    finally {
        $ErrorActionPreference = $previous
    }
}

function Initialize-InventoryRuntime {
    param([string]$Directory)

    $venv = Join-Path $Directory ".venv"
    $venvPython = Join-Path $venv "Scripts\python.exe"
    $ready = Join-Path $venv "inventory-ready.txt"
    if (Test-Path -LiteralPath $ready -PathType Leaf) {
        return
    }
    if (!(Test-Path -LiteralPath $venvPython -PathType Leaf)) {
        $python = Find-ExistingPython
        if (!$python) {
            $python = Install-UserPython
        }
        Write-Host "Creating the application virtual environment..."
        Invoke-Python $python @("-m", "venv", $venv)
        if (!(Test-Path -LiteralPath $venvPython -PathType Leaf)) {
            throw "Python did not create the virtual environment at $venv."
        }
    }
    elseif (!(Test-PythonExecutable $venvPython)) {
        throw "The existing virtual environment is not usable. Ask IT for help: $venv"
    }
    Write-Host "Installing the application packages..."
    Invoke-Python $venvPython @("-m", "pip", "install", "-r", (Join-Path $Directory "requirements.txt"))
    Set-Content -LiteralPath $ready -Value "ready" -Encoding ASCII
}

if ($MyInvocation.InvocationName -ne ".") {
    try {
        if (!$AppDir) {
            throw "Application directory was not provided."
        }
        Initialize-InventoryRuntime -Directory $AppDir
    }
    catch {
        Write-Error ("Application setup failed: " + $_.Exception.Message + " Check internet access and your organization's software policy, or ask IT for help.") -ErrorAction Continue
        exit 1
    }
}
