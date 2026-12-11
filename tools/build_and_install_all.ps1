#Requires -Version 5.1
<#
.SYNOPSIS
    Builds every RapidPy Windows app, then installs the successful builds.
.PARAMETER Python
    Build interpreter. Defaults to .venv\Scripts\python.exe, then python on PATH.
.PARAMETER NoDesktop
    Skip desktop shortcuts when installing.
#>
[CmdletBinding()]
param(
    [string]$Python,
    [switch]$NoDesktop,
    [string[]]$Skip = @()
)

# Windows PowerShell 5.1 can surface PyInstaller's stderr as error records.
$ErrorActionPreference = 'Continue'
$repo = Split-Path -Parent $PSScriptRoot
$apps = Import-PowerShellDataFile (Join-Path $PSScriptRoot 'windows_apps.psd1')
# powershell -File passes 'a,b,c' as one string; accept commas either way.
$Skip = @($Skip | ForEach-Object { $_ -split ',' } | ForEach-Object { $_.Trim() } | Where-Object { $_ })
if (-not $Python) {
    $venv = Join-Path $repo '.venv\Scripts\python.exe'
    $Python = if (Test-Path -LiteralPath $venv) { $venv } else { 'python.exe' }
}
$Python = (Get-Command -Name $Python -CommandType Application -ErrorAction Stop).Source
$savedPython = $env:RAPIDPY_BUILD_PYTHON
$savedSkip = $env:RAPIDPY_SKIP_INSTALL
$savedStandalone = $env:RAPIDPY_STANDALONE_APP
$built = @()
$failed = @()
Push-Location $repo
try {
    $env:RAPIDPY_BUILD_PYTHON = $Python
    $env:RAPIDPY_SKIP_INSTALL = '1'
    foreach ($name in $apps.Keys | Sort-Object) {
        if ($Skip -contains $name) { Write-Host "Skipping $name"; continue }
        Write-Host "Building $name"
        $batch = Join-Path $repo "RapidPy\$name\build_windows.bat"
        try {
            if (Test-Path -LiteralPath $batch) {
                & $batch
            } elseif ($name -eq 'rapid_main') {
                & (Join-Path $repo 'installer\build_rapid_main.ps1') -Python $Python
            } elseif ($apps[$name].Standalone) {
                $env:RAPIDPY_STANDALONE_APP = $name
                & $Python -m PyInstaller --noconfirm --clean --workpath "build\$name" installer\rapid_standalone.spec
            } elseif ($name -eq 'install_fwbell_drivers') {
                & $Python -m PyInstaller --noconfirm --clean installer\install_fwbell_drivers.spec
            } else {
                throw "No Windows build entry point for $name."
            }
            if ($LASTEXITCODE -ne 0) { throw "Build exited with code $LASTEXITCODE." }
            $built += $name
            # Install each app as soon as it builds so it appears in Start and on the desktop right away.
            & (Join-Path $PSScriptRoot 'install_windows_apps.ps1') -App $name -NoDesktop:$NoDesktop
        } catch {
            $failed += $name
            Write-Warning "$($name): $($_.Exception.Message)"
        }
    }
} finally {
    Pop-Location
    $env:RAPIDPY_BUILD_PYTHON = $savedPython
    $env:RAPIDPY_SKIP_INSTALL = $savedSkip
    $env:RAPIDPY_STANDALONE_APP = $savedStandalone
}

if ($failed.Count) { throw "Windows build failed for: $($failed -join ', ')" }
