# Build a standalone portable Windows executable (dist\OutlookMonitor.exe).
# Usage:
#   .\build.ps1
#   .\build.ps1 -PythonExe "C:\Path\To\python.exe"
param(
    [string]$PythonExe = "python"
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $root

$pyinstallerArgs = @(
    "--noconfirm",
    "--clean",
    "--onefile",
    "--windowed",
    "--name", "OutlookMonitor",
    "--collect-data", "certifi",
    "--hidden-import", "winsound",
    "--exclude-module", "unittest",
    "--exclude-module", "pydoc",
    "--exclude-module", "test",
    "--exclude-module", "xmlrpc",
    "--exclude-module", "setuptools",
    "--exclude-module", "pkg_resources",
    "--distpath", "dist",
    "--workpath", "build",
    "--specpath", "build",
    "main.py"
)

& $PythonExe -m PyInstaller @pyinstallerArgs
if ($LASTEXITCODE -ne 0) {
    throw "PyInstaller build failed with exit code $LASTEXITCODE"
}

$built = Join-Path $root "dist\OutlookMonitor.exe"
if (-not (Test-Path $built)) {
    throw "Build output not found: $built"
}

$sizeBytes = (Get-Item $built).Length
$sizeMB = [Math]::Round($sizeBytes / 1MB, 2)
Write-Host "Built: $built ($sizeMB MB / $sizeBytes bytes)"
