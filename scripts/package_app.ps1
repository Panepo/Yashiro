param(
    [string]$Python = (Join-Path $PSScriptRoot "..\.venv\Scripts\python.exe"),
    [string]$OutputRoot = (Join-Path $PSScriptRoot "..")
)

$ErrorActionPreference = "Stop"
$ProjectRoot = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
$OutputRoot = [System.IO.Path]::GetFullPath($OutputRoot)
$BuildDir = Join-Path $OutputRoot "build\pyinstaller"
$DistDir = Join-Path $OutputRoot "dist"

New-Item -ItemType Directory -Force -Path $BuildDir, $DistDir | Out-Null

& $Python -m PyInstaller `
    --noconfirm `
    --onefile `
    --windowed `
    --name "OutlookEmailReports" `
    --hidden-import "win32timezone" `
    --paths $ProjectRoot `
    --specpath $BuildDir `
    --workpath $BuildDir `
    --distpath $DistDir `
    (Join-Path $PSScriptRoot "run_packaged_app.py")

if ($LASTEXITCODE -ne 0) {
    throw "PyInstaller failed with exit code $LASTEXITCODE."
}

Write-Host "Built: $(Join-Path $DistDir 'OutlookEmailReports.exe')"
