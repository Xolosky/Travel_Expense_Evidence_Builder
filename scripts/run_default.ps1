# Default launcher -- opens UI without auto-scanning
$ProjectRoot = Split-Path -Parent $PSScriptRoot

Set-Location $ProjectRoot

$VenvActivate = Join-Path $ProjectRoot ".venv\Scripts\Activate.ps1"
if (Test-Path $VenvActivate) {
    & $VenvActivate
}

python -m app.main --ui
