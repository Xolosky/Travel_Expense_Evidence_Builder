# Run Travel Expense Evidence Builder UI
$ProjectRoot = Split-Path -Parent $PSScriptRoot

Set-Location $ProjectRoot

$VenvActivate = Join-Path $ProjectRoot ".venv\Scripts\Activate.ps1"
if (Test-Path $VenvActivate) {
    & $VenvActivate
}

Write-Host "[Travel Expense Evidence Builder] Starting UI..." -ForegroundColor Cyan
python -m app.main --ui
