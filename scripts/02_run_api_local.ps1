$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $PSScriptRoot
$Python = Join-Path $Root ".venv\Scripts\python.exe"

if (-not (Test-Path -LiteralPath $Python)) {
    throw "Virtual environment belum ada. Jalankan 01_setup_local.ps1 terlebih dahulu."
}

$env:PPT_API_KEY = "local-test-key"
$env:PPT_WEEKLY_TEMPLATE_PATH = Join-Path $Root "templates\TEMPLATE_FE_Weekly_Performance_Report.pptx"
$env:PPT_MONTHLY_TEMPLATE_PATH = Join-Path $Root "templates\TEMPLATE_FE_Monthly_Performance_Report.pptx"
$env:PPT_TEMP_DIRECTORY = Join-Path $env:TEMP "msco-fe-ppt-api"
$env:MAX_REQUEST_SIZE_MB = "30"
$env:MAX_ASSET_SIZE_MB = "10"

Set-Location -LiteralPath $Root
& $Python -m uvicorn app.main:app --host 127.0.0.1 --port 8000
