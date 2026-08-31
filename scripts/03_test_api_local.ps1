$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $PSScriptRoot
$Python = Join-Path $Root ".venv\Scripts\python.exe"

if (-not (Test-Path -LiteralPath $Python)) {
    throw "Virtual environment belum ada. Jalankan 01_setup_local.ps1 terlebih dahulu."
}

& $Python (Join-Path $PSScriptRoot "build_sample_request.py") --report-type weekly
& $Python (Join-Path $PSScriptRoot "test_api.py") --report-type weekly
& $Python (Join-Path $PSScriptRoot "build_sample_request.py") --report-type monthly
& $Python (Join-Path $PSScriptRoot "test_api.py") --report-type monthly
