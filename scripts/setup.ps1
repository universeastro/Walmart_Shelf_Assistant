param([switch]$WithErp)

$ErrorActionPreference = 'Stop'
$projectRoot = Split-Path -Parent $PSScriptRoot
Set-Location $projectRoot

if (-not (Test-Path '.venv\Scripts\python.exe')) {
    python -m venv .venv
}
$python = '.venv\Scripts\python.exe'
& $python -m pip install --upgrade pip
if ($WithErp) {
    & $python -m pip install -e '.[erp]'
    & $python -m playwright install chromium
}
else {
    & $python -m pip install -e .
}
Write-Output 'Setup complete.'

