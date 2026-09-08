param(
    [Parameter(Mandatory=$true)][string]$Command,
    [Parameter(ValueFromRemainingArguments=$true)][string[]]$Arguments
)

$ErrorActionPreference = 'Stop'
$projectRoot = Split-Path -Parent $PSScriptRoot
$venvPython = Join-Path $projectRoot '.venv\Scripts\python.exe'
if (Test-Path $venvPython) {
    $python = $venvPython
}
elseif (Get-Command python -ErrorAction SilentlyContinue) {
    $python = (Get-Command python).Source
}
else {
    throw 'Python 3.10 or later is required. Run scripts\setup.ps1 first.'
}
$previousLocation = Get-Location
Set-Location $projectRoot
$env:PYTHONPATH = "$projectRoot\src;$projectRoot\.vendor"
try {
    & $python -m walmart_xlsx_automation $Command @Arguments
    $exitCode = $LASTEXITCODE
}
finally {
    Set-Location $previousLocation
}
exit $exitCode
