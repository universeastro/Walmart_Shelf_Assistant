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
$env:PYTHONPATH = "$projectRoot\src;$projectRoot\.vendor"
Set-Location $projectRoot
& $python -m compileall -q src
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
& $python -m unittest discover -s tests -v
exit $LASTEXITCODE
