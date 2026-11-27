param(
    [string]$PythonPath = (Join-Path $PSScriptRoot '.venv\win7-python38\python.exe')
)

$ErrorActionPreference = 'Stop'
Set-Location -LiteralPath $PSScriptRoot
if (-not (Test-Path -LiteralPath $PythonPath)) {
    throw 'Provide -PythonPath pointing to Python 3.8.10 x64 with requirements-build-win7.txt installed.'
}
& $PythonPath -c "import sys,struct,PyInstaller,windnd; assert sys.version_info[:3] == (3,8,10), 'Requires Python 3.8.10'; assert struct.calcsize('P') == 8, 'Requires x64'; assert PyInstaller.__version__ == '5.13.2', 'Requires PyInstaller 5.13.2'"
if ($LASTEXITCODE -ne 0) { throw 'Legacy build environment check failed.' }

# Separate paths: never clean or replace the regular dist/ bundle.
New-Item -ItemType Directory -Force 'build-win7', 'releases\win7-x64' | Out-Null
& $PythonPath -m PyInstaller --noconfirm --clean --windowed `
    --name WalmartShelfAssistant `
    --distpath 'releases\win7-x64' --workpath 'build-win7\work' --specpath 'build-win7' `
    --icon "$PSScriptRoot\assets\app_icon.ico" --hidden-import windnd `
    --add-data "$PSScriptRoot\excel_mapper.ps1;." `
    --add-data "$PSScriptRoot\excel_ean.ps1;." `
    --add-data "$PSScriptRoot\assets\app_icon.ico;assets" `
    "$PSScriptRoot\app.py"
if ($LASTEXITCODE -ne 0) { throw "PyInstaller failed: $LASTEXITCODE" }

# PyInstaller 5 uses a flat onedir layout; app.py resolves resources beside itself.
$bundle = Join-Path $PSScriptRoot 'releases\win7-x64\WalmartShelfAssistant'
foreach ($file in @('WalmartShelfAssistant.exe', 'python38.dll', 'excel_mapper.ps1', 'excel_ean.ps1', 'assets\app_icon.ico', 'tcl86t.dll', 'tk86t.dll')) {
    if (-not (Test-Path -LiteralPath (Join-Path $bundle $file))) { throw "Missing bundled file: $file" }
}
Copy-Item -LiteralPath 'docs\WIN7.md' -Destination (Join-Path $bundle 'WIN7-README.txt') -Force
Copy-Item -LiteralPath 'check-win7.ps1', 'check-win7.cmd' -Destination $bundle -Force
& $PythonPath -m pip freeze | Set-Content -Encoding UTF8 (Join-Path $bundle 'build-dependencies.txt')
if ($LASTEXITCODE -ne 0) { throw 'Could not record build dependencies.' }
$zip = Join-Path $PSScriptRoot 'releases\WalmartShelfAssistant-Win7-x64.zip'
Compress-Archive -LiteralPath $bundle -DestinationPath $zip -Force
Get-FileHash -LiteralPath $zip -Algorithm SHA256
Write-Host "Built: $zip"
Write-Host 'Target: Windows 7 SP1 x64, PowerShell 5.1, Microsoft Excel. Target-machine testing still required.'
