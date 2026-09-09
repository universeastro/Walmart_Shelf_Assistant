# One-step rebuild of the packaged app.
# Usage: powershell -File packaging/build.ps1
# Note: PyInstaller wipes dist/沃尔玛上架助手/ on rebuild, so the external
# config/templates/scripts folders are copied back in afterwards.
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot

py -m PyInstaller "$PSScriptRoot\walmart_app.spec" --noconfirm --distpath "$root\dist" --workpath "$root\build\pyi"
Copy-Item -Recurse -Force "$root\config", "$root\templates", "$root\scripts" "$root\dist\沃尔玛上架助手\"
Write-Host "Done: $root\dist\沃尔玛上架助手\沃尔玛上架助手.exe"
