# Compatible with the PowerShell 2.0 included in Windows 7.
$ErrorActionPreference = 'Stop'
$failed = $false
Write-Host 'Walmart Shelf Assistant - legacy environment check'
Write-Host ('Windows version: ' + [Environment]::OSVersion.Version)
$is64 = ($env:PROCESSOR_ARCHITECTURE -eq 'AMD64' -or $env:PROCESSOR_ARCHITEW6432 -eq 'AMD64')
Write-Host ('64-bit Windows: ' + $is64)
if (-not $is64) { $failed = $true }
$ucrt = Test-Path -LiteralPath (Join-Path $env:SystemRoot 'System32\ucrtbase.dll')
Write-Host ('Universal C Runtime installed: ' + $ucrt)
if (-not $ucrt) {
    Write-Host 'NEEDED: Universal C Runtime system update (KB2999226 or a superseding update).'
    $failed = $true
}
Write-Host ('PowerShell: ' + $PSVersionTable.PSVersion)
if ($PSVersionTable.PSVersion -lt [Version]'5.1') {
    Write-Host 'NEEDED: Windows Management Framework 5.1 (and its .NET prerequisite).'
    $failed = $true
}
$excel = [Type]::GetTypeFromProgID('Excel.Application')
if ($null -eq $excel) {
    Write-Host 'NEEDED: Microsoft Excel desktop. WPS alone is insufficient.'
    $failed = $true
} else {
    Write-Host 'Excel COM registration: found (actual workbook operation not tested).'
}
if ($failed) {
    Write-Host 'RESULT: prerequisites missing. See WIN7-README.txt.'
    exit 1
}
Write-Host 'RESULT: basic checks passed. Start the app and test a workbook copy.'
exit 0
