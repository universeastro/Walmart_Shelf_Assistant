param(
    [Parameter(Mandatory=$true)][string]$SourcePath,
    [int]$StartRow = 2,
    [int]$EndRow = 0
)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '_excel_test_session.ps1')
$excel = New-TestExcel
$excel.Visible = $false
$excel.DisplayAlerts = $false
$src = $null
try {
    $src = $excel.Workbooks.Open((Resolve-Path $SourcePath).Path, 0, $true)
    $s = $src.Worksheets.Item(1)
    if ($EndRow -le 0) { $EndRow = $s.UsedRange.Rows.Count }
    $cols = @('D','E','L','N','O','P','Q','AG','AI','AX')
    $addresses = @()
    foreach ($c in $cols) { $addresses += "${c}${StartRow}:${c}${EndRow}" }
    $range = $s.Range(($addresses -join ','))
    try {
        $visible = $range.SpecialCells(12)
        Write-Output "areas=$($visible.Areas.Count) threshold=200 branch=$(if ($visible.Areas.Count -gt 200) { 'FALLBACK-per-row' } else { 'BLOCK-lookup' })"
    } catch {
        Write-Output "areas=THREW branch=FALLBACK-per-row message=$($_.Exception.Message)"
    }
} finally {
    if ($src) { try { $src.Close($false) } catch {} }
    try { Stop-TestExcel $excel } catch {}
}
