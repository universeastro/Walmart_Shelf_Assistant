param(
    [Parameter(Mandatory=$true)][string]$TemplatePath,
    [Parameter(Mandatory=$true)][string]$OutputPath,
    [Parameter(Mandatory=$true)][string]$SheetName,
    [Parameter(Mandatory=$true)][string]$Columns,
    [Parameter(Mandatory=$true)][int]$StartRow,
    [Parameter(Mandatory=$true)][int]$EndRow
)
$ErrorActionPreference = 'Stop'
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$tpl = $null
$out = $null
try {
    $tpl = $excel.Workbooks.Open((Resolve-Path $TemplatePath).Path, 0, $true)
    $out = $excel.Workbooks.Open((Resolve-Path $OutputPath).Path, 0, $true)
    $tw = $tpl.Worksheets.Item($SheetName)
    $ow = $out.Worksheets.Item($SheetName)
    $diff = 0
    $checked = 0
    foreach ($c in ($Columns -split ',')) {
        $addr = "${c}${StartRow}:${c}${EndRow}"
        $tr = $tw.Range($addr)
        $or = $ow.Range($addr)
        try {
            $tv = $tr.NumberFormat
            $ov = $or.NumberFormat
            for ($i = 1; $i -le ($EndRow - $StartRow + 1); $i++) {
                $a = if ($tv -is [System.Array]) { $tv.GetValue($i, 1) } else { $tv }
                $b = if ($ov -is [System.Array]) { $ov.GetValue($i, 1) } else { $ov }
                $checked++
                if ([string]$a -cne [string]$b) {
                    $diff++
                    if ($diff -le 10) { Write-Output "DIFF $c row $($StartRow + $i - 1): template=[$a] output=[$b]" }
                }
            }
        } finally {
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($tr)
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($or)
        }
    }
    Write-Output "checked=$checked format-diffs=$diff"
    if ($diff -gt 0) { exit 1 }
    Write-Output 'PASS: written-region number formats identical to template.'
} finally {
    if ($tpl) { try { $tpl.Close($false) } catch {} }
    if ($out) { try { $out.Close($false) } catch {} }
    try { $excel.Quit() } catch {}
}
