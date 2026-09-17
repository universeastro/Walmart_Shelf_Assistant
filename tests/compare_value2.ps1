param(
    [Parameter(Mandatory=$true)][string]$Left,
    [Parameter(Mandatory=$true)][string]$Right,
    [Parameter(Mandatory=$true)][string]$SheetName,
    [string]$LeftLabel = 'LEFT',
    [string]$RightLabel = 'RIGHT',
    [int]$MaxDiffPrint = 8
)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)

$excel = $null; $wbL = $null; $wbR = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $wbL = $excel.Workbooks.Open([IO.Path]::GetFullPath($Left), 0, $true)
    $wbR = $excel.Workbooks.Open([IO.Path]::GetFullPath($Right), 0, $true)
    $wsL = $wbL.Worksheets.Item($SheetName)
    $wsR = $wbR.Worksheets.Item($SheetName)

    $urL = $wsL.UsedRange
    $urR = $wsR.UsedRange
    $rows = [Math]::Max($urL.Rows.Count, $urR.Rows.Count)
    $cols = [Math]::Max($urL.Columns.Count, $urR.Columns.Count)
    Write-Output "$LeftLabel used = $($urL.Rows.Count)x$($urL.Columns.Count) ; $RightLabel used = $($urR.Rows.Count)x$($urR.Columns.Count) ; compare box = ${rows}x${cols}"

    $rangeL = $wsL.Range($wsL.Cells.Item(1,1), $wsL.Cells.Item($rows,$cols))
    $rangeR = $wsR.Range($wsR.Cells.Item(1,1), $wsR.Cells.Item($rows,$cols))
    $vL = $rangeL.Value2
    $vR = $rangeR.Value2

    $diffByCol = @{}
    $total = 0
    $samples = New-Object System.Collections.Generic.List[string]
    for ($r = 1; $r -le $rows; $r++) {
        for ($c = 1; $c -le $cols; $c++) {
            $a = $vL[$r, $c]
            $b = $vR[$r, $c]
            $same = $false
            if ($null -eq $a -and $null -eq $b) { $same = $true }
            elseif ($null -ne $a -and $null -ne $b) {
                if ($a -is [double] -and $b -is [double]) { $same = ($a -eq $b) }
                else { $same = ([string]$a -ceq [string]$b) }
            }
            if (-not $same) {
                $total++
                if (-not $diffByCol.ContainsKey($c)) {
                    $diffByCol[$c] = New-Object System.Collections.Generic.List[string]
                }
                $diffByCol[$c].Add("r${r}: [$a] vs [$b]")
            }
        }
    }

    Write-Output "TOTAL DIFF CELLS = $total"
    if ($total -gt 0) {
        foreach ($c in ($diffByCol.Keys | Sort-Object)) {
            $list = $diffByCol[$c]
            $letter = $wsL.Cells.Item(1, $c).Address($false, $false) -replace '\d', ''
            Write-Output ("  col {0} ({1}) : {2} diff cells" -f $c, $letter, $list.Count)
            $n = 0
            foreach ($s in $list) {
                if ($n -ge $MaxDiffPrint) { Write-Output "      ... and $($list.Count - $MaxDiffPrint) more"; break }
                Write-Output "      $s"
                $n++
            }
        }
    }
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($rangeL)
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($rangeR)
}
finally {
    foreach ($wb in @($wbL, $wbR)) { if ($null -ne $wb) { $wb.Close($false) } }
    if ($null -ne $excel) { $excel.Quit() }
    foreach ($o in @($wbL, $wbR, $excel)) {
        if ($null -ne $o) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($o) }
    }
    [GC]::Collect()
}
