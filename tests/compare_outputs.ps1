param(
    [Parameter(Mandatory=$true)][string]$PathA,
    [Parameter(Mandatory=$true)][string]$PathB,
    [Parameter(Mandatory=$true)][string]$SheetName
)
# Compare two workbooks cell-by-cell over the whole used range of one sheet:
# Value2, NumberFormat and HorizontalAlignment.  Whole columns are read in a
# single COM call so a 3000-row sheet costs seconds, not minutes, and neither
# side is perturbed by per-cell COM state.
$ErrorActionPreference = 'Stop'
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$wa = $null
$wb = $null
$mismatch = 0
$checked = 0
try {
    $wa = $excel.Workbooks.Open((Resolve-Path $PathA).Path, 0, $true)
    $wb = $excel.Workbooks.Open((Resolve-Path $PathB).Path, 0, $true)
    $sa = $wa.Worksheets.Item($SheetName)
    $sb = $wb.Worksheets.Item($SheetName)
    $ua = $sa.UsedRange
    $ub = $sb.UsedRange
    $rowsA = $ua.Rows.Count
    $rowsB = $ub.Rows.Count
    $colsA = $ua.Columns.Count
    $colsB = $ub.Columns.Count
    Write-Output "usedRange A=${rowsA}x${colsA} B=${rowsB}x${colsB}"
    if ($rowsA -ne $rowsB -or $colsA -ne $colsB) {
        Write-Output "FAIL: used-range dimensions differ."
        exit 1
    }
    for ($col = 1; $col -le $colsA; $col++) {
        # Bounded to the used-range rows on purpose: reading a whole column
        # would pull 1,048,576 cells per side.
        $ra = $sa.Range($sa.Cells.Item(1, $col), $sa.Cells.Item($rowsA, $col))
        $rb = $sb.Range($sb.Cells.Item(1, $col), $sb.Cells.Item($rowsA, $col))
        try {
            $va = $ra.Value2
            $vb = $rb.Value2
            $fa = $ra.NumberFormat
            $fb = $rb.NumberFormat
            $ha = $ra.HorizontalAlignment
            $hb = $rb.HorizontalAlignment
            for ($row = 1; $row -le $rowsA; $row++) {
                $checked++
                $x = if ($va -is [System.Array]) { $va.GetValue($row, 1) } else { $va }
                $y = if ($vb -is [System.Array]) { $vb.GetValue($row, 1) } else { $vb }
                if ([string]$x -cne [string]$y) {
                    $mismatch++
                    if ($mismatch -le 10) { Write-Output "DIFF value col=$col row=$row A=[$x] B=[$y]" }
                }
                $fx = if ($fa -is [System.Array]) { $fa.GetValue($row, 1) } else { $fa }
                $fy = if ($fb -is [System.Array]) { $fb.GetValue($row, 1) } else { $fb }
                if ([string]$fx -cne [string]$fy) {
                    $mismatch++
                    if ($mismatch -le 10) { Write-Output "DIFF numberformat col=$col row=$row A=[$fx] B=[$fy]" }
                }
                $hx = if ($ha -is [System.Array]) { $ha.GetValue($row, 1) } else { $ha }
                $hy = if ($hb -is [System.Array]) { $hb.GetValue($row, 1) } else { $hb }
                if ([string]$hx -cne [string]$hy) {
                    $mismatch++
                    if ($mismatch -le 10) { Write-Output "DIFF alignment col=$col row=$row A=[$hx] B=[$hy]" }
                }
            }
        } finally {
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ra)
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($rb)
        }
    }
    Write-Output "checked=$checked cells-with-3-properties; mismatches=$mismatch"
    if ($mismatch -gt 0) { Write-Output 'FAIL'; exit 1 }
    Write-Output 'IDENTICAL'
} finally {
    if ($wa) { try { $wa.Close($false) } catch {} }
    if ($wb) { try { $wb.Close($false) } catch {} }
    try { $excel.Quit() } catch {}
}
