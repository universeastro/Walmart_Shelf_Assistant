param(
    [Parameter(Mandatory=$true)][string]$TemplatePath,
    [Parameter(Mandatory=$true)][string]$InputCsv,
    [Parameter(Mandatory=$true)][string]$OutputPath
)

$ErrorActionPreference = 'Stop'
$source = (Resolve-Path -LiteralPath $TemplatePath).Path
$csvPath = (Resolve-Path -LiteralPath $InputCsv).Path
$destination = [System.IO.Path]::GetFullPath($OutputPath)
if ($source -eq $destination) { throw 'OutputPath must not overwrite TemplatePath.' }
if ([System.IO.Path]::GetExtension($destination) -ne '.xlsx') {
    throw "OutputPath must use the .xlsx extension, got: $(Split-Path -Leaf $destination)"
}

# The template may be a legacy .xls (OLE) file: Excel refuses to open such a
# file under an .xlsx name, so work on a temporary copy that keeps the
# template's own extension and save the filled result as real .xlsx (format 51).
$tempPath = [System.IO.Path]::GetFullPath($destination) + ".tmp" + [System.IO.Path]::GetExtension($source)
$diagLog = [System.IO.Path]::GetFullPath($destination) + ".diag.log"
function StepLog([string]$step) {
    try { Add-Content -LiteralPath $diagLog -Value ("{0} step={1}" -f (Get-Date -Format 'HH:mm:ss.fff'), $step) -Encoding UTF8 } catch { }
}
StepLog 'start'
if (Test-Path -LiteralPath $tempPath) { Remove-Item -LiteralPath $tempPath -Force }
Copy-Item -LiteralPath $source -Destination $tempPath -Force
StepLog 'copied'

Add-Type -TypeDefinition 'using System; using System.Runtime.InteropServices; public class Win32 { [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId); }'

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
StepLog 'excel-created'
$workbook = $null
$sheet = $null
$excelPid = 0
$hwnd = $excel.Hwnd
if ($hwnd -ne 0) {
    [uint32]$windowPid = 0
    [Win32]::GetWindowThreadProcessId([IntPtr]$hwnd, [ref]$windowPid) | Out-Null
    $excelPid = $windowPid
}
StepLog ("hwnd={0} excelPid={1} psPid={2}" -f $hwnd, $excelPid, $PID)
try {
    $workbook = $excel.Workbooks.Open($tempPath)
    StepLog 'opened'
    $sheet = $workbook.Worksheets.Item('导入 单位转换')
    StepLog 'sheet-found'
    $sheet.Range('A2:C16601').ClearContents()
    $sheet.Range('H2:J16601').ClearContents()
    $sheet.Range('P2:P16601').ClearContents()
    $rows = Import-Csv -LiteralPath $csvPath
    $rowNumber = 2
    foreach ($row in $rows) {
        $sheet.Cells.Item($rowNumber, 1).Value2 = $row.SKU
        $sheet.Cells.Item($rowNumber, 2).Value2 = [double]$row.CostCNY
        $sheet.Cells.Item($rowNumber, 3).Value2 = [double]$row.WeightG
        $sheet.Cells.Item($rowNumber, 8).Value2 = [double]$row.LengthCM
        $sheet.Cells.Item($rowNumber, 9).Value2 = [double]$row.WidthCM
        $sheet.Cells.Item($rowNumber, 10).Value2 = [double]$row.HeightCM
        $sheet.Cells.Item($rowNumber, 16).Value2 = $row.ImageURL
        $rowNumber++
    }
    $excel.CalculateFullRebuild()
    StepLog 'calculated'
    $workbook.SaveAs($destination, 51)
    StepLog 'saved'
}
finally {
    if ($workbook) {
        $workbook.Close($false)
        [Runtime.InteropServices.Marshal]::FinalReleaseComObject($workbook) | Out-Null
    }
    if ($sheet) { [Runtime.InteropServices.Marshal]::FinalReleaseComObject($sheet) | Out-Null }
    $excel.Quit()
    [Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) | Out-Null
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    if ($excelPid) {
        $diag = "excelPid=$excelPid; psPid=$PID; excelProcesses=" + ((Get-Process -Name EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id }) -join ',')
        try { Add-Content -LiteralPath $diagLog -Value $diag -Encoding UTF8 } catch { }
        Start-Sleep -Milliseconds 500
        if (Get-Process -Id $excelPid -ErrorAction SilentlyContinue) {
            Stop-Process -Id $excelPid -Force
        }
    }
    # Excel may release the temp file handle asynchronously after being
    # killed; retry briefly instead of failing the whole run on a stale lock.
    $attempts = 0
    while ((Test-Path -LiteralPath $tempPath) -and $attempts -lt 10) {
        try {
            Remove-Item -LiteralPath $tempPath -Force -ErrorAction Stop
        } catch {
            Start-Sleep -Milliseconds 300
            $attempts++
        }
    }
}

Write-Output $destination
