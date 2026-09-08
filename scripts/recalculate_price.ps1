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
Copy-Item -LiteralPath $source -Destination $destination -Force

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
    $workbook = $excel.Workbooks.Open($destination)
    $sheet = $workbook.Worksheets.Item('导入 单位转换')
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
    $workbook.Save()
    $workbook.Close($true)
}
finally {
    $excel.Quit()
    [Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) | Out-Null
}

Write-Output $destination

