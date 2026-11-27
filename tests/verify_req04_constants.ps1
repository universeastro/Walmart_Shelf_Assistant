param(
    [string]$SourcePath = (Join-Path $PSScriptRoot '..\文件\04\A模板.xls'),
    [string]$TargetPath = (Join-Path $PSScriptRoot '..\文件\04\B模板.xlsx')
)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
$mapper = Join-Path $PSScriptRoot '..\excel_mapper.ps1'
$ooxmlComparer = Join-Path $PSScriptRoot 'compare_ooxml.py'
$tempRoot = Join-Path ([IO.Path]::GetTempPath()) ('wsa-req04-constants-' + [guid]::NewGuid().ToString('N'))
$fullOutput = Join-Path $tempRoot 'full.xlsx'
$partialOutput = Join-Path $tempRoot 'partial.xlsx'
$excel = $null
$outputWb = $null
$templateWb = $null
$outputWs = $null
$templateWs = $null

function Assert-True([bool]$Condition, [string]$Message) {
    if (-not $Condition) { throw $Message }
}

function Invoke-Req04Constants([string]$OutputPath, [hashtable]$Values) {
    $json = $Values | ConvertTo-Json -Compress
    $encoded = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($json))
    $raw = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $mapper `
        -SourcePath $SourcePath -TargetPath $TargetPath -OutputPath $OutputPath `
        -Profile Req04 -RowMode All -OutputMode Replace -Req04UnitConstantsBase64 $encoded |
        Select-Object -Last 1
    Assert-True ($LASTEXITCODE -eq 0) "Req04 constants mapper failed: $raw"
    return $raw | ConvertFrom-Json
}

function Get-Signature($Worksheet, [int]$Row, [int]$Column) {
    $cell = $Worksheet.Cells.Item($Row, $Column)
    try {
        return @([string]$cell.Value2, [string]$cell.NumberFormat, [string]$cell.HorizontalAlignment) -join '|'
    } finally {
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($cell)
    }
}

try {
    New-Item -ItemType Directory -Force -Path $tempRoot | Out-Null
    $sourceHash = (Get-FileHash -Algorithm SHA256 -LiteralPath $SourcePath).Hash
    $targetHash = (Get-FileHash -Algorithm SHA256 -LiteralPath $TargetPath).Hash

    $fullValues = @{
        AssembledProductDepthUnit = 'in'
        AssembledProductHeightUnit = 'cm'
        AssembledProductWeightUnit = 'lb'
        AssembledProductWidthUnit = 'mm'
    }
    $full = Invoke-Req04Constants $fullOutput $fullValues
    Assert-True ($full.success -eq $true) 'Full constants run did not return success=true.'
    Assert-True ($full.rowsRead -eq 306 -and $full.rowsWritten -eq 306) 'Full constants row count changed.'
    Assert-True ($full.existingLastRow -eq 9 -and $full.writeStartRow -eq 10) 'Unit constants changed append detection.'
    Assert-True ($full.mappings.Count -eq 11) "Expected 11 mappings, got $($full.mappings.Count)."
    $constantMappings = @($full.mappings | Where-Object { $_.sourceMethod -eq 'parameter' })
    Assert-True (($constantMappings.targetColumn -join ',') -eq 'AO,AQ,AS,AU') 'Unit target columns are incorrect.'
    Assert-True (@($constantMappings | Where-Object { $_.targetMethod -ne 'header' }).Count -eq 0) 'Unit targets did not resolve by header path.'
    Assert-True ($full.warnings.Count -eq 0) "Unexpected warnings: $($full.warnings -join '; ')"

    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $outputWb = $excel.Workbooks.Open((Resolve-Path $fullOutput).Path, 0, $true)
    $templateWb = $excel.Workbooks.Open((Resolve-Path $TargetPath).Path, 0, $true)
    $outputWs = $outputWb.Worksheets.Item('Product Content And Site Exp')
    $templateWs = $templateWb.Worksheets.Item('Product Content And Site Exp')
    $expectedColumns = @{ 41 = 'in'; 43 = 'cm'; 45 = 'lb'; 47 = 'mm' }
    # 追加语义为「紧贴末行」（C17 ⑦）：模板末行 9 → 写入 10..315。
    foreach ($row in 10..315) {
        foreach ($column in $expectedColumns.Keys) {
            $cell = $outputWs.Cells.Item($row, $column)
            try {
                Assert-True ($cell.Value2 -is [string]) "Cell $($cell.Address()) is not text."
                Assert-True ([string]$cell.Value2 -ceq $expectedColumns[$column]) "Cell $($cell.Address()) has the wrong constant."
            } finally {
                [void][Runtime.InteropServices.Marshal]::ReleaseComObject($cell)
            }
        }
        foreach ($column in @(29, 30, 31)) {
            Assert-True ((Get-Signature $outputWs $row $column) -ceq (Get-Signature $templateWs $row $column)) "Protected column changed at row $row, column $column."
        }
    }
    foreach ($row in 7..9) {
        foreach ($column in @(29, 30, 31, 41, 43, 45, 47)) {
            Assert-True ((Get-Signature $outputWs $row $column) -ceq (Get-Signature $templateWs $row $column)) "Template sample cell changed at row $row, column $column."
        }
    }
    $outputWb.Close($false)
    $templateWb.Close($false)
    $excel.Quit()
    foreach ($object in @($outputWs, $templateWs, $outputWb, $templateWb, $excel)) {
        if ($object) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($object) }
    }
    $outputWs = $null; $templateWs = $null; $outputWb = $null; $templateWb = $null; $excel = $null

    $comparison = & py $ooxmlComparer $TargetPath $fullOutput 2>&1
    Assert-True ($LASTEXITCODE -eq 0) "Req04 Unit constants changed OOXML rules: $($comparison -join [Environment]::NewLine)"

    $partial = Invoke-Req04Constants $partialOutput @{
        AssembledProductDepthUnit = 'in'
        AssembledProductWeightUnit = 'lb'
    }
    Assert-True ($partial.mappings.Count -eq 9) "Partial run should have 9 mappings, got $($partial.mappings.Count)."
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $outputWb = $excel.Workbooks.Open((Resolve-Path $partialOutput).Path, 0, $true)
    $outputWs = $outputWb.Worksheets.Item('Product Content And Site Exp')
    foreach ($row in @(10, 315)) {
        Assert-True ([string]$outputWs.Cells.Item($row, 41).Value2 -ceq 'in') "Partial AO$row is incorrect."
        Assert-True ([string]$outputWs.Cells.Item($row, 45).Value2 -ceq 'lb') "Partial AS$row is incorrect."
        Assert-True ([string]$outputWs.Cells.Item($row, 43).Value2 -ceq '') "Unfilled AQ$row was written."
        Assert-True ([string]$outputWs.Cells.Item($row, 47).Value2 -ceq '') "Unfilled AU$row was written."
    }
    $outputWb.Close($false)
    $excel.Quit()
    foreach ($object in @($outputWs, $outputWb, $excel)) {
        if ($object) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($object) }
    }
    $outputWs = $null; $outputWb = $null; $excel = $null

    Assert-True ((Get-FileHash -Algorithm SHA256 -LiteralPath $SourcePath).Hash -eq $sourceHash) 'Source hash changed.'
    Assert-True ((Get-FileHash -Algorithm SHA256 -LiteralPath $TargetPath).Hash -eq $targetHash) 'Target hash changed.'
    Write-Output 'PASS: Req04 Unit constants rows=306 columns=AO,AQ,AS,AU text=true protected=AC,AD,AE append-start=true partial=true original-hash=true'
} finally {
    foreach ($book in @($outputWb, $templateWb)) { if ($book) { try { $book.Close($false) } catch {} } }
    if ($excel) { try { $excel.Quit() } catch {} }
    foreach ($object in @($outputWs, $templateWs, $outputWb, $templateWb, $excel)) {
        if ($object) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($object) } catch {} }
    }
    if (Test-Path -LiteralPath $tempRoot) { Remove-Item -LiteralPath $tempRoot -Recurse -Force }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
