param()

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
$repo = Split-Path -Parent $PSScriptRoot
$mapper = Join-Path $repo 'excel_mapper.ps1'
$compareOoxml = Join-Path $repo 'tests\compare_ooxml.py'
$source = Join-Path $repo 'tests\fixtures\A_sample.xls'
$target02 = Join-Path $repo '文件\01\B模板02.xlsx'
$target01 = Join-Path $repo '文件\01\B模板01.xlsx'
$temp = Join-Path ([IO.Path]::GetTempPath()) ('WalmartShelfAssistant-mainline-constants-' + [guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($temp)

function Assert-True([bool]$Condition, [string]$Message) {
    if (-not $Condition) { throw $Message }
}

function Invoke-Mapper([string]$Target, [string]$Output, [string]$ConstantsJson, [string]$OutputMode = 'Replace') {
    $constantsBase64 = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($ConstantsJson))
    $lines = @(& powershell.exe -NoProfile -ExecutionPolicy Bypass -File $mapper `
        -SourcePath $source -TargetPath $Target -OutputPath $Output -Profile Mainline `
        -RowMode All -OutputMode $OutputMode -MainlineConstantsBase64 $constantsBase64 2>&1)
    $payload = $lines[-1] | ConvertFrom-Json
    if ($LASTEXITCODE -ne 0 -or -not $payload.success) {
        throw "映射失败：$($lines -join [Environment]::NewLine)"
    }
    return $payload
}

function Read-Cells([string]$Path, [int]$Row, [string[]]$Columns) {
    $excel = $null
    $workbook = $null
    $worksheet = $null
    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $workbook = $excel.Workbooks.Open($Path, 0, $true)
        $worksheet = $workbook.Worksheets.Item('Product Content And Site Exp')
        $result = @{}
        foreach ($column in $Columns) {
            $cell = $worksheet.Range("${column}${Row}")
            try {
                $result[$column] = [pscustomobject]@{
                    Value = $cell.Value2
                    Formula = [string]$cell.Formula
                    NumberFormat = [string]$cell.NumberFormat
                    HorizontalAlignment = [int]$cell.HorizontalAlignment
                }
            } finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($cell) }
        }
        return $result
    } finally {
        if ($workbook) { $workbook.Close($false) }
        if ($excel) { $excel.Quit() }
        foreach ($item in @($worksheet, $workbook, $excel)) {
            if ($item) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($item) } catch {} }
        }
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
}

$definitions = [ordered]@{
    SpecProductType = @{ Column = 'E'; Value = 'Test Type'; Type = 'Text' }
    ProductIdType = @{ Column = 'F'; Value = 'UPC'; Type = 'Text' }
    BrandName = @{ Column = 'I'; Value = 'Brand 001'; Type = 'Text' }
    CountryOfOrigin = @{ Column = 'L'; Value = 'China'; Type = 'Text' }
    Condition = @{ Column = 'M'; Value = 'New'; Type = 'Text' }
    FulfillmentCenterId = @{ Column = 'N'; Value = '001234567890'; Type = 'Text' }
    InventoryQuantity = @{ Column = 'O'; Value = '12'; Type = 'Number' }
    CountPerPack = @{ Column = 'X'; Value = '2'; Type = 'Number' }
    MultipackQuantity = @{ Column = 'Y'; Value = '3'; Type = 'Number' }
    Prop65WarningRequired = @{ Column = 'Z'; Value = 'No'; Type = 'Text' }
    HasWrittenWarranty = @{ Column = 'AB'; Value = 'Yes - Warranty Text'; Type = 'Text' }
    Unit = @{ Column = 'AC'; Value = 'Inch'; Type = 'Text' }
    Measure = @{ Column = 'AD'; Value = '3.5'; Type = 'Number' }
    AdditionalFeatures = @{ Column = 'AE'; Value = ''; Type = 'Text' }
    Prop65WarningText = @{ Column = 'AV'; Value = 'none'; Type = 'Text' }
    WarrantyText = @{ Column = 'BS'; Value = 'Warranty'; Type = 'Text' }
    VariantAttributeName1 = @{ Column = 'BV'; Value = 'color'; Type = 'Text' }
    VariantAttributeName2 = @{ Column = 'BW'; Value = 'size'; Type = 'Text' }
    SwatchVariantAttribute = @{ Column = 'BY'; Value = 'color'; Type = 'Text' }
    FulfillmentLagTime = @{ Column = 'CG'; Value = '4'; Type = 'Number' }
    ShipsInOriginalPackaging = @{ Column = 'CH'; Value = 'No'; Type = 'Text' }
    MustShipAlone = @{ Column = 'CI'; Value = 'No'; Type = 'Text' }
}

try {
    foreach ($path in @($source, $target02, $target01, $mapper)) {
        Assert-True (Test-Path -LiteralPath $path -PathType Leaf) "缺少测试文件：$path"
    }
    $hash02 = (Get-FileHash -LiteralPath $target02 -Algorithm SHA256).Hash
    $hash01 = (Get-FileHash -LiteralPath $target01 -Algorithm SHA256).Hash
    $values = [ordered]@{}
    foreach ($key in $definitions.Keys) { $values[$key] = $definitions[$key].Value }
    $json = $values | ConvertTo-Json -Compress

    $output02 = Join-Path $temp 'mainline-02.xlsx'
    $first = Invoke-Mapper $target02 $output02 $json
    Assert-True ($first.rowsWritten -eq 1) 'B模板02 应写入 1 行。'
    Assert-True ($first.existingLastRow -eq 9 -and $first.writeStartRow -eq 13) "B模板02 追加起点异常：$($first.existingLastRow)/$($first.writeStartRow)"
    Assert-True ($first.skipped.Count -eq 0) "B模板02 不应缺常量列：$($first.skipped -join '; ')"
    $columns = @($definitions.Values | ForEach-Object { $_.Column })
    $templateCells = Read-Cells $target02 $first.writeStartRow @('I', 'BS')
    $cells = Read-Cells $output02 $first.writeStartRow $columns
    foreach ($key in $definitions.Keys) {
        $definition = $definitions[$key]
        $actual = $cells[$definition.Column].Value
        if ($definition.Value -eq '') {
            Assert-True ($null -eq $actual -or [string]$actual -eq '') "空输入不应写入 $($definition.Column)。"
        } elseif ($definition.Type -eq 'Number') {
            Assert-True ($actual -is [double]) "$($definition.Column) 应写为数值，实际类型 $($actual.GetType().FullName)。"
            Assert-True ([double]$actual -eq [double]::Parse($definition.Value, [Globalization.CultureInfo]::InvariantCulture)) "$($definition.Column) 数值不一致。"
        } else {
            Assert-True ($actual -is [string] -and $actual -ceq $definition.Value) "$($definition.Column) 文本不一致：$actual"
        }
    }
    Assert-True ($cells['BS'].HorizontalAlignment -eq 5) 'Warranty Text 写入单元格必须使用水平对齐“填充”。'
    Assert-True ($cells['I'].HorizontalAlignment -eq $templateCells['I'].HorizontalAlignment) 'Warranty Text 对齐规则不得改变其他常量列。'

    $second = Invoke-Mapper $target02 $output02 $json 'AppendExisting'
    Assert-True ($second.existingLastRow -eq $first.writeStartRow) '常量列不应单独改变追加末行。'
    Assert-True ($second.writeStartRow -eq ($first.writeStartRow + 4)) 'AppendExisting 应保留 3 个空行。'
    $appendCells = Read-Cells $output02 $second.writeStartRow @('E', 'O', 'BS', 'BV', 'BW')
    Assert-True ($appendCells['E'].Value -ceq 'Test Type' -and $appendCells['O'].Value -eq 12) '追加批常量值不正确。'
    Assert-True ($appendCells['BS'].HorizontalAlignment -eq 5) '追加批 Warranty Text 写入单元格必须使用水平对齐“填充”。'
    Assert-True ($appendCells['BV'].Value -ceq 'color' -and $appendCells['BW'].Value -ceq 'size') '追加批重名列未正确区分。'
    $ooxmlLines = @(& py $compareOoxml $target02 $output02 2>&1)
    Assert-True ($LASTEXITCODE -eq 0) "OOXML 结构比较失败：$($ooxmlLines -join [Environment]::NewLine)"

    $output01 = Join-Path $temp 'mainline-01.xlsx'
    $legacy = Invoke-Mapper $target01 $output01 $json
    $missing = @($legacy.skipped | Where-Object { $_ -match 'BW / Variant Attribute Names' })
    $warning = @($legacy.warnings | Where-Object { $_ -match 'BW / Variant Attribute Names' })
    Assert-True ($missing.Count -eq 1 -and $warning.Count -eq 1) 'B模板01 缺少第二个 Variant Attribute Names 时必须明确 skipped + warning。'
    $legacyMappings = @($legacy.mappings | Where-Object { $_.source -eq 'GUI 主线常量' -and $_.targetField -eq 'variant attribute names (+)' })
    Assert-True ($legacyMappings.Count -eq 1 -and $legacyMappings[0].targetColumn -eq 'BN') 'B模板01 只能定位第一个同名列 BN。'

    # 2026-09-21: B模板02 的 BW4 已由 `Variant Attribute Names (+)` 订正为 `Variant Attribute Names 1(+)`，
    # 所以真实模板现在走的是「按修正标题定位」的主路径。为了不丢掉旧模板的回落路径覆盖，
    # 这里反向合成一个**旧表头**模板（把 BW4 改回重复的 `Variant Attribute Names (+)`）。
    $legacyTemplate = Join-Path $temp 'legacy-header-template.xlsx'
    Copy-Item -LiteralPath $target02 -Destination $legacyTemplate
    $excel = $null
    $workbook = $null
    $worksheet = $null
    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $workbook = $excel.Workbooks.Open($legacyTemplate, 0, $false)
        $worksheet = $workbook.Worksheets.Item('Product Content And Site Exp')
        foreach ($row in 3..5) {
            $cell = $worksheet.Range("BW$row")
            try {
                if ([string]$cell.Value2 -eq 'Variant Attribute Names 1(+)') {
                    $cell.Value2 = 'Variant Attribute Names (+)'
                }
            } finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($cell) }
        }
        $workbook.Save()
    } finally {
        if ($workbook) { $workbook.Close($false) }
        if ($excel) { $excel.Quit() }
        foreach ($item in @($worksheet, $workbook, $excel)) {
            if ($item) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($item) }
        }
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
    $legacyOutput = Join-Path $temp 'legacy-header-output.xlsx'
    $legacyResult = Invoke-Mapper $legacyTemplate $legacyOutput $json
    $legacyBwMapping = @($legacyResult.mappings | Where-Object {
        $_.targetField -eq 'variant attribute names (+)' -and $_.targetColumn -eq 'BW'
    })
    Assert-True ($legacyBwMapping.Count -eq 1) 'Legacy duplicate BW header must fall back to the 2nd same-named column.'
    $legacyCells = Read-Cells $legacyOutput $legacyResult.writeStartRow @('BV', 'BW')
    Assert-True ($legacyCells['BV'].Value -ceq 'color' -and $legacyCells['BW'].Value -ceq 'size') 'Legacy duplicate headers must receive distinct constants.'

    Assert-True ((Get-FileHash -LiteralPath $target02 -Algorithm SHA256).Hash -eq $hash02) 'B模板02 原文件被修改。'
    Assert-True ((Get-FileHash -LiteralPath $target01 -Algorithm SHA256).Hash -eq $hash01) 'B模板01 原文件被修改。'
    Write-Output 'PASS: Mainline constants columns=22 numeric=5 text=17 warranty-alignment=fill scoped=true blank-preserved=true append=true duplicate-columns=true legacy-duplicate-headers=true legacy-missing=true ooxml=true original-hash=true'
} finally {
    if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp -Recurse -Force }
}
