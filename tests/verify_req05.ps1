param(
    [string]$SourcePath = (Join-Path $PSScriptRoot '..\文件\05\模板A.xls'),
    [string]$TargetPath = (Join-Path $PSScriptRoot '..\文件\05\模板B.xlsx'),
    [string]$OraclePath = (Join-Path $PSScriptRoot 'fixtures\物流模板填充结果.xlsx')
)

[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$mapper = Join-Path $root 'excel_mapper.ps1'
$temp = Join-Path ([IO.Path]::GetTempPath()) ('WalmartShelfAssistant-req05-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $temp | Out-Null
$excel = $null; $source = $null; $target = $null; $oracle = $null; $output = Join-Path $temp 'visible.xlsx'; $append = Join-Path $temp 'append.xlsx'
function Assert-True([bool]$condition, [string]$message) { if (-not $condition) { throw $message } }
function Get-Md5Shared([string]$path) {
    $stream = [IO.File]::Open((Resolve-Path $path).Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
    $md5 = [Security.Cryptography.MD5]::Create()
    try { return ([BitConverter]::ToString($md5.ComputeHash($stream))).Replace('-', '') }
    finally { $md5.Dispose(); $stream.Dispose() }
}
function Run-Req05([string]$out, [string]$mode = 'Visible', [string]$outputMode = 'Replace', [string]$shipping = '202609999003334741', [string]$fulfillment = '10003242131', [string]$action = 'Add') {
    $raw = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $mapper -SourcePath $SourcePath -TargetPath $TargetPath -OutputPath $out -Profile Req05 -RowMode $mode -OutputMode $outputMode -ShippingTemplateId $shipping -FulfillmentCenterId $fulfillment -ActionType $action | Select-Object -Last 1
    Assert-True ($LASTEXITCODE -eq 0) "Req05 mapper failed: $raw"
    return ($raw | ConvertFrom-Json)
}
function Assert-Req05Failure([string]$sourcePath, [string]$targetPath, [string]$out, [string]$label, [string]$expectedMessage = '') {
    $raw = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $mapper -SourcePath $sourcePath -TargetPath $targetPath -OutputPath $out -Profile Req05 -ShippingTemplateId x -FulfillmentCenterId y -ActionType z | Select-Object -Last 1
    Assert-True ($LASTEXITCODE -ne 0) "$label 未失败: $raw"
    Assert-True (-not (Test-Path -LiteralPath $out)) "$label 失败后留下了输出。"
    if ($expectedMessage) {
        $failure = $raw | ConvertFrom-Json
        Assert-True ([string]$failure.message -like "*$expectedMessage*") "$label 错误提示不可读或不符合契约: $($failure.message)"
    }
}
function Get-CellFormatSignature($cell) {
    $font = $cell.Font
    $interior = $cell.Interior
    try {
        $parts = @(
            [string]$cell.NumberFormat,
            [string]$cell.HorizontalAlignment,
            [string]$cell.VerticalAlignment,
            [string]$font.Name,
            [string]$font.Size,
            [string]$font.Bold,
            [string]$font.Italic,
            [string]$font.Underline,
            [string]$font.Color,
            [string]$interior.Pattern,
            [string]$interior.Color,
            [string]$interior.PatternColor
        )
        foreach ($edge in @(7, 8, 9, 10)) {
            $border = $cell.Borders.Item($edge)
            try {
                $parts += [string]$border.LineStyle
                $parts += [string]$border.Weight
                $parts += [string]$border.Color
            } finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($border) }
        }
        return ($parts -join '|')
    } finally {
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($interior)
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($font)
    }
}
function Assert-CellFormatEqual($actualCell, $expectedCell, [string]$label) {
    Assert-True ((Get-CellFormatSignature $actualCell) -eq (Get-CellFormatSignature $expectedCell)) "单元格格式不匹配: $label"
}
function Get-RowHeight($worksheet, [int]$row) {
    $rowRange = $worksheet.Rows.Item($row)
    try { return [string]$rowRange.RowHeight }
    finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($rowRange) }
}
try {
    $sourceHash = Get-Md5Shared $SourcePath
    $targetHash = Get-Md5Shared $TargetPath
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false; $excel.DisplayAlerts = $false
    $target = $excel.Workbooks.Open((Resolve-Path $TargetPath).Path, 0, $true)
    $targetWs = $target.Worksheets.Item('Precise Delivery')
    $beforeFormat = @{}
    foreach ($address in @('D2','E4','D6','D7','E7','F7','G7','D584')) {
        $cell = $targetWs.Range($address)
        $beforeFormat[$address] = @($cell.NumberFormat, $cell.HorizontalAlignment, $cell.Formula, $cell.Value2)
    }
    $target.Close($false)
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($targetWs)
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($target)
    $targetWs = $null; $target = $null
    $excel.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel); $excel = $null

    $visible = Run-Req05 $output
    Assert-True ($visible.rowsRead -eq 306 -and $visible.rowsWritten -eq 306 -and $visible.rowsHiddenSkipped -eq 66 -and $visible.writeStartRow -eq 7) 'Visible 摘要不符合 306/66/7。'
    Assert-True (Test-Path -LiteralPath $output) 'Visible 输出未生成。'

    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false; $excel.DisplayAlerts = $false
    $target = $excel.Workbooks.Open((Resolve-Path $TargetPath).Path, 0, $true)
    $targetWs = $target.Worksheets.Item('Precise Delivery')
    $oracle = $excel.Workbooks.Open((Resolve-Path $OraclePath).Path, 0, $true)
    $actual = $excel.Workbooks.Open((Resolve-Path $output).Path, 0, $true)
    $actualWs = $actual.Worksheets.Item('Precise Delivery')
    $oracleWs = $oracle.Worksheets.Item('Precise Delivery')
    $templateE7 = $targetWs.Cells.Item(7, 5)
    $templateE240 = $targetWs.Cells.Item(240, 5)
    $oracleE240 = $oracleWs.Cells.Item(240, 5)
    try {
        Assert-True ((Get-CellFormatSignature $templateE240) -ne (Get-CellFormatSignature $templateE7)) '测试模板未保留第 240 行格式缺陷，夹具无法覆盖本次回归。'
        Assert-CellFormatEqual $oracleE240 $templateE7 '人工结果 E240 应使用标准数据行格式'
    } finally {
        foreach ($cell in @($oracleE240, $templateE240, $templateE7)) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($cell) }
    }
    Assert-True ((Get-RowHeight $targetWs 240) -ne (Get-RowHeight $targetWs 7)) '测试模板未保留第 240 行行高缺陷。'
    Assert-True ((Get-RowHeight $oracleWs 240) -eq (Get-RowHeight $targetWs 7)) '人工结果第 240 行未使用标准数据行高度。'
    $checked = 0
    for ($row = 7; $row -le 312; $row++) {
        Assert-True ([string]$actualWs.Cells.Item($row, 4).Value2 -eq [string]$oracleWs.Cells.Item($row, 4).Value2) "SKU 不匹配: D$row"
        Assert-True ([string]$actualWs.Cells.Item($row, 5).Value2 -eq '202609999003334741') "Shipping Template ID 不匹配: E$row"
        Assert-True ([string]$actualWs.Cells.Item($row, 6).Value2 -eq '10003242131') "Fulfillment Center ID 不匹配: F$row"
        Assert-True ([string]$actualWs.Cells.Item($row, 7).Value2 -eq 'Add') "Action Type 不匹配: G$row"
        foreach ($column in 4..7) {
            $actualCell = $actualWs.Cells.Item($row, $column)
            $templateCell = $targetWs.Cells.Item(7, $column)
            try {
                Assert-CellFormatEqual $actualCell $templateCell "首次写入 R$row C$column"
            } finally {
                [void][Runtime.InteropServices.Marshal]::ReleaseComObject($actualCell)
                [void][Runtime.InteropServices.Marshal]::ReleaseComObject($templateCell)
            }
        }
        Assert-True ((Get-RowHeight $actualWs $row) -eq (Get-RowHeight $targetWs 7)) "首次写入行高未规范化: R$row"
        $checked += 4
    }
    Assert-True ($actualWs.Cells.Item(7, 4).Formula -notmatch '^=') 'SKU 公式被复制到目标。'
    foreach ($address in @('D2','E4','D6','D7','E7','F7','G7','D584')) {
        $cell = $actualWs.Range($address)
        Assert-True ([string]$cell.NumberFormat -eq [string]$beforeFormat[$address][0]) "格式被修改: $address"
        Assert-True ([string]$cell.HorizontalAlignment -eq [string]$beforeFormat[$address][1]) "对齐被修改: $address"
        if ($address -notin @('D7','E7','F7','G7')) {
            Assert-True ([string]$cell.Formula -eq [string]$beforeFormat[$address][2]) "公式被修改: $address"
            Assert-True ([string]$cell.Value2 -eq [string]$beforeFormat[$address][3]) "非写入区域被修改: $address"
        } else {
            Assert-True ($cell.HasFormula -eq $false) "写入值意外成为公式: $address"
        }
    }
    foreach ($row in 313..315) { Assert-True ($null -eq $actualWs.Cells.Item($row, 4).Value2) "写入区后第 $row 行不为空。" }
    $actual.Close($false); $oracle.Close($false); $target.Close($false)
    foreach ($object in @($actualWs, $oracleWs, $targetWs, $actual, $oracle, $target)) { if ($object) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($object) } }
    $actualWs = $null; $oracleWs = $null; $actual = $null; $oracle = $null; $target = $null
    $excel.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel); $excel = $null
    $comparison = & py (Join-Path $PSScriptRoot 'compare_ooxml.py') $TargetPath $output
    Assert-True ($LASTEXITCODE -eq 0) "OOXML 结构保留失败: $($comparison -join [Environment]::NewLine)"

    $appended = Run-Req05 $output 'Visible' 'AppendExisting'
    Assert-True ($appended.existingLastRow -eq 312 -and $appended.writeStartRow -eq 313) 'AppendExisting 未按 N+1 从第 313 行写入。'
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false; $excel.DisplayAlerts = $false
    $target = $excel.Workbooks.Open((Resolve-Path $TargetPath).Path, 0, $true)
    $targetWs = $target.Worksheets.Item('Precise Delivery')
    $actual = $excel.Workbooks.Open((Resolve-Path $output).Path, 0, $true)
    $actualWs = $actual.Worksheets.Item('Precise Delivery')
    foreach ($row in @(313, 582, 618)) {
        $sourceRow = 7 + ($row - 313)
        Assert-True ([string]$actualWs.Cells.Item($row, 4).Value2 -eq [string]$actualWs.Cells.Item($sourceRow, 4).Value2) "追加批次 SKU 不一致: D$row"
        Assert-True ([string]$actualWs.Cells.Item($row, 5).Value2 -eq '202609999003334741') "追加批次 Shipping Template ID 不一致: E$row"
        Assert-True ([string]$actualWs.Cells.Item($row, 6).Value2 -eq '10003242131') "追加批次 Fulfillment Center ID 不一致: F$row"
        Assert-True ([string]$actualWs.Cells.Item($row, 7).Value2 -eq 'Add') "追加批次 Action Type 不一致: G$row"
    }
    $formatChecked = 0
    foreach ($row in @((7..312) + (313..618))) {
        foreach ($column in 4..7) {
            $actualCell = $actualWs.Cells.Item($row, $column)
            $templateCell = $targetWs.Cells.Item(7, $column)
            try { Assert-CellFormatEqual $actualCell $templateCell "标准化写入区 R$row C$column" }
            finally {
                [void][Runtime.InteropServices.Marshal]::ReleaseComObject($templateCell)
                [void][Runtime.InteropServices.Marshal]::ReleaseComObject($actualCell)
            }
            $formatChecked++
        }
        Assert-True ((Get-RowHeight $actualWs $row) -eq (Get-RowHeight $targetWs 7)) "标准化写入区行高不一致: R$row"
    }
    $actual.Close($false); $target.Close($false)
    foreach ($object in @($actualWs, $targetWs, $actual, $target)) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($object) }
    $actualWs = $null; $targetWs = $null; $actual = $null; $target = $null
    $excel.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel); $excel = $null
    $appendComparison = & py (Join-Path $PSScriptRoot 'compare_ooxml.py') $TargetPath $output
    Assert-True ($LASTEXITCODE -eq 0) "追加后 OOXML 结构保留失败: $($appendComparison -join [Environment]::NewLine)"

    $all = Run-Req05 $append 'All'
    Assert-True ($all.rowsRead -eq 372 -and $all.rowsHiddenSkipped -eq 0) 'All 摘要不符合 372 行。'
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false; $excel.DisplayAlerts = $false
    $target = $excel.Workbooks.Open((Resolve-Path $TargetPath).Path, 0, $true)
    $targetWs = $target.Worksheets.Item('Precise Delivery')
    $actual = $excel.Workbooks.Open((Resolve-Path $append).Path, 0, $true)
    $actualWs = $actual.Worksheets.Item('Precise Delivery')
    foreach ($row in @(7, 240, 241, 242, 378)) {
        Assert-True (-not [string]::IsNullOrWhiteSpace([string]$actualWs.Cells.Item($row, 4).Value2)) "All 模式 SKU 为空: D$row"
        Assert-True ([string]$actualWs.Cells.Item($row, 5).Value2 -eq '202609999003334741') "All 模式 Shipping Template ID 不一致: E$row"
        Assert-True ([string]$actualWs.Cells.Item($row, 6).Value2 -eq '10003242131') "All 模式 Fulfillment Center ID 不一致: F$row"
        Assert-True ([string]$actualWs.Cells.Item($row, 7).Value2 -eq 'Add') "All 模式 Action Type 不一致: G$row"
        foreach ($column in 4..7) {
            $actualCell = $actualWs.Cells.Item($row, $column)
            $templateCell = $targetWs.Cells.Item(7, $column)
            try {
                Assert-CellFormatEqual $actualCell $templateCell "All 模式 R$row C$column"
                Assert-True ([string]$actualCell.NumberFormat -eq '@') "All 模式未保持文本格式: R$row C$column"
            } finally {
                [void][Runtime.InteropServices.Marshal]::ReleaseComObject($templateCell)
                [void][Runtime.InteropServices.Marshal]::ReleaseComObject($actualCell)
            }
        }
        Assert-True ((Get-RowHeight $actualWs $row) -eq (Get-RowHeight $targetWs 7)) "All 模式行高不一致: R$row"
    }
    $actual.Close($false); $target.Close($false)
    foreach ($object in @($actualWs, $targetWs, $actual, $target)) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($object) }
    $actualWs = $null; $targetWs = $null; $actual = $null; $target = $null
    $excel.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel); $excel = $null
    $badOutput = Join-Path $temp 'bad.xls'
    $bad = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $mapper -SourcePath $SourcePath -TargetPath $TargetPath -OutputPath $badOutput -Profile Req05 -ShippingTemplateId x -FulfillmentCenterId y -ActionType z | Select-Object -Last 1
    Assert-True ($LASTEXITCODE -ne 0 -and -not (Test-Path $badOutput)) 'Req05 未拒绝 .xls 输出。'
    $emptyOutput = Join-Path $temp 'empty-constants.xlsx'
    $emptyRaw = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $mapper -SourcePath $SourcePath -TargetPath $TargetPath -OutputPath $emptyOutput -Profile Req05 | Select-Object -Last 1
    Assert-True ($LASTEXITCODE -eq 0) "Req05 空常量运行失败: $emptyRaw"
    $emptyRun = $emptyRaw | ConvertFrom-Json
    Assert-True ($emptyRun.rowsRead -eq 306 -and $emptyRun.rowsWritten -eq 306) 'Req05 空常量摘要不符合 306 行。'
    Assert-True (Test-Path -LiteralPath $emptyOutput) 'Req05 空常量未生成输出。'
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false; $excel.DisplayAlerts = $false
    $actual = $excel.Workbooks.Open((Resolve-Path $emptyOutput).Path, 0, $true)
    $actualWs = $actual.Worksheets.Item('Precise Delivery')
    foreach ($row in @(7, 240, 312)) {
        $skuCell = $actualWs.Cells.Item($row, 4)
        try { Assert-True (-not [string]::IsNullOrWhiteSpace([string]$skuCell.Value2)) "空常量运行 SKU 为空: D$row" }
        finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($skuCell) }
        foreach ($column in 5..7) {
            $constantCell = $actualWs.Cells.Item($row, $column)
            try {
                Assert-True ([string]$constantCell.Value2 -eq '') "空常量未写为空值: R$row C$column"
                Assert-True ([string]$constantCell.NumberFormat -eq '@') "空常量未保持文本格式: R$row C$column"
            } finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($constantCell) }
        }
    }
    $actual.Close($false)
    foreach ($object in @($actualWs, $actual)) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($object) }
    $actualWs = $null; $actual = $null
    $excel.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel); $excel = $null

    $duplicateSource = Join-Path $temp 'duplicate-source.xls'
    $renamedSheetSource = Join-Path $temp 'renamed-sheet-source.xls'
    $zeroCandidateSource = Join-Path $temp 'zero-candidate-source.xls'
    $ambiguousSource = Join-Path $temp 'ambiguous-source.xls'
    $formulaTarget = Join-Path $temp 'formula-target.xlsx'
    $mergedTarget = Join-Path $temp 'merged-target.xlsx'
    $protectedTarget = Join-Path $temp 'protected-target.xlsx'
    $wrongTarget = Join-Path $temp 'wrong-target.xlsx'
    Copy-Item -LiteralPath $SourcePath -Destination $duplicateSource
    foreach ($copy in @($renamedSheetSource, $zeroCandidateSource, $ambiguousSource)) {
        Copy-Item -LiteralPath $SourcePath -Destination $copy
    }
    foreach ($copy in @($formulaTarget, $mergedTarget, $protectedTarget, $wrongTarget)) {
        Copy-Item -LiteralPath $TargetPath -Destination $copy
    }
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false; $excel.DisplayAlerts = $false
    $book = $excel.Workbooks.Open($duplicateSource, 0, $false)
    $sheet = $book.Worksheets.Item('Sheet0'); $cell = $sheet.Cells.Item(1, 5); $cell.Value2 = '自定义SKU'; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($cell); [void]$book.Save(); $book.Close($false); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($sheet); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($book)
    $book = $excel.Workbooks.Open($formulaTarget, 0, $false)
    $sheet = $book.Worksheets.Item('Precise Delivery'); $cell = $sheet.Range('D7'); [void]$cell.ClearFormats(); $cell.Formula = '=1'; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($cell); [void]$book.Save(); $book.Close($false); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($sheet); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($book)
    $book = $excel.Workbooks.Open($mergedTarget, 0, $false)
    $sheet = $book.Worksheets.Item('Precise Delivery'); $cell = $sheet.Range('D7:D8'); [void]$cell.Merge(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($cell); [void]$book.Save(); $book.Close($false); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($sheet); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($book)
    $book = $excel.Workbooks.Open($protectedTarget, 0, $false)
    $sheet = $book.Worksheets.Item('Precise Delivery'); [void]$sheet.Protect(); [void]$book.Save(); $book.Close($false); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($sheet); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($book)
    $book = $excel.Workbooks.Open($wrongTarget, 0, $false)
    $sheet = $book.Worksheets.Item('Precise Delivery'); $sheet.Name = 'Wrong Sheet'; [void]$book.Save(); $book.Close($false); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($sheet); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($book)
    $book = $excel.Workbooks.Open($renamedSheetSource, 0, $false)
    $sheet = $book.Worksheets.Item('Sheet0'); $sheet.Name = 'Renamed Source'; [void]$book.Save(); $book.Close($false); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($sheet); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($book)
    $book = $excel.Workbooks.Open($zeroCandidateSource, 0, $false)
    $sheet = $book.Worksheets.Item('Sheet0'); $sheet.Name = 'No SKU Source'; $cell = $sheet.Cells.Item(1, 4); $cell.Value2 = 'Not SKU'; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($cell); [void]$book.Save(); $book.Close($false); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($sheet); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($book)
    $book = $excel.Workbooks.Open($ambiguousSource, 0, $false)
    $sheet = $book.Worksheets.Item('Sheet0'); $sheet.Name = 'Candidate A'
    $secondSheet = $book.Worksheets.Add(); $secondSheet.Name = 'Candidate B'; $cell = $secondSheet.Cells.Item(1, 4); $cell.Value2 = '自定义SKU'; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($cell); [void]$book.Save(); $book.Close($false); foreach ($object in @($secondSheet, $sheet, $book)) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($object) }
    $excel.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel); $excel = $null

    $renamedOutput = Join-Path $temp 'renamed-sheet-out.xlsx'
    $renamedRaw = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $mapper -SourcePath $renamedSheetSource -TargetPath $TargetPath -OutputPath $renamedOutput -Profile Req05 -ShippingTemplateId x -FulfillmentCenterId y -ActionType z | Select-Object -Last 1
    Assert-True ($LASTEXITCODE -eq 0) "唯一表头候选工作表未被识别: $renamedRaw"
    $renamedRun = $renamedRaw | ConvertFrom-Json
    Assert-True ($renamedRun.rowsRead -eq 306 -and $renamedRun.rowsWritten -eq 306) '唯一表头候选工作表写入摘要不符合 306 行。'
    Assert-True (Test-Path -LiteralPath $renamedOutput) '唯一表头候选工作表未生成输出。'

    Assert-Req05Failure $duplicateSource $TargetPath (Join-Path $temp 'duplicate-out.xlsx') '重复源表头'
    Assert-Req05Failure $SourcePath $formulaTarget (Join-Path $temp 'formula-out.xlsx') '公式冲突'
    Assert-Req05Failure $SourcePath $mergedTarget (Join-Path $temp 'merged-out.xlsx') '合并冲突'
    Assert-Req05Failure $SourcePath $protectedTarget (Join-Path $temp 'protected-out.xlsx') '保护冲突'
    Assert-Req05Failure $SourcePath $wrongTarget (Join-Path $temp 'wrong-out.xlsx') '错误 profile 模板'
    Assert-Req05Failure $zeroCandidateSource $TargetPath (Join-Path $temp 'zero-candidate-out.xlsx') '零个源工作表候选' '未找到包含“自定义SKU”或“自定义”表头的源工作表'
    Assert-Req05Failure $ambiguousSource $TargetPath (Join-Path $temp 'ambiguous-out.xlsx') '多个源工作表候选' '有多个源工作表包含“自定义SKU”或“自定义”表头'
    # 回归（T142）：输出文件名与模板同名、只有目录不同。Excel 不允许同一实例内
    # 存在两个同名文档，而 Req05 会用同一实例打开原始模板读 D:G 格式基准；
    # 映射器必须在 SaveAs 之前关闭那份模板，否则整批写完后才在保存失败。
    # C37「输出默认名 = 模板同名」把这个条件变成了默认路径，必须锁住。
    $sameNameTplDir = Join-Path $temp 'samename-tpl'
    $sameNameOutDir = Join-Path $temp 'samename-out'
    New-Item -ItemType Directory -Force $sameNameTplDir, $sameNameOutDir | Out-Null
    $sameNameTarget = Join-Path $sameNameTplDir 'SameName.xlsx'
    $sameNameOutput = Join-Path $sameNameOutDir 'SameName.xlsx'
    Copy-Item -LiteralPath $TargetPath -Destination $sameNameTarget
    $sameNameRaw = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $mapper -SourcePath $SourcePath -TargetPath $sameNameTarget -OutputPath $sameNameOutput -Profile Req05 -RowMode Visible -OutputMode Replace -ShippingTemplateId x -FulfillmentCenterId y -ActionType z | Select-Object -Last 1
    Assert-True ($LASTEXITCODE -eq 0) "输出与模板同名时保存失败（Excel 同名文档限制）: $sameNameRaw"
    $sameNameRun = $sameNameRaw | ConvertFrom-Json
    Assert-True ($sameNameRun.rowsWritten -eq 306) "输出与模板同名时写入行数不是 306: $($sameNameRun.rowsWritten)"
    Assert-True (Test-Path -LiteralPath $sameNameOutput) '输出与模板同名时未生成输出文件。'
    Assert-True ((Get-Md5Shared $sameNameTarget) -eq $targetHash) '同名场景下作为模板的那份文件被改写。'

    Assert-True (@(Get-ChildItem -LiteralPath $temp -Filter '.walmart_shelf_assistant_*').Count -eq 0) '失败路径留下了映射器临时文件。'
    Assert-True ((Get-Md5Shared $SourcePath) -eq $sourceHash) '文件 A 原始哈希变化。'
    Assert-True ((Get-Md5Shared $TargetPath) -eq $targetHash) '文件 B 原始哈希变化。'
    Write-Output "PASS: Req05 visible=306 all=372 empty-constants=306 renamed-sheet=true sheet-ambiguity=true cells=$checked normalized-cells=$formatChecked isolated-defect=true format-all=true ooxml=true conflicts=true profile-isolation=true original-hash=true same-name=true"
}
finally {
    foreach ($book in @($actual, $oracle, $target)) { if ($book) { try { $book.Close($false) } catch {} } }
    if ($excel) { try { $excel.Quit() } catch {} }
    foreach ($object in @($actualWs, $oracleWs, $targetWs, $actual, $oracle, $target, $excel)) { if ($object) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($object) } catch {} } }
    if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp -Recurse -Force -ErrorAction SilentlyContinue }
}
