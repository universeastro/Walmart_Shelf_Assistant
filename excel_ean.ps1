param(
    [Parameter(Mandatory = $true)]
    [string]$OutputPath,
    [Parameter(Mandatory = $true)]
    [string]$EanPath,
    [int]$StartRow = 0,
    [int]$RowCount = 0,
    [string]$TargetSheet = 'Product Content And Site Exp',
    [string]$TargetHeader = 'Product ID',
    [string]$SkuHeader = 'SKU',
    [string]$SourceHeader = 'EAN编码',
    [int]$EanLength = 13
)

# Allocate EAN codes from file C into the Product ID column of the finished
# output. Instead of deleting the consumed rows, mark them with a theme fill
# color on the EAN column (red → yellow → blue, cycling), so the same code is
# never listed twice while the history stays visible.
#
# Contract with app.py's chain page:
#   -StartRow / -RowCount describe the rows written by step 1 of the chain
#   (writeStartRow + rowsWritten). They are never guessed by scanning.
#
# Color rules (user decision, C36):
#   · three theme colors: red #FF0000 → yellow #FFFF00 → blue #0000FF, in that
#     order, cycling forever;
#   · one batch uses one single color;
#   · two adjacent batches never share a color — the next batch's color is
#     inferred from the LAST filled row in file C (its color + one step);
#   · only the EAN column cells are filled, not the whole row;
#   · rows already filled are treated as "consumed in a previous batch" and are
#     skipped when reading; the next batch starts at the first unfilled row.
#
# Safety model:
#   1. every precondition is checked before a single cell is written;
#   2. the rows of file C that this batch will consume are read into memory
#      before they are filled — no backup file is written to disk;
#   3. file C is saved first, the output second. If the output cannot be
#      saved, the just-applied fill colors are cleared and file C is saved
#      again, so "codes consumed" and "codes written" never drift apart.
#
# No on-disk backup is kept (user decision, T118): a run that succeeds leaves
# nothing behind, and a run that fails rolls back in place.
#
# Exit code 0 = success, 1 = failure (JSON on stdout, last line).
#
# Keep message quoting ASCII or 「」. PowerShell treats the curly pair “...”
# as double-quote delimiters, so putting them inside a double-quoted string
# ends the string and the parser reports "unexpected token" on the message.

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
$OutputEncoding = [Console]::OutputEncoding

$XL_UP = -4162
$XL_NONE = -4142
$MAX_SHEET_ROWS = 1048576

# 三色主题（红 → 黄 → 蓝，循环）。用 RGB 长整型：R + G*256 + B*65536。
# Excel 的 Interior.Color 就是这个编码，红=255、黄=65535、蓝=16711680。
$script:ThemeColors = @(255, 65535, 16711680)
$script:ThemeColorNames = @('红色', '黄色', '蓝色')

function Normalize-Text([object]$Value) {
    if ($null -eq $Value) { return '' }
    $text = [string]$Value
    $text = $text.Replace([char]0xA0, ' ')
    $text = $text -replace '\s+', ' '
    return $text.Trim().ToLowerInvariant()
}

function New-ExcelApplication {
    $lastError = $null
    for ($attempt = 1; $attempt -le 3; $attempt++) {
        try { return New-Object -ComObject Excel.Application }
        catch {
            $lastError = $_
            if ($attempt -lt 3) { Start-Sleep -Milliseconds 500 }
        }
    }
    throw $lastError
}

function Get-ColumnLetter([int]$Number) {
    $result = ''
    while ($Number -gt 0) {
        $Number--
        $result = [char](65 + ($Number % 26)) + $result
        $Number = [math]::Floor($Number / 26)
    }
    return $result
}

function Release-Com($Object) {
    if ($null -ne $Object) {
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Object) } catch {}
    }
}

function Stop-ExcelApplication($Excel) {
    # 结束自动化 Excel（T162/C46）：Quit 之前必须放掉脚本作用域里所有 Excel COM
    # 引用（Workbook / Worksheet / Range / Cells）。只释放 workbook 不够——已 Close
    # 的 worksheet 引用也会在 Quit 之后被 GC 释放，把 EXCEL.EXE 搞崩
    # （combase 0xc0000005 / ntdll 0xc0000409 / VBE7.DLL_unloaded），Office 随之
    # 自动拉起一个停在开始屏幕的可见 EXCEL.EXE。清空引用 → GC → Quit → 释放
    # Application → GC，才退出干净、无崩溃。
    if ($null -eq $Excel) { return }
    # 1) 清空调用者（脚本）作用域里所有 COM 引用
    foreach ($var in @(Get-Variable -Scope 1)) {
        try {
            $value = $var.Value
            if ($null -eq $value) { continue }
            if ([System.Runtime.InteropServices.Marshal]::IsComObject($value)) {
                $var.Value = $null
                continue
            }
            if (($value -is [System.Array]) -and $value.Length -gt 0 -and $value.Length -le 4096) {
                for ($index = 0; $index -lt $value.Length; $index++) {
                    $element = $value[$index]
                    if ($null -ne $element -and [System.Runtime.InteropServices.Marshal]::IsComObject($element)) {
                        $value[$index] = $null
                    }
                }
            }
        } catch {}
    }
    $value = $null
    $element = $null
    # 2) 关闭尚未关闭的工作簿（不保存）
    try { $Excel.DisplayAlerts = $false } catch {}
    try {
        for ($i = [int]$Excel.Workbooks.Count; $i -ge 1; $i--) {
            $book = $null
            try {
                $book = $Excel.Workbooks.Item($i)
                $book.Close($false)
            } catch {}
            finally { if ($book) { Release-Com $book } }
        }
    } catch {}
    $book = $null
    # 3) Excel 还活着时把 RCW（含链式临时对象）GC 释放
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    # 4) 最后 Quit + 释放 Application
    try { $Excel.Quit() } catch {}
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Excel) } catch {}
    $Excel = $null
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

# Read a rectangle in one COM round trip. Header scans used to cost one round
# trip per cell; a single Value2 read keeps the precondition phase fast even
# when the template carries formatting far to the right.
function Read-Block($Worksheet, [int]$Top, [int]$Left, [int]$Bottom, [int]$Right) {
    if ($Bottom -lt $Top -or $Right -lt $Left) { return $null }
    $address = '{0}{1}:{2}{3}' -f (Get-ColumnLetter $Left), $Top, (Get-ColumnLetter $Right), $Bottom
    $range = $null
    try { $range = $Worksheet.Range($address); $value = $range.Value2 }
    finally { Release-Com $range }
    if ($null -eq $value) { return $null }
    if ($value -is [System.Array]) { return ,$value }
    return $value
}

function Get-BlockCell($Block, [int]$RowOffset, [int]$ColumnOffset) {
    if ($null -eq $Block) { return $null }
    if ($Block -is [System.Array]) { return $Block.GetValue($RowOffset + 1, $ColumnOffset + 1) }
    if ($RowOffset -eq 0 -and $ColumnOffset -eq 0) { return $Block }
    return $null
}

# Return the header occurrences of one label in the top rows of a sheet.
function Find-HeaderHits($Worksheet, [string]$NormalizedHeader, [int]$MaxRow = 12) {
    $hits = New-Object System.Collections.Generic.List[object]
    $used = $null
    try {
        $used = $Worksheet.UsedRange
        if ($null -eq $used) { return ,$hits }
        $lastRow = [math]::Min($MaxRow, $used.Row + $used.Rows.Count - 1)
        $lastColumn = [math]::Min(300, $used.Column + $used.Columns.Count - 1)
        if ($lastColumn -lt 1) { return ,$hits }
        $block = Read-Block $Worksheet 1 1 $lastRow $lastColumn
        if ($null -eq $block) { return ,$hits }
        for ($row = 1; $row -le $lastRow; $row++) {
            for ($column = 1; $column -le $lastColumn; $column++) {
                if ((Normalize-Text (Get-BlockCell $block ($row - 1) ($column - 1))) -eq $NormalizedHeader) {
                    $hits.Add([pscustomobject]@{
                        Row = $row
                        Column = $column
                        Address = (Get-ColumnLetter $column) + $row
                    })
                }
            }
        }
    } finally { Release-Com $used }
    return ,$hits
}

# EAN codes may be stored as text or as numbers depending on how the file was
# exported. Both must yield the same 13-character string.
function Convert-EanText([object]$Value) {
    if ($null -eq $Value) { return '' }
    if ($Value -is [string]) { return $Value.Trim() }
    if ($Value -is [bool]) { return ([string]$Value).Trim() }
    try {
        $number = [double]$Value
        if ($number -eq [math]::Floor($number) -and [math]::Abs($number) -lt 1e15) {
            return ([long]$number).ToString([System.Globalization.CultureInfo]::InvariantCulture)
        }
    } catch {}
    return ([string]$Value).Trim()
}

function Test-FileWritable([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return $false }
    try {
        $probe = [IO.File]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
        $probe.Dispose()
        return $true
    } catch { return $false }
}

$stage = '检查参数'
$result = [ordered]@{
    success = $false
    output = $OutputPath
    eanPath = $EanPath
    targetSheet = ''
    targetColumn = ''
    headerRow = 0
    startRow = $StartRow
    rowCount = $RowCount
    eanAvailable = 0
    eanUsed = 0
    eanRemaining = 0
    fillColor = ''
    rollback = 'none'
    warnings = @()
    detail = ''
    errorCode = ''
    stage = $stage
    message = ''
    errorLine = 0
    errorType = ''
}

$excel = $null
$outputWb = $null
$eanWb = $null
$outputSaved = $false
$eanCommitted = $false
# 本批要填充颜色的行号（文件 C 里的实际行号），在写色前记下，输出保存失败时
# 据此清除颜色、就地回滚——不需要磁盘备份。
$filledRows = @()
$fillColor = 0
$fillColorName = ''

try {
    if ($StartRow -lt 2) { throw "写入起始行无效：$StartRow。应以第①步的 writeStartRow 为准。" }
    if ($RowCount -lt 0) { throw "写入行数无效：$RowCount。" }
    if ($RowCount -gt 0 -and ($StartRow + $RowCount - 1) -gt $MAX_SHEET_ROWS) {
        throw "写入区间超出工作表上限：第 $StartRow 行起 $RowCount 行。"
    }
    if ($EanLength -lt 1) { throw 'EAN 长度参数无效。' }

    if (-not (Test-Path -LiteralPath $OutputPath -PathType Leaf)) {
        throw "输出文件不存在：$OutputPath。请先完成前三个过程。"
    }
    if (-not (Test-Path -LiteralPath $EanPath -PathType Leaf)) {
        throw "EAN 编码文件不存在：$EanPath。请重新选择文件 C。"
    }
    $resolvedOutput = [System.IO.Path]::GetFullPath($OutputPath)
    $resolvedEan = [System.IO.Path]::GetFullPath($EanPath)
    if ($resolvedOutput -eq $resolvedEan) { throw '文件 C 不能与输出文件是同一个文件。' }
    $result.output = $resolvedOutput
    $result.eanPath = $resolvedEan

    if (-not (Test-FileWritable $resolvedOutput)) {
        throw "输出文件被占用或不可写：$resolvedOutput。请关闭该文件后重试。"
    }
    if (-not (Test-FileWritable $resolvedEan)) {
        throw "EAN 编码文件被占用或不可写：$resolvedEan。请先在 Excel 中关闭该文件。"
    }

    $stage = '启动 Excel'
    $excel = New-ExcelApplication
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.ScreenUpdating = $false
    $excel.EnableEvents = $false

    $stage = '读取输出文件'
    $outputWb = $excel.Workbooks.Open($resolvedOutput, 0, $false)

    $stage = '定位 Product ID 列'
    $targetWs = $null
    $named = $null
    try { $named = $outputWb.Worksheets.Item($TargetSheet) } catch { $named = $null }
    if ($null -ne $named) {
        if ($named.Visible -ne -1) {
            Release-Com $named
            throw "目标工作表「$TargetSheet」不是可见工作表，为保护模板已停止写入。"
        }
        $targetWs = $named
    }
    if ($null -eq $targetWs) {
        $candidates = New-Object System.Collections.Generic.List[object]
        foreach ($worksheet in $outputWb.Worksheets) {
            if ($worksheet.Visible -ne -1) { continue }
            $hits = Find-HeaderHits $worksheet (Normalize-Text $TargetHeader)
            if ($hits.Count -gt 0) { $candidates.Add($worksheet) } else { Release-Com $worksheet }
        }
        if ($candidates.Count -eq 0) { throw "未找到目标工作表「$TargetSheet」，也未找到包含表头「$TargetHeader」的工作表。" }
        if ($candidates.Count -gt 1) {
            $names = ($candidates | ForEach-Object { $_.Name }) -join ', '
            foreach ($worksheet in $candidates) { Release-Com $worksheet }
            throw "多个工作表同时包含表头「$TargetHeader」，无法安全选择：$names"
        }
        $targetWs = $candidates[0]
    }
    $result.targetSheet = $targetWs.Name

    $headerHits = Find-HeaderHits $targetWs (Normalize-Text $TargetHeader)
    if ($headerHits.Count -eq 0) { throw "目标工作表「$($targetWs.Name)」中未找到表头「$TargetHeader」。" }
    if ($headerHits.Count -gt 1) {
        $addresses = ($headerHits | ForEach-Object { $_.Address }) -join ', '
        throw "目标工作表「$($targetWs.Name)」中有多个「$TargetHeader」表头：$addresses，无法安全写入。"
    }
    $headerRow = [int]$headerHits[0].Row
    $productColumn = [int]$headerHits[0].Column
    $productLetter = Get-ColumnLetter $productColumn
    $result.headerRow = $headerRow
    $result.targetColumn = $productLetter
    if ($StartRow -le $headerRow) {
        throw "写入起始行 $StartRow 未越过表头行 $headerRow，已停止写入。"
    }

    # Header names win over column letters: the requirement documents' letters
    # are known to disagree with the real template.
    $skuColumn = 0
    $lastColumn = 1
    $targetUsed = $null
    try {
        $targetUsed = $targetWs.UsedRange
        if ($null -ne $targetUsed) {
            $lastColumn = [math]::Min(300, $targetUsed.Column + $targetUsed.Columns.Count - 1)
        }
    } finally { Release-Com $targetUsed }
    if ($lastColumn -lt 1) { $lastColumn = 1 }
    $headerBlock = Read-Block $targetWs $headerRow 1 $headerRow $lastColumn
    for ($column = 1; $column -le $lastColumn; $column++) {
        if ((Normalize-Text (Get-BlockCell $headerBlock 0 ($column - 1))) -eq (Normalize-Text $SkuHeader)) {
            if ($skuColumn -eq 0) { $skuColumn = $column } else { $result.warnings += "表头行有多个「$SkuHeader」，已用最左侧一列校验行归属。" }
        }
    }

    if ($RowCount -gt 0) {
        $stage = '校验目标区域'
        $endRow = $StartRow + $RowCount - 1
        $productBlock = Read-Block $targetWs $StartRow $productColumn $endRow $productColumn
        for ($index = 0; $index -lt $RowCount; $index++) {
            $existing = [string](Get-BlockCell $productBlock $index 0)
            if ($existing.Trim()) {
                $rowNumber = $StartRow + $index
                throw "输出第 $rowNumber 行的 $TargetHeader 已有值 [$existing]，为避免重复分配已停止。"
            }
        }
        if ($skuColumn -gt 0) {
            $skuBlock = Read-Block $targetWs $StartRow $skuColumn $endRow $skuColumn
            for ($index = 0; $index -lt $RowCount; $index++) {
                $sku = [string](Get-BlockCell $skuBlock $index 0)
                if (-not $sku.Trim()) {
                    $rowNumber = $StartRow + $index
                    throw "输出第 $rowNumber 行的 $SkuHeader 为空，无法确认该行属于本批新增数据，已停止。"
                }
            }
        }
    }

    $stage = '读取文件 C'
    $eanWb = $excel.Workbooks.Open($resolvedEan, 0, $false)
    $eanCandidates = New-Object System.Collections.Generic.List[object]
    foreach ($worksheet in $eanWb.Worksheets) {
        if ($worksheet.Visible -ne -1) { continue }
        $hits = Find-HeaderHits $worksheet (Normalize-Text $SourceHeader) 8
        if ($hits.Count -gt 0) {
            $eanCandidates.Add([pscustomobject]@{
                Sheet = $worksheet
                Row = [int]$hits[0].Row
                Column = [int]$hits[0].Column
                Address = $hits[0].Address
            })
        } else { Release-Com $worksheet }
    }
    if ($eanCandidates.Count -eq 0) {
        $names = @()
        foreach ($worksheet in $eanWb.Worksheets) { $names += $worksheet.Name; Release-Com $worksheet }
        throw "文件 C 中未找到表头「$SourceHeader」。现有工作表：$($names -join ', ')"
    }
    if ($eanCandidates.Count -gt 1) {
        $names = ($eanCandidates | ForEach-Object { "$($_.Sheet.Name)!$($_.Address)" }) -join ', '
        throw "文件 C 中有多个「$SourceHeader」表头，无法安全选择：$names"
    }
    $eanWs = $eanCandidates[0].Sheet
    $eanHeaderRow = [int]$eanCandidates[0].Row
    $eanColumn = [int]$eanCandidates[0].Column

    $lastEanRow = 0
    $lastCell = $null
    try {
        $lastCell = $eanWs.Cells.Item($MAX_SHEET_ROWS, $eanColumn).End($XL_UP)
        if ($null -ne $lastCell) { $lastEanRow = [int]$lastCell.Row }
    } finally { Release-Com $lastCell }
    if ($lastEanRow -lt ($eanHeaderRow + 1)) { $lastEanRow = $eanHeaderRow }

    $eanValues = New-Object System.Collections.Generic.List[string]
    $eanRows = New-Object System.Collections.Generic.List[int]
    # Keep the generic type name quoted: an unquoted Dictionary[string, int]
    # is parsed as two positional arguments (the comma), and New-Object then
    # fails with a confusing "parameter 'ComObject'" binding error.
    $seen = New-Object 'System.Collections.Generic.Dictionary[string,int]'
    # 推断「下一批」颜色：扫描文件 C 里所有已填色的行，取行号最大的那一条颜色，
    # 下一批 = 它在三色循环里的下一个；全新文件（无已填色行）从红色开始。
    $lastFilledColor = 0
    if ($lastEanRow -gt $eanHeaderRow) {
        $eanBlock = Read-Block $eanWs ($eanHeaderRow + 1) $eanColumn $lastEanRow $eanColumn
        for ($offset = 0; $offset -lt ($lastEanRow - $eanHeaderRow); $offset++) {
            $rowNumber = $eanHeaderRow + 1 + $offset
            # 已填色的行 = 历史批次已消费，跳过（不再重复分配、不校验其内容）。
            # 用 ColorIndex 判断：未填充 = -4142 (xlNone)；Color 对白底返回 16777215，
            # 不能用来判空。
            $cell = $null
            $rowColorIndex = $XL_NONE
            $rowColor = 0
            try {
                $cell = $eanWs.Cells.Item($rowNumber, $eanColumn)
                $rowColorIndex = [long]$cell.Interior.ColorIndex
                if ($rowColorIndex -ne $XL_NONE) { $rowColor = [long]$cell.Interior.Color }
            } finally { Release-Com $cell }
            if ($rowColorIndex -ne $XL_NONE) {
                $lastFilledColor = $rowColor
                continue
            }
            $text = Convert-EanText (Get-BlockCell $eanBlock $offset 0)
            if (-not $text) {
                throw "文件 C 第 $rowNumber 行的 EAN 为空。请补齐空行或删除该行后重试。"
            }
            if ($text -notmatch ('^\d{' + $EanLength + '}$')) {
                $shown = if ($text.Length -gt 40) { $text.Substring(0, 40) + '…' } else { $text }
                throw "文件 C 第 $rowNumber 行的 EAN [$shown] 不是 $EanLength 位纯数字。"
            }
            if ($seen.ContainsKey($text)) {
                throw "文件 C 第 $rowNumber 行的 EAN [$text] 与第 $($seen[$text]) 行重复。"
            }
            $seen[$text] = $rowNumber
            $eanValues.Add($text)
            $eanRows.Add($rowNumber)
        }
    }
    # 下一批颜色 = 最后一批已填色的「下一色」；全新从红色开始。
    $colorIndex = 0
    for ($i = 0; $i -lt $script:ThemeColors.Count; $i++) {
        if ($lastFilledColor -eq $script:ThemeColors[$i]) {
            $colorIndex = ($i + 1) % $script:ThemeColors.Count
            break
        }
    }
    $fillColor = $script:ThemeColors[$colorIndex]
    $fillColorName = $script:ThemeColorNames[$colorIndex]
    $available = $eanValues.Count
    $result.eanAvailable = $available
    $result.eanRemaining = $available
    if ($eanValues.Count -gt 0) {
        $shortest = ($eanValues | Measure-Object -Property Length -Minimum).Minimum
        if ($shortest -lt 14) {
            $result.warnings += "文件 C 的 EAN 为 $shortest 位；模板对 $TargetHeader 的说明为 Alphanumeric, 14 characters。已按原样写入，如需补前导零请先确认业务规则。"
        }
    }

    if ($available -lt $RowCount) {
        $result.errorCode = 'EAN_INSUFFICIENT'
        $result.detail = "文件 C 剩余未使用 $available 条，本次需要 $RowCount 条；已停止，未写入任何单元格。"
        throw '匹配商品上架模板EAN不足，请更新EAN编码文件。'
    }
    if ($RowCount -eq 0) {
        # Nothing to allocate. Do not touch file C: an empty batch must not
        # consume codes.
        $result.success = $true
        $result.message = '本批没有新增数据行，未分配 EAN，文件 C 未改动。'
        $result.stage = '完成'
    } else {

        # 本批要填充颜色的行 = eanValues 的前 N 条对应的文件 C 行号。
        # 记录这些行号，输出保存失败时据此清除颜色、就地回滚。
        $stage = '记录待填充行'
        for ($index = 0; $index -lt $RowCount; $index++) {
            $filledRows += $eanRows[$index]
        }

        $stage = '写入 Product ID'
        $endRow = $StartRow + $RowCount - 1
        # 与映射器的 Assert-WriteRegion 同一原则：目标区间含公式或合并单元格时不写。
        # 上面的「已有值」检查只认非空文本，公式求值为空会漏过，随后就被本步覆盖，
        # 模板结构会静默丢失。
        $guardRange = $null
        try {
            $guardRange = $targetWs.Range("${productLetter}${StartRow}:${productLetter}${endRow}")
            if ($guardRange.HasFormula -ne $false -or $guardRange.MergeCells -ne $false) {
                throw "输出区域 ${productLetter}${StartRow}:${productLetter}${endRow} 含公式或合并单元格，为保护模板已停止写入。"
            }
        } finally { Release-Com $guardRange }
        $writeRange = $null
        try {
            if ($RowCount -eq 1) {
                $writeRange = $targetWs.Range("${productLetter}${StartRow}")
                $writeRange.Value2 = [string]$eanValues[0]
            } else {
                $values = New-Object 'object[,]' $RowCount, 1
                for ($index = 0; $index -lt $RowCount; $index++) {
                    $values[($index), 0] = [string]$eanValues[$index]
                }
                $writeRange = $targetWs.Range("${productLetter}${StartRow}:${productLetter}${endRow}")
                $writeRange.Value2 = $values
            }
        } finally { Release-Com $writeRange }

        # 先填文件 C 的颜色再保存：它是可以被撤销的一侧（颜色可清除，行不会丢）。
        # 若之后输出保存失败，把这些行的颜色清掉再存一次，做到「已分配」与「已写
        # 入」不漂移。
        $stage = '填充文件 C 颜色'
        # 逐格填色：每格单独取 Cells.Item 并立刻释放，没有整块 Range 需要释放。
        foreach ($row in $filledRows) {
            $cell = $null
            try {
                $cell = $eanWs.Cells.Item($row, $eanColumn)
                $cell.Interior.Color = $fillColor
            } finally { Release-Com $cell }
        }
        $eanWb.Save()
        $eanCommitted = $true

        $stage = '保存输出文件'
        $outputWb.Save()
        $outputSaved = $true

        $result.eanUsed = $RowCount
        $result.eanRemaining = $available - $RowCount
        $result.fillColor = $fillColorName
        $result.success = $true
        $result.stage = '完成'
        $result.message = "已写入 $RowCount 条 EAN（$fillColorName 填充），文件 C 剩余未使用 $($available - $RowCount) 条。"
        if ($result.warnings.Count -gt 0) {
            $result.message += " 警告 $($result.warnings.Count) 条，见处理记录。"
        }
    }
}
catch {
    $result.message = $_.Exception.Message
    $result.stage = $stage
    $result.errorLine = $_.InvocationInfo.ScriptLineNumber
    $result.errorType = $_.Exception.GetType().FullName
    if ($result.message -match '80010108|RPC_E_DISCONNECTED') {
        $result.message = 'Excel 连接已断开。请重新运行上架全流程；如果再次失败，请提供本次使用的输出与 EAN 文件路径。原始错误：' + $result.message
    }
    if ($eanCommitted -and -not $outputSaved -and $filledRows.Count -gt 0 -and $null -ne $eanWb) {
        # 就地回滚：文件 C 已按填充后的内容存过盘，把刚才填充的颜色清掉再存一次。
        # 不重新打开工作簿 —— 换新实例反而读不到已保存版本之外的状态。
        try {
            $stage = '恢复文件 C'
            foreach ($row in $filledRows) {
                $cell = $null
                try {
                    $cell = $eanWs.Cells.Item($row, $eanColumn)
                    $cell.Interior.ColorIndex = $XL_NONE
                } finally { Release-Com $cell }
            }
            $eanWb.Save()
            $result.rollback = 'restored'
            $result.eanUsed = 0
            $result.eanRemaining = $result.eanAvailable
            $result.message += " 输出未保存，已清除本批 $RowCount 条 EAN 的填充色。"
        } catch {
            $result.rollback = 'failed'
            $result.message += " 文件 C 已填充但输出未保存，自动清除颜色也失败：$($_.Exception.Message)。请手工清除文件 C 第 $($filledRows -join ', ') 行的 $fillColorName 填充。"
        }
    } elseif ($eanCommitted -and $outputSaved) {
        $result.rollback = 'not-needed'
    }
}
finally {
    if ($excel) {
        try { $excel.EnableEvents = $true } catch {}
        try { $excel.ScreenUpdating = $true } catch {}
        # T162/C46：清空脚本作用域全部 Excel COM 引用后再 Quit，否则已 Close 的
        # worksheet/range 引用会在退出过程中被 GC 释放，令 EXCEL.EXE 崩溃。
        try { Stop-ExcelApplication $excel } catch {}
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

$result | ConvertTo-Json -Depth 8 -Compress
if (-not $result.success) { exit 1 }
