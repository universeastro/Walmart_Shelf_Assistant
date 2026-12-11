param(
    [Parameter(Mandatory = $true)]
    [string]$SourcePath,
    [Parameter(Mandatory = $true)]
    [string]$TargetPath,
    [Parameter(Mandatory = $true)]
    [string]$OutputPath,
    [ValidateSet('Mainline', 'Req02', 'Req03', 'Req04', 'Req05')]
    [string]$Profile = 'Mainline',
    [ValidateSet('Append', 'Replace')]
    [string]$WriteMode = 'Append',
    [ValidateSet('Visible', 'All')]
    [string]$RowMode = 'Visible',
    [ValidateSet('Replace', 'AppendExisting')]
    [string]$OutputMode = 'Replace',
    [int]$WriteStartRow = 0,
    [string]$MainlineConstantsBase64 = '',
    [string]$Req04UnitConstantsBase64 = '',
    [string]$ShippingTemplateId = '',
    [string]$FulfillmentCenterId = '',
    [string]$ActionType = ''
)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
$OutputEncoding = [Console]::OutputEncoding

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

function Get-ColumnNumber([string]$Letter) {
    $number = 0
    foreach ($char in $Letter.ToUpperInvariant().ToCharArray()) {
        $number = $number * 26 + ([int][char]$char - 64)
    }
    return $number
}

function Get-CellText($Worksheet, [int]$Row, [int]$Column) {
    $cell = $Worksheet.Cells.Item($Row, $Column)
    try {
        if ($cell.MergeCells) {
            return [string]$cell.MergeArea.Cells.Item(1, 1).Text
        }
        return [string]$cell.Text
    } finally {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($cell)
    }
}

# 表头定位的批量读取缓存。
#
# 表头扫描原来每格一次 `Cells.Item().Text`：主线要扫「12 行 × 140 列 × 每张可见表」，
# 约 1700 次跨进程往返，实测固定花掉 5.5 秒，且与数据行数无关（1000 行与 5000 行
# 几乎一样慢）。这里把表头区整块读一次 `Value2`，之后按行列从内存取值。
#
# 合并单元格是唯一不能直接用 `Value2` 的形态：组标题被合并时只有左上格有值，而
# `Path` 拼接（如 `Additional Image URL > Additional Image URL 1 (+)`）要求组名在
# 组内每一列都出现，原实现靠逐格 `MergeArea` 拿到这个效果。所以「有合并的行」
# 仍逐格读，只是把读到的文本按「行|列」记住：同一格会被工作簿评分、找叶表头、
# 拼 Path 反复问三到四次，第二次起不再往返。
#
# （试过用 `Range.Value(11)` 的 SpreadsheetML 一次还原合并跨度：读取 57ms、解析 6ms，
#  看起来更省，但整次任务反而更慢（实测 1000 行 6184ms vs 本实现 5147ms），故弃用。）
#
# 键取「工作簿名 + 工作表名」：同一 Excel 实例内不允许两个同名文档，所以这个组合
# 在本进程内唯一，不会把 A 文件的表头块串到 B 文件上。
$script:headerBlocks = @{}
# 每个单元格都去算一次键要两次 COM 属性取值，扫 1700 格就白扔 1.5 秒。
# 扫描循环传下来的是同一个 Worksheet 引用，先用引用相等做一级命中，
# 未命中才去算「工作簿名 + 工作表名」这个跨文件安全的键。
$script:headerLastSheet = $null
$script:headerLastEntry = $null

# 只查表头块覆盖的列，不查整行：整行是一百万格，Excel 要为它做一次全行合并判定，
# 每行几十毫秒，扫 25 行就白扔一秒多。
function Test-HeaderRowMerged($Entry, $Worksheet, [int]$Row) {
    if ($Entry.MergedRows.ContainsKey($Row)) { return $Entry.MergedRows[$Row] }
    $rowRange = $null
    $merged = $true
    try {
        $firstLetter = Get-ColumnLetter $Entry.StartColumn
        $lastLetter = Get-ColumnLetter ($Entry.StartColumn + $Entry.Columns - 1)
        $rowRange = $Worksheet.Range("${firstLetter}${Row}:${lastLetter}${Row}")
        $merged = ($rowRange.MergeCells -ne $false)
    } catch {
        $merged = $true
    } finally {
        if ($null -ne $rowRange) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($rowRange) }
    }
    $Entry.MergedRows[$Row] = $merged
    return $merged
}

function Get-HeaderBlock($Worksheet) {
    if ($null -ne $script:headerLastEntry -and
        [object]::ReferenceEquals($script:headerLastSheet, $Worksheet)) {
        return $script:headerLastEntry
    }
    $parent = $null
    $key = ''
    try {
        $parent = $Worksheet.Parent
        $key = [string]$parent.Name + '|' + [string]$Worksheet.Name
    } finally {
        if ($null -ne $parent) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($parent) }
    }
    if ($script:headerBlocks.ContainsKey($key)) {
        $script:headerLastSheet = $Worksheet
        $script:headerLastEntry = $script:headerBlocks[$key]
        return $script:headerLastEntry
    }

    $entry = [pscustomobject]@{
        Block = $null; Rows = 0; Columns = 0
        StartRow = 1; StartColumn = 1
        MergedText = @{}; MergedRows = @{}
        AllUnmerged = $false; Failed = $false
    }
    $used = $null
    $corner = $null
    $range = $null
    try {
        $used = $Worksheet.UsedRange
        $startRow = [math]::Max(1, [int]$used.Row)
        $startColumn = [math]::Max(1, [int]$used.Column)
        $lastRow = [math]::Min([int]($used.Row + $used.Rows.Count - 1), $startRow + 24)
        $lastColumn = [math]::Min([int]($used.Column + $used.Columns.Count - 1), $startColumn + 199)
        if ($lastRow -ge $startRow -and $lastColumn -ge $startColumn) {
            $corner = $Worksheet.Cells.Item($startRow, $startColumn)
            $range = $corner.Resize(($lastRow - $startRow + 1), ($lastColumn - $startColumn + 1))
            $entry.Block = $range.Value2
            $entry.StartRow = $startRow
            $entry.StartColumn = $startColumn
            $entry.Rows = $lastRow - $startRow + 1
            $entry.Columns = $lastColumn - $startColumn + 1
            # 整块先问一次：只要整块没有合并（常见情形），后续每格判断都免了。
            # 逐行问 25 次的话，多工作表的工作簿（物流数据的 A 有十来张表）
            # 光这一项就要好几秒。
            $blockMerged = $true
            try { $blockMerged = ($range.MergeCells -ne $false) } catch { $blockMerged = $true }
            $entry.AllUnmerged = (-not $blockMerged)
        }
    } catch {
        # 整块读失败不改变行为：所有取值退回逐格 .Text。
        $entry.Failed = $true
    } finally {
        if ($null -ne $range) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($range) }
        if ($null -ne $corner) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($corner) }
        if ($null -ne $used) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($used) }
    }
    $script:headerBlocks[$key] = $entry
    $script:headerLastSheet = $Worksheet
    $script:headerLastEntry = $entry
    return $entry
}

function Get-HeaderCellText($Worksheet, [int]$Row, [int]$Column) {
    $entry = Get-HeaderBlock $Worksheet
    if ($entry.Failed -or $null -eq $entry.Block) { return Get-CellText $Worksheet $Row $Column }
    $rowIndex = $Row - $entry.StartRow + 1
    $columnIndex = $Column - $entry.StartColumn + 1
    if ($rowIndex -lt 1 -or $columnIndex -lt 1 -or
        $rowIndex -gt $entry.Rows -or $columnIndex -gt $entry.Columns) {
        return Get-CellText $Worksheet $Row $Column
    }
    $mergedKey = '' + $Row + '|' + $Column
    if ($entry.MergedText.ContainsKey($mergedKey)) {
        return [string]$entry.MergedText[$mergedKey]
    }
    # 合并行只能逐格取（合并区的显示文本要靠 MergeArea）。同一格会被评分、
    # 找叶表头、拼 Path 反复问三到四次，取到就记住，避免重复往返。
    if (-not $entry.AllUnmerged -and (Test-HeaderRowMerged $entry $Worksheet $Row)) {
        $text = Get-CellText $Worksheet $Row $Column
        $entry.MergedText[$mergedKey] = $text
        return $text
    }
    $value = if ($entry.Block -is [System.Array]) {
        $entry.Block.GetValue($rowIndex, $columnIndex)
    } else {
        $entry.Block
    }
    if ($null -eq $value) { return '' }
    return [string]$value
}

# Read one mapped source column with a single COM round trip.  Excel returns a
# scalar for a one-cell range and a 1-based object[,] for larger ranges; the
# accessor below handles both forms.
function Get-ColumnBlock($Worksheet, [int]$Column, [int]$StartRow, [int]$RowCount) {
    if ($RowCount -le 0) { return $null }
    $letter = Get-ColumnLetter $Column
    $endRow = $StartRow + $RowCount - 1
    $range = $Worksheet.Range("${letter}${StartRow}:${letter}${endRow}")
    try { $block = $range.Value2 }
    finally { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($range) }
    return ,$block
}

function Get-BlockValue($Block, [int]$Index) {
    if ($null -eq $Block -or $Index -lt 0) { return $null }
    if ($Block -is [System.Array]) {
        $row = $Index + 1
        return $Block.GetValue($row, 1)
    }
    if ($Index -eq 0) { return $Block }
    return $null
}

# Return the source rows that are visible in the mapped-column span.  Highly
# fragmented selections make walking Areas more expensive than the original
# per-row check, so callers fall back when the area count is large or the query
# is unavailable.
function Get-VisibleRowLookup($Worksheet, [int[]]$Columns, [int]$StartRow, [int]$RowCount) {
    if ($RowCount -le 0) { return $null }
    $endRow = $StartRow + $RowCount - 1
    $addresses = @()
    foreach ($number in ($Columns | Sort-Object -Unique)) {
        $letter = Get-ColumnLetter $number
        $addresses += "${letter}${StartRow}:${letter}${endRow}"
    }
    if ($addresses.Count -eq 0) { return $null }
    $range = $null
    $visible = $null
    try {
        $range = $Worksheet.Range(($addresses -join ','))
        $visible = $range.SpecialCells(12) # xlCellTypeVisible
        if ($visible.Areas.Count -gt 200) { return $null }
        $lookup = New-Object 'System.Collections.Generic.HashSet[int]'
        foreach ($area in $visible.Areas) {
            try {
                $areaRows = $area.Rows.Count
                $areaFirst = $area.Row
                $lastAreaRow = $areaFirst + $areaRows - 1
                for ($row = $areaFirst; $row -le $lastAreaRow; $row++) { [void]$lookup.Add($row) }
            } finally {
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($area)
            }
        }
        return ,$lookup
    } catch {
        return $null
    } finally {
        if ($visible) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($visible) }
        if ($range) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($range) }
    }
}

function Find-SourceColumn($Worksheet, [string[]]$HeaderNames, [string]$FallbackLetter, [bool]$FallbackOnAmbiguous = $false) {
    $used = $Worksheet.UsedRange
    try {
        $headerRow = $used.Row
        $maxColumn = $used.Column + $used.Columns.Count - 1
        $wanted = @($HeaderNames | ForEach-Object { Normalize-Text $_ } | Where-Object { $_ })
        $matches = New-Object System.Collections.Generic.List[int]
        for ($column = $used.Column; $column -le $maxColumn; $column++) {
            $text = Normalize-Text (Get-HeaderCellText $Worksheet $headerRow $column)
            if ($text -and $wanted -contains $text) {
                $matches.Add($column)
            }
        }
        if ($matches.Count -eq 1) {
            $column = $matches[0]
            return [pscustomobject]@{ Column = $column; Header = Get-ColumnLetter $column; Method = 'header' }
        }
        if ($matches.Count -gt 1) {
            # 同一表头出现多列时绝不任选一列：源列选错等于把整列别的数据抄进模板，
            # 与目标列歧义同样属于批量事故。调用方显式声明「按固定列回退」时
            # （获取/上传价格数据的源表布局已知）才退回列字母。
            if ($FallbackOnAmbiguous -and $FallbackLetter) {
                $number = Get-ColumnNumber $FallbackLetter
                return [pscustomobject]@{ Column = $number; Header = $FallbackLetter.ToUpperInvariant(); Method = 'fallback-column' }
            }
            $locations = ($matches | ForEach-Object { Get-ColumnLetter $_ }) -join ', '
            throw "文件 A 的字段表头 [$($HeaderNames -join ', ')] 存在多个候选列，无法安全选择：$locations"
        }
        if ($FallbackLetter) {
            $number = Get-ColumnNumber $FallbackLetter
            return [pscustomobject]@{ Column = $number; Header = $FallbackLetter.ToUpperInvariant(); Method = 'fallback-column' }
        }
        return $null
    } finally {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($used)
    }
}

function Find-Req05SourceColumn($Worksheet) {
    $used = $Worksheet.UsedRange
    try {
        $headerRow = $used.Row
        $maxColumn = $used.Column + $used.Columns.Count - 1
        $wanted = @('自定义sku', '自定义')
        $matches = New-Object System.Collections.Generic.List[int]
        for ($column = $used.Column; $column -le $maxColumn; $column++) {
            if ($wanted -contains (Normalize-Text (Get-HeaderCellText $Worksheet $headerRow $column))) {
                $matches.Add($column)
            }
        }
        if ($matches.Count -gt 1) {
            $locations = ($matches | ForEach-Object { Get-ColumnLetter $_ }) -join ', '
            throw "文件 A 的自定义SKU/自定义表头存在多个候选列，无法安全选择：$locations"
        }
        if ($matches.Count -eq 1) {
            $column = $matches[0]
            return [pscustomobject]@{ Column = $column; Header = Get-ColumnLetter $column; Method = 'header' }
        }
        $fallbackColumn = Get-ColumnNumber 'D'
        $fallbackHeader = Normalize-Text (Get-HeaderCellText $Worksheet $headerRow $fallbackColumn)
        if ($wanted -contains $fallbackHeader) {
            return [pscustomobject]@{ Column = $fallbackColumn; Header = 'D'; Method = 'fallback-column' }
        }
        return $null
    } finally {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($used)
    }
}

function Find-Req05SourceSheet($Workbook) {
    $named = $null
    try { $named = $Workbook.Worksheets.Item('Sheet0') } catch {}
    if ($null -ne $named) { return $named }

    $worksheetNames = New-Object System.Collections.Generic.List[string]
    $candidateNames = New-Object System.Collections.Generic.List[string]
    for ($index = 1; $index -le $Workbook.Worksheets.Count; $index++) {
        $worksheet = $Workbook.Worksheets.Item($index)
        try {
            $name = [string]$worksheet.Name
            $worksheetNames.Add($name)
            if ($null -ne (Find-Req05SourceColumn $worksheet)) {
                $candidateNames.Add($name)
            }
        } finally {
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($worksheet)
        }
    }

    $actual = ($worksheetNames | ForEach-Object { '“' + $_ + '”' }) -join '、'
    if ($candidateNames.Count -eq 0) {
        throw ('物流数据：文件 A 未找到包含“自定义SKU”或“自定义”表头的源工作表。实际工作表：{0}' -f $actual)
    }
    if ($candidateNames.Count -gt 1) {
        $candidates = ($candidateNames | ForEach-Object { '“' + $_ + '”' }) -join '、'
        throw ('物流数据：文件 A 有多个源工作表包含“自定义SKU”或“自定义”表头，无法安全选择：{0}' -f $candidates)
    }
    return $Workbook.Worksheets.Item($candidateNames[0])
}

function Find-TargetSheet($Workbook, [string]$MappingProfile = 'Mainline') {
    if ($MappingProfile -eq 'Req05') {
        try {
            $named = $Workbook.Worksheets.Item('Precise Delivery')
            if ($named.Visible -ne -1) {
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($named)
                throw '目标工作表“Precise Delivery”不是可见工作表，为保护模板已停止写入。'
            }
            return $named
        } catch {
            if ($_.Exception.Message -like '*不是可见工作表*') { throw }
            throw '未找到目标工作表“Precise Delivery”。'
        }
    }
    if ($MappingProfile -eq 'Req04') {
        try {
            $named = $Workbook.Worksheets.Item('Product Content And Site Exp')
            if ($named.Visible -ne -1) {
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($named)
                throw '目标工作表“Product Content And Site Exp”不是可见工作表，为保护模板已停止写入。'
            }
            return $named
        } catch {
            if ($_.Exception.Message -like '*不是可见工作表*') { throw }
            throw '未找到目标工作表“Product Content And Site Exp”。'
        }
    }
    if ($MappingProfile -eq 'Req03') {
        $named = $null
        try { $named = $Workbook.Worksheets.Item('导入 单位转换') } catch {}
        if ($null -ne $named) {
            if ($named.Visible -ne -1) {
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($named)
                throw '目标工作表“导入 单位转换”不是可见工作表，为保护模板已停止写入。'
            }
            return $named
        }

        $required = @(
            'sku(直接从sheet 1导入）', 'sku价(￥)', '重量(g)', '长', '宽', '高'
        )
        $matches = New-Object System.Collections.Generic.List[object]
        foreach ($worksheet in $Workbook.Worksheets) {
            if ($worksheet.Visible -ne -1) {
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($worksheet)
                continue
            }
            $used = $worksheet.UsedRange
            $keep = $false
            try {
                $maxRow = [math]::Min(10, $used.Row + $used.Rows.Count - 1)
                $maxColumn = [math]::Min(255, $used.Column + $used.Columns.Count - 1)
                for ($row = $used.Row; $row -le $maxRow; $row++) {
                    $found = @{}
                    for ($column = $used.Column; $column -le $maxColumn; $column++) {
                        $text = Normalize-Text (Get-HeaderCellText $worksheet $row $column)
                        if ($required -contains $text) { $found[$text] = $true }
                    }
                    if ($found.Count -eq $required.Count) {
                        $matches.Add($worksheet)
                        $keep = $true
                        break
                    }
                }
            } finally {
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($used)
                if (-not $keep) {
                    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($worksheet)
                }
            }
        }
        if ($matches.Count -eq 0) { throw '未找到工作表“导入 单位转换”，也未找到包含六个 Req03 目标字段的工作表。' }
        if ($matches.Count -gt 1) {
            $names = ($matches | ForEach-Object { $_.Name }) -join ', '
            foreach ($worksheet in $matches) {
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($worksheet)
            }
            throw "多个工作表同时包含六个 Req03 目标字段，无法安全选择：$names"
        }
        return $matches[0]
    }

    if ($MappingProfile -eq 'Req02') {
        $matches = New-Object System.Collections.Generic.List[object]
        foreach ($worksheet in $Workbook.Worksheets) {
            if ($worksheet.Visible -ne -1) {
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($worksheet)
                continue
            }
            $used = $worksheet.UsedRange
            $keep = $false
            try {
                $maxRow = [math]::Min(10, $used.Row + $used.Rows.Count - 1)
                $maxColumn = [math]::Min(50, $used.Column + $used.Columns.Count - 1)
                for ($row = $used.Row; $row -le $maxRow; $row++) {
                    $skuFound = $false
                    $platformSkuFound = $false
                    for ($column = $used.Column; $column -le $maxColumn; $column++) {
                        $text = Normalize-Text (Get-HeaderCellText $worksheet $row $column)
                        if ($text -eq 'sku') { $skuFound = $true }
                        if ($text -eq '平台sku') { $platformSkuFound = $true }
                    }
                    if ($skuFound -and $platformSkuFound) {
                        $matches.Add($worksheet)
                        $keep = $true
                        break
                    }
                }
            } finally {
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($used)
                if (-not $keep) {
                    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($worksheet)
                }
            }
        }
        if ($matches.Count -eq 0) { throw '自定义SKU：未找到同时包含 SKU 和平台SKU 的目标工作表。' }
        if ($matches.Count -gt 1) {
            $names = ($matches | ForEach-Object { $_.Name }) -join ', '
            foreach ($worksheet in $matches) {
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($worksheet)
            }
            throw "多个工作表同时包含 SKU 和平台SKU，无法安全选择：$names"
        }
        return $matches[0]
    }

    $best = $null
    $bestScore = -1
    foreach ($worksheet in $Workbook.Worksheets) {
        # Hidden metadata sheets can contain the same labels as the visible
        # entry sheet but are never valid destinations for user data.
        if ($worksheet.Visible -ne -1) {
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($worksheet)
            continue
        }
        $used = $worksheet.UsedRange
        $score = 0
        $scanRows = [math]::Min(12, $used.Row + $used.Rows.Count - 1)
        $scanCols = [math]::Min(140, $used.Column + $used.Columns.Count - 1)
        for ($row = $used.Row; $row -le $scanRows; $row++) {
            for ($column = $used.Column; $column -le $scanCols; $column++) {
                $text = Normalize-Text (Get-HeaderCellText $worksheet $row $column)
                if ($text -eq 'sku') { $score += 3 }
                if ($text -eq 'product name') { $score += 3 }
                if ($text -eq 'site description') { $score += 2 }
                if ($text -eq 'main image url') { $score += 2 }
            }
        }
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($used)
        if ($score -gt $bestScore) {
            # 记住新的候选，释放上一次的候选 RCW；落选的工作表也立即释放。
            if ($null -ne $best) {
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($best)
            }
            $best = $worksheet
            $bestScore = $score
        } else {
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($worksheet)
        }
    }
    if ($null -eq $best -or $bestScore -lt 5) {
        if ($null -ne $best) {
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($best)
        }
        throw '未找到包含 SKU、Product Name 等字段的目标工作表。'
    }
    return $best
}

function Find-TargetColumns($Worksheet, [string]$MappingProfile = 'Mainline') {
    $used = $Worksheet.UsedRange
    $maxRow = $used.Row + $used.Rows.Count - 1
    $maxColumn = $used.Column + $used.Columns.Count - 1

    if ($MappingProfile -eq 'Req05') {
        # Req05 has a deliberately irregular two-level header: SKU is on row 2,
        # the remaining fields are on row 4, and XML names are on row 5. Build
        # paths from the first six rows instead of assuming one leaf-header row.
        $columns = @{}
        $aliases = @{
            'sku' = 'sku'
            'shipping template id' = 'shipping template id'; 'shippingtemplateid' = 'shipping template id'
            'fulfillment center id' = 'fulfillment center id'; 'fulfillmentcenterid' = 'fulfillment center id'
            'action type' = 'action type'; 'actiontype' = 'action type'
        }
        $foundByField = @{}
        for ($column = $used.Column; $column -le $maxColumn; $column++) {
            $parts = New-Object System.Collections.Generic.List[string]
            $matched = $null
            for ($row = $used.Row; $row -le [math]::Min($maxRow, $used.Row + 5); $row++) {
                $text = Normalize-Text (Get-HeaderCellText $Worksheet $row $column)
                if ($text -and ($parts.Count -eq 0 -or $parts[$parts.Count - 1] -ne $text)) {
                    $parts.Add($text)
                }
                if ($aliases.ContainsKey($text)) { $matched = $aliases[$text] }
            }
            if ($matched) {
                $displayLeaf = switch ($matched) {
                    'sku' { 'SKU' }
                    'shipping template id' { 'Shipping Template ID' }
                    'fulfillment center id' { 'Fulfillment Center ID' }
                    'action type' { 'Action Type' }
                }
                $columns[$column] = [pscustomobject]@{
                    Column = $column; Letter = Get-ColumnLetter $column
                    Path = ($parts -join ' > '); Leaf = (Normalize-Text $displayLeaf); Method = 'header'
                }
                if (-not $foundByField.ContainsKey($matched)) { $foundByField[$matched] = 0 }
                $foundByField[$matched]++
            }
        }
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($used)
        foreach ($field in @('sku', 'shipping template id', 'fulfillment center id', 'action type')) {
            if (-not $foundByField.ContainsKey($field)) {
                throw '目标工作表“Precise Delivery”缺少 SKU、Shipping Template ID、Fulfillment Center ID 或 Action Type 表头。'
            }
        }
        return [pscustomobject]@{ Columns = $columns; HeaderRows = @(2, 4, 5); DataStart = 7 }
    }

    if ($MappingProfile -eq 'Req04') {
        $usedStartRow = $used.Row
        $headerRows = New-Object System.Collections.Generic.List[int]
        for ($row = $used.Row; $row -le [math]::Min($maxRow, $used.Row + 3); $row++) {
            $headerRows.Add($row)
        }
        $descriptionRow = $null
        for ($row = $used.Row + 4; $row -le [math]::Min($maxRow, $used.Row + 10); $row++) {
            $keywordHits = 0
            for ($column = $used.Column; $column -le $maxColumn; $column++) {
                $sample = Normalize-Text (Get-HeaderCellText $Worksheet $row $column)
                if ($sample -match 'alphanumeric,|decimal,|closed list -|dateonly,|number,|boolean,') { $keywordHits++ }
            }
            if ($keywordHits -ge 5) {
                $descriptionRow = $row
                break
            }
        }
        $columns = @{}
        for ($column = $used.Column; $column -le $maxColumn; $column++) {
            $parts = New-Object System.Collections.Generic.List[string]
            foreach ($row in $headerRows) {
                $text = Normalize-Text (Get-HeaderCellText $Worksheet $row $column)
                if ($text -and ($parts.Count -eq 0 -or $parts[$parts.Count - 1] -ne $text)) {
                    $parts.Add($text)
                }
            }
            if ($parts.Count -gt 0) {
                $columns[$column] = [pscustomobject]@{
                    Column = $column
                    Letter = Get-ColumnLetter $column
                    Path = ($parts -join ' > ')
                    Leaf = $parts[$parts.Count - 1]
                    Method = 'header'
                }
            }
        }
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($used)
        $dataStart = if ($descriptionRow) { $descriptionRow + 1 } else { $usedStartRow + 6 }
        return [pscustomobject]@{ Columns = $columns; HeaderRows = $headerRows; DataStart = $dataStart }
    }
    $headerRows = New-Object System.Collections.Generic.List[int]
    $descriptionRow = $null
    $leafHeaderRow = $null
    $bestReq03HeaderRow = $null
    $bestReq03HeaderCount = -1

    # Find the row containing the leaf field names for the selected profile.
    # Rows above it are the hierarchical group headers. Rows below it contain
    # XML names and descriptions and must not participate in label matching.
    for ($row = $used.Row; $row -le [math]::Min($maxRow, 10); $row++) {
        $skuFound = $false
        $productNameFound = $false
        $platformSkuFound = $false
        $req03Headers = @{}
        for ($column = $used.Column; $column -le $maxColumn; $column++) {
            $text = Normalize-Text (Get-HeaderCellText $Worksheet $row $column)
            if ($text -eq 'sku') { $skuFound = $true }
            if ($text -eq 'product name') { $productNameFound = $true }
            if ($text -eq '平台sku') { $platformSkuFound = $true }
            if (@('sku(直接从sheet 1导入）', 'sku价(￥)', '重量(g)', '长', '宽', '高') -contains $text) {
                $req03Headers[$text] = $true
            }
        }
        if ($MappingProfile -eq 'Req03' -and $req03Headers.Count -gt $bestReq03HeaderCount) {
            $bestReq03HeaderRow = $row
            $bestReq03HeaderCount = $req03Headers.Count
        }
        $rowMatches = if ($MappingProfile -eq 'Req02') {
            $skuFound -and $platformSkuFound
        } elseif ($MappingProfile -eq 'Req03') {
            $req03Headers.Count -eq 6
        } else {
            $skuFound -and $productNameFound
        }
        if ($rowMatches) {
            $leafHeaderRow = $row
            break
        }
    }
    if ($MappingProfile -eq 'Req03' -and $null -eq $leafHeaderRow) {
        $leafHeaderRow = if ($null -ne $bestReq03HeaderRow) { $bestReq03HeaderRow } else { $used.Row }
    }
    if ($null -eq $leafHeaderRow) { throw '目标工作表没有可识别的字段表头。' }
    for ($row = $used.Row; $row -le $leafHeaderRow; $row++) {
        if ($row -gt $used.Row) { $headerRows.Add($row) }
    }
    if ($headerRows.Count -eq 0) { $headerRows.Add($leafHeaderRow) }
    $headerLastRow = $leafHeaderRow

    for ($row = $headerLastRow + 1; $MappingProfile -eq 'Mainline' -and $row -le [math]::Min($maxRow, $headerLastRow + 3); $row++) {
        $keywordHits = 0
        for ($column = $used.Column; $column -le $maxColumn; $column++) {
            $sample = Normalize-Text (Get-HeaderCellText $Worksheet $row $column)
            if ($sample -match 'alphanumeric,|decimal,|closed list -|dateonly,|number,|boolean,') {
                $keywordHits++
            }
        }
        # XML-name rows can contain isolated tokens such as "url" or
        # "date". A description row repeats type markers across the whole
        # schema, so require several independent hits.
        if ($keywordHits -ge 5) {
            $descriptionRow = $row
            break
        }
    }
    $dataStart = if ($descriptionRow) { $descriptionRow + 1 } else { $headerLastRow + 1 }
    $columns = @{}
    for ($column = $used.Column; $column -le $maxColumn; $column++) {
        $parts = New-Object System.Collections.Generic.List[string]
        foreach ($row in $headerRows) {
            $text = Normalize-Text (Get-HeaderCellText $Worksheet $row $column)
            if ($text -and ($parts.Count -eq 0 -or $parts[$parts.Count - 1] -ne $text)) {
                $parts.Add($text)
            }
        }
        if ($parts.Count -gt 0) {
            $columns[$column] = [pscustomobject]@{
                Column = $column
                Letter = Get-ColumnLetter $column
                Path = ($parts -join ' > ')
                Leaf = $parts[$parts.Count - 1]
                Method = 'header'
            }
        }
    }
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($used)
    return [pscustomobject]@{ Columns = $columns; HeaderRows = $headerRows; DataStart = $dataStart }
}

function Find-TargetColumn($TargetColumns, [string[]]$LeafNames, [string[]]$PathHints = @(), [string]$FallbackLetter = '') {
    $wanted = @($LeafNames | ForEach-Object { Normalize-Text $_ } | Where-Object { $_ })
    $candidates = @($TargetColumns.GetEnumerator() | Where-Object { $wanted -contains $_.Value.Leaf })
    if ($candidates.Count -eq 1) { return $candidates[0].Value }
    if ($candidates.Count -gt 1 -and $PathHints.Count -gt 0) {
        $hints = @($PathHints | ForEach-Object { Normalize-Text $_ })
        $pathMatches = @($candidates | Where-Object {
            foreach ($hint in $hints) {
                if ($_.Value.Path -like "*$hint*") { return $true }
            }
            return $false
        })
        if ($pathMatches.Count -eq 1) { return $pathMatches[0].Value }
    }
    if ($candidates.Count -gt 1) {
        $locations = ($candidates | ForEach-Object { $_.Value.Letter + ':' + $_.Value.Path }) -join '; '
        throw "目标字段名称存在多个候选列，无法安全匹配 [$($LeafNames -join ', ')]: $locations"
    }
    if ($FallbackLetter) {
        $number = Get-ColumnNumber $FallbackLetter
        return [pscustomobject]@{
            Column = $number
            Letter = $FallbackLetter.ToUpperInvariant()
            Path = $LeafNames[0]
            Leaf = $LeafNames[0]
            Method = 'fallback-column'
        }
    }
    return $null
}

function Find-MainlineConstantTargetColumn($TargetColumns, [string]$LeafName, [string]$Path = '', [int]$Occurrence = 1, [string]$FallbackLetter = '') {
    $wantedLeaf = Normalize-Text $LeafName
    $wantedPath = Normalize-Text $Path
    # Path 只做「完整路径包含这一串」的比较。原来还有一条「按 ' > ' 拆段后任一段
    # 命中即可」的分支：段是字符串，`$_.Value.Path` 恒为 $null，这条分支从未命中；
    # 若真按段匹配，`Unit` 会同时命中净含量与四个组装尺寸列，消歧反而失效。
    $candidates = @($TargetColumns.GetEnumerator() |
        Where-Object {
            $_.Value.Leaf -eq $wantedLeaf -and
            (-not $wantedPath -or ((Normalize-Text $_.Value.Path) -like "*$wantedPath*"))
        } |
        Sort-Object { [int]$_.Value.Column })
    if ($Occurrence -lt 1 -or $Occurrence -gt $candidates.Count) {
        if ($FallbackLetter) {
            $fallbackNumber = Get-ColumnNumber $FallbackLetter
            $fallback = $TargetColumns[$fallbackNumber]
            if ($null -ne $fallback -and $fallback.Leaf -eq $wantedLeaf) { return $fallback }
        }
        return $null
    }
    return $candidates[$Occurrence - 1].Value
}

function Get-LastRecordRow($Worksheet, [int]$DataStart) {
    $used = $Worksheet.UsedRange
    $constants = $null
    $last = 0
    try {
        # Constants distinguish records from preformatted rows and formula scaffolding.
        # Include all used columns, not only SKU or the mapped columns.
        try { $constants = $used.SpecialCells(2) } # xlCellTypeConstants
        catch [System.Runtime.InteropServices.COMException] {
            if ($_.Exception.HResult -ne -2146827284) { throw }
        }
        if ($null -ne $constants) {
            foreach ($area in $constants.Areas) {
                try {
                    $bottom = $area.Row + $area.Rows.Count - 1
                    if ($bottom -ge $DataStart) { $last = [math]::Max($last, $bottom) }
                } finally { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($area) }
            }
        }
        return $last
    } finally {
        foreach ($item in @($constants, $used)) {
            if ($null -ne $item) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($item) }
        }
    }
}

function Get-LastRecordRowForMappings($Worksheet, $Mappings, [int]$DataStart, [bool]$IncludeFormulas = $true) {
    $used = $Worksheet.UsedRange
    try {
        $usedLastRow = $used.Row + $used.Rows.Count - 1
        if ($usedLastRow -lt $DataStart) { return 0 }
        $last = 0
        $seen = @{}
        foreach ($mapping in $Mappings) {
            $column = [int]$mapping.Target.Column
            if ($seen.ContainsKey($column)) { continue }
            $seen[$column] = $true
            $letter = Get-ColumnLetter $column
            $range = $Worksheet.Range("${letter}${DataStart}:${letter}${usedLastRow}")
            try {
                $cellTypes = if ($IncludeFormulas) { @(2, -4123) } else { @(2) }
                foreach ($cellType in $cellTypes) { # constants, then formulas when requested
                    $cells = $null
                    try {
                        try { $cells = $range.SpecialCells($cellType) }
                        catch [System.Runtime.InteropServices.COMException] {
                            if ($_.Exception.HResult -ne -2146827284) { throw }
                        }
                        if ($null -ne $cells) {
                            foreach ($area in $cells.Areas) {
                                try {
                                    $bottom = $area.Row + $area.Rows.Count - 1
                                    $last = [math]::Max($last, $bottom)
                                } finally { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($area) }
                            }
                        }
                    } finally {
                        if ($null -ne $cells) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($cells) }
                    }
                }
            } finally { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($range) }
        }
        return $last
    } finally { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($used) }
}

function Get-LastReq05RecordRow($Worksheet, $Mappings, [int]$DataStart) {
    # 批量定位：每列一次 SpecialCells(xlCellTypeConstants)，与旧实现「HasFormula
    # 为 false 且 Value2 非空」等价。逐行扫全 UsedRange 是 O(行数 × 列数) 次跨进程
    # 调用；模板一旦带上格式占位行（同规模的上架模板曾到 8.8 万行），这一项就要
    # 二十多分钟，而写入本身只有几秒。
    try {
        return Get-LastRecordRowForMappings $Worksheet $Mappings $DataStart $false
    } catch {
        # SpecialCells 在受保护或结构异常的工作表上可能抛 COM 异常：回退逐行扫描，
        # 保持旧语义（宁可慢，也不能把「有记录」误判成空表而覆盖既有数据）。
        $used = $Worksheet.UsedRange
        try {
            $usedLastRow = $used.Row + $used.Rows.Count - 1
            for ($row = $usedLastRow; $row -ge $DataStart; $row--) {
                foreach ($mapping in $Mappings) {
                    $cell = $Worksheet.Cells.Item($row, [int]$mapping.Target.Column)
                    try {
                        if ($cell.HasFormula -eq $false -and $null -ne $cell.Value2 -and [string]$cell.Value2 -ne '') {
                            return $row
                        }
                    } finally { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($cell) }
                }
            }
            return 0
        } finally {
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($used)
        }
    }
}

function Convert-Req03Value([object]$Value, [string]$ValueType) {
    if ($null -eq $Value) { return '' }
    if ($ValueType -eq 'Text') { return [string]$Value }
    if ($Value -isnot [string]) { return $Value }
    $text = $Value.Trim()
    if (-not $text) { return '' }
    $number = [double]0
    if ([double]::TryParse(
        $text,
        [Globalization.NumberStyles]::Float,
        [Globalization.CultureInfo]::InvariantCulture,
        [ref]$number
    )) {
        if (-not [double]::IsNaN($number) -and -not [double]::IsInfinity($number)) {
            return $number
        }
    }
    return $Value
}

function Convert-Req04Value([object]$Value) {
    if ($null -eq $Value) {
        return [pscustomobject]@{ Value = ''; Converted = $true }
    }
    if ($Value -isnot [string]) {
        return [pscustomobject]@{ Value = $Value; Converted = $true }
    }
    $text = $Value.Trim()
    if (-not $text) {
        return [pscustomobject]@{ Value = ''; Converted = $true }
    }
    $number = [double]0
    if ([double]::TryParse(
        $text,
        [Globalization.NumberStyles]::Float,
        [Globalization.CultureInfo]::InvariantCulture,
        [ref]$number
    ) -and -not [double]::IsNaN($number) -and -not [double]::IsInfinity($number)) {
        return [pscustomobject]@{ Value = $number; Converted = $true }
    }
    return [pscustomobject]@{ Value = $Value; Converted = $false }
}

function Convert-MainlineConstantValue([object]$Value, [string]$ValueType) {
    if ($null -eq $Value) { return [pscustomobject]@{ Value = ''; Converted = $true } }
    $text = [string]$Value
    if ($ValueType -eq 'Text') {
        return [pscustomobject]@{ Value = $text; Converted = $true }
    }
    if ($Value -isnot [string]) {
        return [pscustomobject]@{ Value = $Value; Converted = $true }
    }
    $text = $text.Trim()
    if (-not $text) { return [pscustomobject]@{ Value = ''; Converted = $true } }
    $number = [double]0
    if ([double]::TryParse(
        $text,
        [Globalization.NumberStyles]::Float,
        [Globalization.CultureInfo]::InvariantCulture,
        [ref]$number
    ) -and -not [double]::IsNaN($number) -and -not [double]::IsInfinity($number)) {
        return [pscustomobject]@{ Value = $number; Converted = $true }
    }
    return [pscustomobject]@{ Value = $Value; Converted = $false }
}

function Test-ExcelErrorValue([object]$Value) {
    if ($null -eq $Value) { return $false }
    # Excel COM exposes worksheet error results through Value2 as HRESULT-like
    # Int32 values (for example, #N/A is -2146826246), not as the displayed
    # error text. Keep this list explicit so legitimate negative numbers are
    # never rejected as errors.
    if ($Value -isnot [int] -and $Value -isnot [long]) { return $false }
    return @(
        -2146826288, # #NULL!
        -2146826281, # #DIV/0!
        -2146826273, # #VALUE!
        -2146826265, # #REF!
        -2146826259, # #NAME?
        -2146826252, # #NUM!
        -2146826246, # #N/A
        -2146826245  # #GETTING_DATA / newer dynamic-array errors
    ) -contains ([long]$Value)
}

function Get-Req04SourceRows($Worksheet, $Columns, [string[]]$BusinessKeys, [string]$RowMode, [ref]$HiddenSkipped) {
    $used = $Worksheet.UsedRange
    $headerRow = $used.Row
    $lastRow = $used.Row + $used.Rows.Count - 1
    $rows = New-Object System.Collections.Generic.List[object]
    $seen = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::OrdinalIgnoreCase)
    try {
        $columnNumbers = @($Columns.Values | ForEach-Object { [int]$_.Column })
        $firstColumn = ($columnNumbers | Measure-Object -Minimum).Minimum
        $lastColumn = ($columnNumbers | Measure-Object -Maximum).Maximum
        $skuColumnIndex = [int]$Columns['SKU'].Column - $firstColumn + 1
        $firstLetter = Get-ColumnLetter $firstColumn
        $lastLetter = Get-ColumnLetter $lastColumn
        $dataRange = $Worksheet.Range("${firstLetter}${headerRow}:${lastLetter}${lastRow}")
        try {
            $valuesBlock = $dataRange.Value2
            $formulasBlock = $dataRange.Formula
        } finally {
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($dataRange)
        }
        $visibleLookup = if ($RowMode -eq 'Visible') {
            Get-VisibleRowLookup $Worksheet $columnNumbers ($headerRow + 1) ($lastRow - $headerRow)
        } else { $null }
        for ($row = $headerRow + 1; $row -le $lastRow; $row++) {
            $isHidden = if ($RowMode -eq 'Visible' -and $null -ne $visibleLookup) {
                -not $visibleLookup.Contains($row)
            } else {
                $rowRange = $Worksheet.Rows.Item($row)
                try { [bool]$rowRange.Hidden }
                finally { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($rowRange) }
            }
            $values = [ordered]@{}
            $hasNonFormulaBusinessValue = $false
            foreach ($key in $Columns.Keys) {
                $column = $Columns[$key].Column
                $rowIndex = $row - $headerRow + 1
                $columnIndex = $column - $firstColumn + 1
                $value = $valuesBlock[$rowIndex, $columnIndex]
                $formula = $formulasBlock[$rowIndex, $columnIndex]
                $hasFormula = $formula -is [string] -and $formula.StartsWith('=')
                if ($null -eq $value) { $value = '' }
                $values[$key] = $value
                if ($BusinessKeys -contains $key -and [string]$value -ne '') {
                    if (-not $hasFormula) { $hasNonFormulaBusinessValue = $true }
                }
            }
            $sku = [string]$values['SKU']
            $skuFormula = $formulasBlock[$rowIndex, $skuColumnIndex]
            $hasSkuFormula = $skuFormula -is [string] -and $skuFormula.StartsWith('=')
            # The Req04 source templates pre-fill formula rows below the real
            # SKU list.  Those rows commonly evaluate to 0 in the price sheet
            # or to an empty string in the units sheet.  Treat a formula-derived
            # blank/zero SKU as an empty structural row, never as a product.
            $formulaPlaceholderSku = $hasSkuFormula -and ($sku -eq '' -or $sku -eq '0')
            if ($isHidden -and $RowMode -eq 'Visible') {
                if (-not $formulaPlaceholderSku -and (-not [string]::IsNullOrWhiteSpace($sku) -or $hasNonFormulaBusinessValue)) {
                    $HiddenSkipped.Value++
                }
                continue
            }
            if ($formulaPlaceholderSku) {
                if ($hasNonFormulaBusinessValue) {
                    throw ('源工作表“{0}”第 {1} 行存在真实业务数据但 SKU 为空。' -f $Worksheet.Name, $row)
                }
                continue
            }
            if ([string]::IsNullOrWhiteSpace($sku)) {
                if ($hasNonFormulaBusinessValue) {
                    throw ('源工作表“{0}”第 {1} 行存在真实业务数据但 SKU 为空。' -f $Worksheet.Name, $row)
                }
                continue
            }
            foreach ($key in $Columns.Keys) {
                $value = $values[$key]
                if (Test-ExcelErrorValue $value) {
                    throw ('源工作表“{0}”第 {1} 行字段“{2}”包含 Excel 错误值（{3}），已停止写入。' -f $Worksheet.Name, $row, $key, $value)
                }
            }
            $key = Normalize-Text $sku
            if ($seen.ContainsKey($key)) {
                throw ('源工作表“{0}”存在重复 SKU：{1}（第 {2} 行与第 {3} 行）。' -f $Worksheet.Name, $sku, $seen[$key].Row, $row)
            }
            $record = [pscustomobject]@{ Row = $row; SKU = $sku; Key = $key; Values = $values }
            $seen[$key] = $record
            $rows.Add($record)
        }
        return [pscustomobject]@{ Rows = $rows; BySku = $seen }
    } finally {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($used)
    }
}

function Assert-WriteRegion($Worksheet, $Mappings, [int]$Start, [int]$Count) {
    if ($Count -eq 0) { return }
    $end = $Start + $Count - 1
    if ($end -gt $Worksheet.Rows.Count) { throw '写入数据超过工作表最大行数。' }
    foreach ($mapping in $Mappings) {
        $letter = $mapping.Target.Letter
        $range = $Worksheet.Range("${letter}${Start}:${letter}${end}")
        try {
            # Mixed ranges return null, so only an explicit false is safe.
            if ($range.HasFormula -ne $false -or $range.MergeCells -ne $false) {
                throw "写入区域 ${letter}${Start}:${letter}${end} 包含公式或合并单元格，为保护模板已停止写入。"
            }
        } finally { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($range) }
    }
}

function Apply-Req05WriteFormat($Worksheet, $TemplateWorksheet, $Mappings, [int]$DataStart, [int]$Start, [int]$Count) {
    if ($Count -eq 0) { return }
    $end = $Start + $Count - 1
    # The template has isolated malformed rows and a finite formatted area.
    # Use its first complete data row as the canonical per-column format.
    $referenceRow = $DataStart
    foreach ($mapping in $Mappings) {
        $column = [int]$mapping.Target.Column
        $source = $TemplateWorksheet.Cells.Item($referenceRow, $column)
        $startCell = $Worksheet.Cells.Item($Start, $column)
        $endCell = $Worksheet.Cells.Item($end, $column)
        $destination = $Worksheet.Range($startCell, $endCell)
        try {
            [void]$source.Copy()
            [void]$destination.PasteSpecial(-4122) # xlPasteFormats
        } finally {
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($destination)
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($endCell)
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($startCell)
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($source)
        }
    }

    $reference = $TemplateWorksheet.Rows.Item($referenceRow)
    $writeRows = $Worksheet.Range("${Start}:${end}")
    try { $writeRows.RowHeight = $reference.RowHeight }
    finally {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($writeRows)
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($reference)
        [void]($Worksheet.Application.CutCopyMode = $false)
    }
}

$excel = $null
$sourceWb = $null
$targetWb = $null
$sourceWs = $null
$sourceUnitsWs = $null
$sourcePriceWs = $null
$targetWs = $null
$req05TemplateWb = $null
$req05TemplateWs = $null
$sourceUsed = $null
$sourceUnitsUsed = $null
$sourcePriceUsed = $null
$workingTargetPath = $null
$applicationOptimized = $false
$mainlineConstantInput = @{}
$req04UnitInput = @{}
$stage = '检查输出路径'
$result = [ordered]@{
    success = $false
    output = $OutputPath
    source = $SourcePath
    target = $TargetPath
    targetSheet = ''
    rowsRead = 0
    rowsWritten = 0
    rowsHiddenSkipped = 0
    existingLastRow = 0
    writeStartRow = 0
    rowMode = $RowMode
    profile = $Profile
    writeMode = $WriteMode
    outputMode = $OutputMode
    mappings = @()
    skipped = @()
    warnings = @()
    message = ''
}

try {
    if ($Profile -eq 'Mainline' -and $MainlineConstantsBase64) {
        try {
            $jsonBytes = [Convert]::FromBase64String($MainlineConstantsBase64)
            $mainlineConstantsJson = [Text.Encoding]::UTF8.GetString($jsonBytes)
            $parsedConstants = $mainlineConstantsJson | ConvertFrom-Json
        }
        catch { throw '商品基础数据 常量列参数不是有效的 JSON。' }
        if ($null -ne $parsedConstants) {
            foreach ($property in $parsedConstants.PSObject.Properties) {
                if ($null -ne $property.Value) {
                    $mainlineConstantInput[$property.Name] = [string]$property.Value
                }
            }
        }
    }
    if ($Profile -eq 'Req04' -and $Req04UnitConstantsBase64) {
        try {
            $jsonBytes = [Convert]::FromBase64String($Req04UnitConstantsBase64)
            $req04UnitsJson = [Text.Encoding]::UTF8.GetString($jsonBytes)
            $parsedReq04Units = $req04UnitsJson | ConvertFrom-Json
        }
        catch { throw '上传价格数据 Unit 常量列参数不是有效的 JSON。' }
        if ($null -ne $parsedReq04Units) {
            foreach ($property in $parsedReq04Units.PSObject.Properties) {
                if ($null -ne $property.Value) {
                    $req04UnitInput[$property.Name] = [string]$property.Value
                }
            }
        }
    }
    if ($Profile -ne 'Req02' -and $WriteMode -ne 'Append') {
        throw 'WriteMode Replace 仅适用于自定义SKU方案。'
    }
    if ($OutputMode -eq 'AppendExisting' -and $WriteMode -ne 'Append') {
        throw '继续写入现有输出不能与 WriteMode Replace 同时使用。'
    }
    $resolvedOutput = [System.IO.Path]::GetFullPath($OutputPath)
    if (Test-Path -LiteralPath $resolvedOutput -PathType Container) { throw '输出路径是文件夹，请指定完整的 Excel 文件名。' }
    if (-not [System.IO.Path]::GetExtension($resolvedOutput)) { $resolvedOutput += [System.IO.Path]::GetExtension($TargetPath) }
    if ($Profile -eq 'Req05') {
        if ([System.IO.Path]::GetExtension($TargetPath) -ine '.xlsx') { throw '物流数据的文件 B 必须是 .xlsx 格式。' }
        if ([System.IO.Path]::GetExtension($resolvedOutput) -ine '.xlsx') { throw '物流数据的输出文件必须使用 .xlsx 格式。' }
        $ShippingTemplateId = $ShippingTemplateId.Trim()
        $FulfillmentCenterId = $FulfillmentCenterId.Trim()
        $ActionType = $ActionType.Trim()
    }
    if ($Profile -eq 'Req04' -and [System.IO.Path]::GetExtension($resolvedOutput) -ine [System.IO.Path]::GetExtension($TargetPath)) {
        throw "上传价格数据的输出扩展名必须跟随文件 B：$([System.IO.Path]::GetExtension($TargetPath))。"
    }
    if ($Profile -eq 'Req03' -and [System.IO.Path]::GetExtension($resolvedOutput) -ine '.xls') {
        throw '获取价格数据的输出文件必须使用 .xls 格式。'
    }
    $result.output = $resolvedOutput
    $outputDirectory = [System.IO.Path]::GetDirectoryName($resolvedOutput)
    if (-not (Test-Path -LiteralPath $outputDirectory)) { New-Item -ItemType Directory -Force -Path $outputDirectory | Out-Null }
    if ([System.IO.Path]::GetFullPath($TargetPath) -eq $resolvedOutput) { throw '输出文件不能覆盖原始 B 模板，请选择新的输出文件名。' }
    if ([System.IO.Path]::GetFullPath($SourcePath) -eq $resolvedOutput) { throw '输出文件不能覆盖文件 A。' }
    if ($OutputMode -eq 'AppendExisting' -and -not (Test-Path -LiteralPath $resolvedOutput -PathType Leaf)) {
        throw '选择继续写入时，输出文件必须已经存在。'
    }
    if (Test-Path -LiteralPath $resolvedOutput) {
        try {
            $probe = [IO.File]::Open($resolvedOutput, [IO.FileMode]::Open, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
            $probe.Dispose()
        } catch { throw "输出文件被占用或不可写：$resolvedOutput。请关闭该文件或选择新的输出文件名。" }
    }

    $stage = '启动 Excel'
    $excel = New-ExcelApplication
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.ScreenUpdating = $false
    $excel.EnableEvents = $false
    $applicationOptimized = $true
    $stage = '读取文件 A'
    $sourceWb = $excel.Workbooks.Open((Resolve-Path -LiteralPath $SourcePath).Path, 0, $true)
    if ($Profile -eq 'Req04') {
        $sourceSheetNames = @(foreach ($sheet in $sourceWb.Worksheets) {
            try { [string]$sheet.Name }
            finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($sheet) }
        })
        $missingSheets = @('导入 单位转换', '价格' | Where-Object { $_ -notin $sourceSheetNames })
        if ($missingSheets.Count -gt 0) {
            throw ('上传价格数据的文件 A 缺少工作表：{0}。请选择“获取价格数据”生成的价格计算结果文件。当前文件：{1}；包含工作表：{2}。' -f ($missingSheets -join '、'), [IO.Path]::GetFileName($SourcePath), ($sourceSheetNames -join '、'))
        }
    }
    # Work only on a private copy. Replace starts from B; AppendExisting starts
    # from the selected output so its current rows and workbook features survive.
    $baseTargetPath = if ($OutputMode -eq 'AppendExisting') { $resolvedOutput } else { (Resolve-Path -LiteralPath $TargetPath).Path }
    $workingTargetPath = Join-Path $outputDirectory ('.walmart_shelf_assistant_' + [guid]::NewGuid().ToString('N') + [System.IO.Path]::GetExtension($baseTargetPath))
    $stage = '准备输出副本'
    if ($workingTargetPath.Length -gt 259) {
        throw "输出目录过深，无法创建工作副本（路径长度 $($workingTargetPath.Length)）。请换一个更短的目标文件夹。"
    }
    Copy-Item -LiteralPath $baseTargetPath -Destination $workingTargetPath -Force
    Remove-Item -LiteralPath $workingTargetPath -Stream Zone.Identifier -ErrorAction SilentlyContinue
    $stage = if ($OutputMode -eq 'AppendExisting') { '读取现有输出副本' } else { '读取模板副本' }
    $targetWb = $excel.Workbooks.Open($workingTargetPath, 0, $false)
    $stage = '匹配并写入数据'
    $targetWs = Find-TargetSheet $targetWb $Profile
    $result.targetSheet = $targetWs.Name
    $targetInfo = Find-TargetColumns $targetWs $Profile
    $constantMappings = New-Object System.Collections.Generic.List[object]
    if ($Profile -eq 'Mainline') {
        $constantDefinitions = @(
            @{ Key = 'SpecProductType'; Leaf = 'Spec Product Type'; Path = ''; Occurrence = 1; ValueType = 'Text'; Requested = 'E' },
            @{ Key = 'ProductIdType'; Leaf = 'Product ID Type'; Path = ''; Occurrence = 1; ValueType = 'Text'; Requested = 'F' },
            @{ Key = 'BrandName'; Leaf = 'Brand Name'; Path = ''; Occurrence = 1; ValueType = 'Text'; Requested = 'I' },
            @{ Key = 'CountryOfOrigin'; Leaf = 'Country of Origin - Substantial Transformation'; Path = ''; Occurrence = 1; ValueType = 'Text'; Requested = 'L' },
            @{ Key = 'Condition'; Leaf = 'Condition'; Path = ''; Occurrence = 1; ValueType = 'Text'; Requested = 'M' },
            @{ Key = 'FulfillmentCenterId'; Leaf = 'Fulfillment Center ID'; Path = ''; Occurrence = 1; ValueType = 'Text'; Requested = 'N' },
            @{ Key = 'InventoryQuantity'; Leaf = 'Inventory Quantity'; Path = ''; Occurrence = 1; ValueType = 'Number'; Requested = 'O' },
            @{ Key = 'CountPerPack'; Leaf = 'Count Per Pack'; Path = ''; Occurrence = 1; ValueType = 'Number'; Requested = 'X' },
            @{ Key = 'MultipackQuantity'; Leaf = 'Multipack Quantity'; Path = ''; Occurrence = 1; ValueType = 'Number'; Requested = 'Y' },
            @{ Key = 'Prop65WarningRequired'; Leaf = 'Is Prop 65 Warning Required'; Path = ''; Occurrence = 1; ValueType = 'Text'; Requested = 'Z' },
            @{ Key = 'HasWrittenWarranty'; Leaf = 'Has Written Warranty'; Path = ''; Occurrence = 1; ValueType = 'Text'; Requested = 'AB' },
            @{ Key = 'Unit'; Leaf = 'Unit'; Path = 'Net Content (netContent) > Unit'; Occurrence = 1; ValueType = 'Text'; Requested = 'AC' },
            @{ Key = 'Measure'; Leaf = 'Measure'; Path = 'Measure'; Occurrence = 1; ValueType = 'Number'; Requested = 'AD' },
            @{ Key = 'AdditionalFeatures'; Leaf = 'Additional Features (+)'; Path = ''; Occurrence = 1; ValueType = 'Text'; Requested = 'AE' },
            @{ Key = 'Prop65WarningText'; Leaf = 'California Prop 65 Warning Text'; Path = ''; Occurrence = 1; ValueType = 'Text'; Requested = 'AV' },
            @{ Key = 'WarrantyText'; Leaf = 'Warranty Text'; Path = ''; Occurrence = 1; ValueType = 'Text'; Requested = 'BS'; HorizontalAlignment = 5 },
            @{ Key = 'VariantAttributeName1'; Leaf = 'Variant Attribute Names (+)'; Path = 'Variant Attribute Names (+)'; Occurrence = 1; ValueType = 'Text'; Requested = 'BV' },
            @{ Key = 'VariantAttributeName2'; Leaf = 'Variant Attribute Names 1(+)'; Path = ''; Occurrence = 1; ValueType = 'Text'; Requested = 'BW' },
            @{ Key = 'SwatchVariantAttribute'; Leaf = 'Swatch Variant Attribute'; Path = ''; Occurrence = 1; ValueType = 'Text'; Requested = 'BY' },
            @{ Key = 'FulfillmentLagTime'; Leaf = 'Fulfillment Lag Time'; Path = ''; Occurrence = 1; ValueType = 'Number'; Requested = 'CG' },
            @{ Key = 'ShipsInOriginalPackaging'; Leaf = 'Ships in Original Packaging'; Path = ''; Occurrence = 1; ValueType = 'Text'; Requested = 'CH' },
            @{ Key = 'MustShipAlone'; Leaf = 'Must ship alone?'; Path = ''; Occurrence = 1; ValueType = 'Text'; Requested = 'CI' }
        )
        foreach ($definition in $constantDefinitions) {
            $targetColumn = Find-MainlineConstantTargetColumn $targetInfo.Columns $definition.Leaf $definition.Path $definition.Occurrence $definition.Requested
            if ($null -eq $targetColumn -and $definition.Key -eq 'VariantAttributeName2') {
                # Older templates used the same header twice; never reuse the first column.
                $targetColumn = Find-MainlineConstantTargetColumn $targetInfo.Columns 'Variant Attribute Names (+)' 'Variant Attribute Names (+)' 2
            }
            if ($null -eq $targetColumn) {
                $missing = "商品基础数据常量列未找到：$($definition.Requested) / $($definition.Leaf)"
                $result.skipped += $missing
                $result.warnings += "$missing，已跳过该列。"
                continue
            }
            $constantMappings.Add([pscustomobject]@{ Definition = $definition; Target = $targetColumn })
            if ($mainlineConstantInput.ContainsKey($definition.Key) -and
                -not [string]::IsNullOrWhiteSpace([string]$mainlineConstantInput[$definition.Key])) {
                $result.mappings += [ordered]@{
                    source = 'GUI 主线常量'
                    sourceColumn = ''
                    sourceMethod = 'parameter'
                    targetColumn = $targetColumn.Letter
                    targetField = $targetColumn.Leaf
                    targetPath = $targetColumn.Path
                    targetMethod = 'header-path-occurrence'
                }
            }
        }
    }
    if ($Profile -ne 'Req04') {
        if ($Profile -eq 'Req05') {
            $sourceWs = Find-Req05SourceSheet $sourceWb
        } else {
            $sourceWs = $sourceWb.Worksheets.Item(1)
        }
        $sourceUsed = $sourceWs.UsedRange
        $sourceHeaderRow = $sourceUsed.Row
        $sourceLastRow = $sourceUsed.Row + $sourceUsed.Rows.Count - 1
    }

    if ($Profile -eq 'Req05') {
        $req05TemplateWb = $excel.Workbooks.Open((Resolve-Path -LiteralPath $TargetPath).Path, 0, $true)
        $req05TemplateWs = Find-TargetSheet $req05TemplateWb $Profile
        $sourceColumn = Find-Req05SourceColumn $sourceWs
        if ($null -eq $sourceColumn) { throw '文件 A 缺少“自定义SKU”或“自定义”字段。' }
        $definitions = @(
            @{ Key = 'SKU'; Targets = @('SKU'); Fallback = 'D' },
            @{ Key = 'ShippingTemplateId'; Targets = @('Shipping Template ID'); Fallback = 'E' },
            @{ Key = 'FulfillmentCenterId'; Targets = @('Fulfillment Center ID'); Fallback = 'F' },
            @{ Key = 'ActionType'; Targets = @('Action Type'); Fallback = 'G' }
        )
        $resolvedMappings = New-Object System.Collections.Generic.List[object]
        foreach ($definition in $definitions) {
            $targetColumn = Find-TargetColumn $targetInfo.Columns $definition.Targets @() $definition.Fallback
            if ($null -eq $targetColumn) { throw "目标字段未找到：$($definition.Key)。" }
            $resolvedMappings.Add([pscustomobject]@{ Definition = $definition; Target = $targetColumn })
            $result.mappings += [ordered]@{
                source = if ($definition.Key -eq 'SKU') { '自定义SKU/自定义' } else { 'GUI' }
                sourceColumn = if ($definition.Key -eq 'SKU') { $sourceColumn.Header } else { '' }
                sourceMethod = if ($definition.Key -eq 'SKU') { $sourceColumn.Method } else { 'parameter' }
                targetColumn = $targetColumn.Letter; targetField = $targetColumn.Leaf
                targetPath = $targetColumn.Path; targetMethod = $targetColumn.Method
            }
        }
        $rows = New-Object System.Collections.Generic.List[object]
        $req05DataStart = $sourceHeaderRow + 1
        $req05RowCount = $sourceLastRow - $req05DataStart + 1
        $req05ColumnValues = Get-ColumnBlock $sourceWs ([int]$sourceColumn.Column) $req05DataStart $req05RowCount
        $req05VisibleLookup = if ($RowMode -eq 'Visible') {
            Get-VisibleRowLookup $sourceWs @([int]$sourceColumn.Column) $req05DataStart $req05RowCount
        } else { $null }
        for ($row = $req05DataStart; $row -le $sourceLastRow; $row++) {
            $value = Get-BlockValue $req05ColumnValues ($row - $req05DataStart)
            if ($null -eq $value -or [string]::IsNullOrWhiteSpace([string]$value)) { continue }
            if ($RowMode -eq 'Visible') {
                $isHidden = if ($null -ne $req05VisibleLookup) { -not $req05VisibleLookup.Contains($row) } else {
                    $rowRange = $sourceWs.Rows.Item($row)
                    try { [bool]$rowRange.Hidden }
                    finally { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($rowRange) }
                }
                if ($isHidden) { $result.rowsHiddenSkipped++; continue }
            }
            if (Test-ExcelErrorValue $value) { throw "文件 A 第 $row 行 SKU 包含 Excel 错误值，已停止写入。" }
            $rows.Add([pscustomobject]@{ Row = $row; SKU = [string]$value })
        }
        $dataRows = $rows
        $result.rowsRead = $dataRows.Count
        # Formula scaffolding is protected structure, not an existing Req05
        # business record. Assert-WriteRegion will reject a formula collision.
        $result.existingLastRow = Get-LastReq05RecordRow $targetWs $resolvedMappings $targetInfo.DataStart
        $writeStart = if ($result.existingLastRow -gt 0) { $result.existingLastRow + 1 } else { $targetInfo.DataStart }
        $result.writeStartRow = $writeStart
        Assert-WriteRegion $targetWs $resolvedMappings $writeStart $dataRows.Count
        $stage = '写入物流数据'
        if ($dataRows.Count -gt 0) {
            Apply-Req05WriteFormat $targetWs $req05TemplateWs $resolvedMappings $targetInfo.DataStart $writeStart $dataRows.Count
            foreach ($mapping in $resolvedMappings) {
                $block = New-Object 'object[,]' $dataRows.Count, 1
                for ($index = 0; $index -lt $dataRows.Count; $index++) {
                    $value = switch ($mapping.Definition.Key) {
                        'SKU' { $dataRows[$index].SKU }
                        'ShippingTemplateId' { $ShippingTemplateId }
                        'FulfillmentCenterId' { $FulfillmentCenterId }
                        'ActionType' { $ActionType }
                    }
                    # Values remain text. The current batch's format is normalized
                    # above from the template's first complete data row.
                    $block[($index), 0] = [string]$value
                }
                $letter = $mapping.Target.Letter
                $endRow = $writeStart + $dataRows.Count - 1
                $range = $targetWs.Range("${letter}${writeStart}:${letter}${endRow}")
                try { $range.Value2 = $block }
                finally { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($range) }
            }
            $result.rowsWritten = $dataRows.Count
        }
    } elseif ($Profile -eq 'Req04') {
        $sourceUnitsWs = $sourceWb.Worksheets.Item('导入 单位转换')
        $sourcePriceWs = $sourceWb.Worksheets.Item('价格')
        $unitDefinitions = @(
            @{ Key = 'SKU'; Names = @('SKU(直接从sheet 1导入）', 'SKU(直接从sheet 1导入)', 'SKU'); Fallback = 'A' },
            @{ Key = 'Weight'; Names = @('重量(lb)两位小数'); Fallback = 'E' },
            @{ Key = 'Length'; Names = @('长in'); Fallback = 'K' },
            @{ Key = 'Width'; Names = @('宽in'); Fallback = 'L' },
            @{ Key = 'Height'; Names = @('高in'); Fallback = 'M' }
        )
        $priceDefinitions = @(
            @{ Key = 'SKU'; Names = @('SKU(直接从sheet 1导入）', 'SKU(直接从sheet 1导入)', 'SKU'); Fallback = 'A' },
            @{ Key = 'SellingPrice'; Names = @('上架表价格'); Fallback = 'I' },
            @{ Key = 'MSRP'; Names = @('厂商价MSRP（公式） +10', '厂商价MSRP'); Fallback = 'Q' }
        )
        $unitColumns = @{}
        foreach ($definition in $unitDefinitions) {
            $column = Find-SourceColumn $sourceUnitsWs $definition.Names $definition.Fallback $true
            if ($null -eq $column) { throw ('源工作表“导入 单位转换”缺少字段：{0}。' -f $definition.Key) }
            $unitColumns[$definition.Key] = $column
        }
        $priceColumns = @{}
        foreach ($definition in $priceDefinitions) {
            $column = Find-SourceColumn $sourcePriceWs $definition.Names $definition.Fallback $true
            if ($null -eq $column) { throw ('源工作表“价格”缺少字段：{0}。' -f $definition.Key) }
            $priceColumns[$definition.Key] = $column
        }

        $targetDefinitions = @(
            @{ Key = 'Weight'; Targets = @('Shipping Weight (lbs)'); Hints = @(); Fallback = 'K'; SourceSheet = '导入 单位转换'; SourceKey = 'Weight'; SourceLabel = '重量(lb)两位小数(E)' },
            @{ Key = 'Length'; Targets = @('Measure'); Hints = @('Assembled Product Depth', 'assembledProductLength'); Fallback = 'AN'; SourceSheet = '导入 单位转换'; SourceKey = 'Length'; SourceLabel = '长in(K)' },
            @{ Key = 'Height'; Targets = @('Measure'); Hints = @('Assembled Product Height'); Fallback = 'AP'; SourceSheet = '导入 单位转换'; SourceKey = 'Height'; SourceLabel = '高in(M)' },
            @{ Key = 'Width'; Targets = @('Measure'); Hints = @('Assembled Product Width'); Fallback = 'AT'; SourceSheet = '导入 单位转换'; SourceKey = 'Width'; SourceLabel = '宽in(L)' },
            @{ Key = 'SellingPrice'; Targets = @('Selling Price'); Hints = @(); Fallback = 'J'; SourceSheet = '价格'; SourceKey = 'SellingPrice'; SourceLabel = '上架表价格(I)' },
            @{ Key = 'MSRP'; Targets = @('MSRP'); Hints = @(); Fallback = 'CR'; SourceSheet = '价格'; SourceKey = 'MSRP'; SourceLabel = '厂商价MSRP（公式） +10(Q)' },
            @{ Key = 'WeightAR'; Targets = @('Measure'); Hints = @('Assembled Product Weight'); Fallback = 'AR'; SourceSheet = '导入 单位转换'; SourceKey = 'Weight'; SourceLabel = '重量(lb)两位小数(E)' }
        )
        $resolvedMappings = New-Object System.Collections.Generic.List[object]
        foreach ($definition in $targetDefinitions) {
            $targetColumn = Find-TargetColumn $targetInfo.Columns $definition.Targets $definition.Hints $definition.Fallback
            if ($null -eq $targetColumn) { throw "目标字段未找到：$($definition.Key)。" }
            $sourceColumn = if ($definition.SourceSheet -eq '价格') { $priceColumns[$definition.SourceKey] } else { $unitColumns[$definition.SourceKey] }
            $resolvedMappings.Add([pscustomobject]@{ Definition = $definition; Source = $sourceColumn; Target = $targetColumn })
            $result.mappings += [ordered]@{
                source = "$($definition.SourceSheet).$($definition.SourceLabel)"
                sourceColumn = $sourceColumn.Header
                sourceMethod = $sourceColumn.Method
                targetColumn = $targetColumn.Letter
                targetField = $targetColumn.Leaf
                targetPath = $targetColumn.Path
                targetMethod = if ($targetColumn.Method) { $targetColumn.Method } else { 'header' }
            }
        }

        # Keep constants separate from resolvedMappings. They participate in
        # write-region protection, but not append detection or source lookup.
        $req04UnitDefinitions = @(
            @{ Key = 'AssembledProductDepthUnit'; Label = '组装后深度单位'; Targets = @('Unit'); Hints = @('Assembled Product Depth', 'assembledProductLength'); Fallback = 'AO' },
            @{ Key = 'AssembledProductHeightUnit'; Label = '组装后高度单位'; Targets = @('Unit'); Hints = @('Assembled Product Height', 'assembledProductHeight'); Fallback = 'AQ' },
            @{ Key = 'AssembledProductWeightUnit'; Label = '组装后重量单位'; Targets = @('Unit'); Hints = @('Assembled Product Weight', 'assembledProductWeight'); Fallback = 'AS' },
            @{ Key = 'AssembledProductWidthUnit'; Label = '组装后宽度单位'; Targets = @('Unit'); Hints = @('Assembled Product Width', 'assembledProductWidth'); Fallback = 'AU' }
        )
        $req04UnitMappings = New-Object System.Collections.Generic.List[object]
        $req04UnitTargetColumns = @{}
        foreach ($definition in $req04UnitDefinitions) {
            if (-not $req04UnitInput.ContainsKey($definition.Key) -or
                [string]::IsNullOrWhiteSpace([string]$req04UnitInput[$definition.Key])) {
                continue
            }
            $targetColumn = Find-TargetColumn $targetInfo.Columns $definition.Targets $definition.Hints $definition.Fallback
            if ($null -eq $targetColumn) { throw "目标 Unit 字段未找到：$($definition.Label)。" }
            if (@('AC', 'AD', 'AE') -contains $targetColumn.Letter) {
                throw "上传价格数据 Unit 常量列 $($definition.Label) 被解析到受保护列 $($targetColumn.Letter)，已停止写入。"
            }
            if ($req04UnitTargetColumns.ContainsKey([int]$targetColumn.Column)) {
                throw "上传价格数据 Unit 常量列解析到重复目标列 $($targetColumn.Letter)，已停止写入。"
            }
            $req04UnitTargetColumns[[int]$targetColumn.Column] = $true
            $req04UnitMappings.Add([pscustomobject]@{ Definition = $definition; Target = $targetColumn })
            $targetMethod = if ($targetColumn.Method) { $targetColumn.Method } else { 'header' }
            if ($targetMethod -eq 'fallback-column') {
                $result.warnings += "上传价格数据 Unit 常量列 $($definition.Label) 未按表头路径定位，已退回列 $($definition.Fallback)。"
            }
            $result.mappings += [ordered]@{
                source = "GUI 上传价格数据 常量.$($definition.Label)"
                sourceColumn = ''
                sourceMethod = 'parameter'
                targetColumn = $targetColumn.Letter
                targetField = $targetColumn.Leaf
                targetPath = $targetColumn.Path
                targetMethod = $targetMethod
            }
        }

        $hiddenSkipped = 0
        $unitData = Get-Req04SourceRows $sourceUnitsWs $unitColumns @('Weight', 'Length', 'Width', 'Height') $RowMode ([ref]$hiddenSkipped)
        $priceData = Get-Req04SourceRows $sourcePriceWs $priceColumns @('SellingPrice', 'MSRP') $RowMode ([ref]$hiddenSkipped)
        $result.rowsHiddenSkipped = $hiddenSkipped
        foreach ($unitRow in $unitData.Rows) {
            if (-not $priceData.BySku.ContainsKey($unitRow.Key)) {
                throw "SKU 在价格表中未找到匹配项：$($unitRow.SKU)。"
            }
        }
        foreach ($priceRow in $priceData.Rows) {
            if (-not $unitData.BySku.ContainsKey($priceRow.Key)) {
                throw "SKU 在单位转换表中未找到匹配项：$($priceRow.SKU)。"
            }
        }
        $dataRows = New-Object System.Collections.Generic.List[object]
        foreach ($unitRow in $unitData.Rows) {
            $priceRow = $priceData.BySku[$unitRow.Key]
            $values = [ordered]@{
                Weight = $unitRow.Values['Weight']
                Length = $unitRow.Values['Length']
                Width = $unitRow.Values['Width']
                Height = $unitRow.Values['Height']
                SellingPrice = $priceRow.Values['SellingPrice']
                MSRP = $priceRow.Values['MSRP']
            }
            $hasBusinessValue = $false
            foreach ($value in $values.Values) {
                if ([string]$value -ne '') {
                    $hasBusinessValue = $true
                    break
                }
            }
            if (-not $hasBusinessValue) { continue }
            $dataRows.Add([pscustomobject]@{
                SKU = $unitRow.SKU
                Key = $unitRow.Key
                Values = $values
            })
        }
        $result.rowsRead = $dataRows.Count
        $stage = '检查追加位置'
        $result.existingLastRow = Get-LastRecordRowForMappings $targetWs $resolvedMappings $targetInfo.DataStart
        # Req04 always appends relative to the selected base workbook. OutputMode
        # only chooses B versus an existing output as that base; it never clears
        # the template's existing records.
        # 串联方案（上架全流程）第③步需要把价格列写在与第①步选品信息相同的
        # 行区间（同一批 SKU），故允许外部显式指定写入起点；未指定时沿用
        # existingLastRow + 1 的既有追加语义。
        $writeStart = if ($WriteStartRow -gt 0) {
            $WriteStartRow
        } elseif ($result.existingLastRow -gt 0) {
            $result.existingLastRow + 1
        } else {
            $targetInfo.DataStart
        }
        $result.writeStartRow = $writeStart
        Assert-WriteRegion $targetWs $resolvedMappings $writeStart $dataRows.Count
        Assert-WriteRegion $targetWs $req04UnitMappings $writeStart $dataRows.Count
        $stage = '写入上传价格数据'
        if ($dataRows.Count -gt 0) {
            # 每列沿用模板「自己这一列」数据首行的数字格式。以前只取 Length 列
            # 的格式套给全部七列，模板里 K / J / CR 是常规、AN/AP/AT/AR 是两位
            # 小数时，前三列会被改坏（同一份模板跑出来的新行格式与既有数据行
            # 不一致）。NumberFormatLocal 仍然是为了兼容非中文 Excel 的格式记号。
            $req04ColumnFormats = @{}
            foreach ($mapping in $resolvedMappings) {
                $formatCell = $null
                try {
                    $formatCell = $targetWs.Cells.Item($targetInfo.DataStart, $mapping.Target.Column)
                    $formatText = [string]$formatCell.NumberFormatLocal
                    if (-not [string]::IsNullOrWhiteSpace($formatText)) {
                        $req04ColumnFormats[[int]$mapping.Target.Column] = $formatText
                    }
                } catch {
                    # 读不到某一列的格式就让它保持模板原样，不阻断整批写入。
                } finally {
                    if ($null -ne $formatCell) {
                        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($formatCell)
                    }
                }
            }
            foreach ($mapping in $resolvedMappings) {
                $block = New-Object 'object[,]' $dataRows.Count, 1
                for ($index = 0; $index -lt $dataRows.Count; $index++) {
                    $rawValue = $dataRows[$index].Values[$mapping.Definition.SourceKey]
                    $converted = Convert-Req04Value $rawValue
                    $block[($index), 0] = $converted.Value
                    if (-not $converted.Converted -and [string]$rawValue -ne '') {
                        $result.warnings += ('SKU {0}：源字段 {1}.{2} 的值“{3}”无法转换为数值，已按文本写入目标 {4}.{5}。'-f $dataRows[$index].SKU, $mapping.Definition.SourceSheet, $mapping.Definition.SourceLabel, $rawValue, $mapping.Target.Letter, $mapping.Target.Leaf)
                    }
                }
                $letter = $mapping.Target.Letter
                $endRow = $writeStart + $dataRows.Count - 1
                $range = $targetWs.Range("${letter}${writeStart}:${letter}${endRow}")
                # Req04 writes each mapped cell with Excel's default horizontal
                # alignment (General) and numeric display format. Other
                # profiles retain their existing alignment/format rules below.
                try {
                    $range.Value2 = $block
                    $range.HorizontalAlignment = 1
                    # 只套自己这一列的模板格式；没读到就保持模板原样。
                    if ($req04ColumnFormats.ContainsKey([int]$mapping.Target.Column)) {
                        $range.NumberFormatLocal = $req04ColumnFormats[[int]$mapping.Target.Column]
                    }
                }
                finally { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($range) }
            }
            foreach ($mapping in $req04UnitMappings) {
                $rawValue = [string]$req04UnitInput[$mapping.Definition.Key]
                $block = New-Object 'object[,]' $dataRows.Count, 1
                for ($index = 0; $index -lt $dataRows.Count; $index++) {
                    $block[($index), 0] = $rawValue
                }
                $letter = $mapping.Target.Letter
                $endRow = $writeStart + $dataRows.Count - 1
                $range = $targetWs.Range("${letter}${writeStart}:${letter}${endRow}")
                try { $range.Value2 = $block }
                finally { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($range) }
            }
            $result.rowsWritten = $dataRows.Count
        }
    } else {
    $sourceDefinitions = if ($Profile -eq 'Req02') { @(
        @{ Key = 'SKU'; Names = @('SKU'); Fallback = ''; Targets = @('SKU') },
        @{ Key = '自定义'; Names = @('自定义', '自定义SKU'); Fallback = ''; Targets = @('平台SKU') }
    ) } elseif ($Profile -eq 'Req03') { @(
        @{ Key = '自定义SKU'; Names = @('自定义SKU', '自定义'); Fallback = 'D'; Targets = @('SKU(直接从sheet 1导入）'); TargetFallback = 'A'; ValueType = 'Text' },
        @{ Key = 'SKU价(￥)'; Names = @('SKU价(￥)'); Fallback = 'AA'; Targets = @('SKU价(￥)'); TargetFallback = 'B'; ValueType = 'Number' },
        @{ Key = '重量(g)'; Names = @('重量(g)'); Fallback = 'AE'; Targets = @('重量(g)'); TargetFallback = 'C'; ValueType = 'Number' },
        @{ Key = '长'; Names = @('长'); Fallback = 'AY'; Targets = @('长'); TargetFallback = 'H'; ValueType = 'Number' },
        @{ Key = '宽'; Names = @('宽'); Fallback = 'AZ'; Targets = @('宽'); TargetFallback = 'I'; ValueType = 'Number' },
        @{ Key = '高'; Names = @('高'); Fallback = 'BA'; Targets = @('高'); TargetFallback = 'J'; ValueType = 'Number' }
    ) } else { @(
        @{ Key = '自定义SKU'; Names = @('自定义SKU'); Fallback = 'D'; Targets = @('SKU') },
        @{ Key = '标题'; Names = @('标题'); Fallback = 'N'; Targets = @('Product Name') },
        @{ Key = '长描述'; Names = @('长描述'); Fallback = 'O'; Targets = @('Site Description') },
        @{ Key = '五点1'; Names = @('五点1'); Fallback = 'P'; Targets = @('Key Features (+)') },
        @{ Key = '五点2'; Names = @('五点2'); Fallback = 'Q'; Targets = @('Key Features 1 (+)') },
        @{ Key = '五点3'; Names = @('五点3'); Fallback = 'R'; Targets = @('Key Features 2 (+)') },
        @{ Key = '五点4'; Names = @('五点4'); Fallback = 'S'; Targets = @('Key Features 3 (+)') },
        @{ Key = '五点5'; Names = @('五点5'); Fallback = 'T'; Targets = @('Key Features 4 (+)') },
        @{ Key = '小平台专用链接2'; Names = @('小平台专用链接 2', '小平台专用链接2'); Fallback = 'AI'; Targets = @('Main Image URL') },
        @{ Key = '颜色'; Names = @('颜色'); Fallback = 'L'; Targets = @('Color') },
        @{ Key = '小平台专用链接1'; Names = @('小平台专用链接 1', '小平台专用链接1'); Fallback = 'AG'; Targets = @('Additional Image URL (+)') },
        @{ Key = '小平台专用链接2附加'; Names = @('小平台专用链接 2', '小平台专用链接2'); Fallback = 'AI'; Targets = @('Additional Image URL 1 (+)') },
        @{ Key = '小平台专用链接3'; Names = @('小平台专用链接 3', '小平台专用链接3'); Fallback = 'AK'; Targets = @('Additional Image URL 2 (+)') },
        @{ Key = '小平台专用链接4'; Names = @('小平台专用链接 4', '小平台专用链接4'); Fallback = 'AM'; Targets = @('Additional Image URL 3 (+)') },
        @{ Key = '小平台专用链接5'; Names = @('小平台专用链接 5', '小平台专用链接5'); Fallback = 'AO'; Targets = @('Additional Image URL 4 (+)') },
        @{ Key = '小平台专用链接6'; Names = @('小平台专用链接 6', '小平台专用链接6'); Fallback = 'AQ'; Targets = @('Additional Image URL 5 (+)') },
        @{ Key = '小平台专用链接7'; Names = @('小平台专用链接 7', '小平台专用链接7'); Fallback = 'AS'; Targets = @('Additional Image URL 6 (+)') },
        @{ Key = '小平台专用链接8'; Names = @('小平台专用链接 8', '小平台专用链接8'); Fallback = 'AU'; Targets = @('Additional Image URL 7 (+)') },
        # The supplied A template has an empty E header; preserve the
        # documented E-column mapping instead of treating the nearby 父SKU
        # helper column B as the source for Variant Group ID.
        @{ Key = '父SKU'; Names = @(); Fallback = 'E'; Targets = @('Variant Group ID') },
        @{ Key = '代理链接100*100缩率图'; Names = @('代理链接100*100缩率图'); Fallback = 'AX'; Targets = @('Swatch Image URL') }
    ) }

    $resolvedMappings = New-Object System.Collections.Generic.List[object]
    foreach ($definition in $sourceDefinitions) {
        $sourceColumn = Find-SourceColumn $sourceWs $definition.Names $definition.Fallback
        $targetColumn = Find-TargetColumn $targetInfo.Columns $definition.Targets @() $definition.TargetFallback
        if ($null -eq $sourceColumn) {
            $result.skipped += "源字段未找到: $($definition.Key)"
            continue
        }
        if ($null -eq $targetColumn) {
            $result.skipped += "目标字段未找到: $($definition.Targets -join ', ')"
            continue
        }
        $resolvedMappings.Add([pscustomobject]@{ Definition = $definition; Source = $sourceColumn; Target = $targetColumn })
        $result.mappings += [ordered]@{
            source = $definition.Key
            sourceColumn = $sourceColumn.Header
            sourceMethod = $sourceColumn.Method
            targetColumn = $targetColumn.Letter
            targetField = $targetColumn.Leaf
            targetPath = $targetColumn.Path
            targetMethod = if ($targetColumn.Method) { $targetColumn.Method } else { 'header' }
        }
    }

    if ($Profile -eq 'Req02' -and $resolvedMappings.Count -ne 2) {
        throw "自定义SKU映射不完整：必须同时找到源字段 SKU、自定义（兼容自定义SKU）及目标字段 SKU、平台SKU。"
    }

    $sourceDataStart = $sourceHeaderRow + 1
    $sourceRowCount = $sourceLastRow - $sourceDataStart + 1
    $sourceColumnCache = @{}
    $sourceColumnNumbers = @()
    foreach ($mapping in $resolvedMappings) {
        $columnNumber = [int]$mapping.Source.Column
        if ($sourceColumnCache.ContainsKey($columnNumber)) { continue }
        $sourceColumnCache[$columnNumber] = Get-ColumnBlock $sourceWs $columnNumber $sourceDataStart $sourceRowCount
        $sourceColumnNumbers += $columnNumber
    }
    $visibleLookup = if ($RowMode -eq 'Visible') {
        Get-VisibleRowLookup $sourceWs $sourceColumnNumbers $sourceDataStart $sourceRowCount
    } else { $null }

    $dataRows = New-Object System.Collections.Generic.List[int]
    for ($row = $sourceDataStart; $row -le $sourceLastRow; $row++) {
        $hasValue = $false
        foreach ($columnNumber in $sourceColumnNumbers) {
            $value = Get-BlockValue $sourceColumnCache[$columnNumber] ($row - $sourceDataStart)
            if ($null -ne $value -and [string]$value -ne '') { $hasValue = $true; break }
        }
        if (-not $hasValue) { continue }
        if ($RowMode -eq 'Visible') {
            $isHidden = if ($null -ne $visibleLookup) { -not $visibleLookup.Contains($row) } else {
                $sourceRowRange = $sourceWs.Rows.Item($row)
                try { [bool]$sourceRowRange.Hidden }
                finally { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($sourceRowRange) }
            }
            if ($isHidden) {
                $result.rowsHiddenSkipped++
                continue
            }
        }
        $dataRows.Add($row)
    }
    $result.rowsRead = $dataRows.Count

    $stage = if ($Profile -eq 'Req02' -and $WriteMode -eq 'Replace') { '检查替换区域' } else { '检查追加位置' }
    $result.existingLastRow = if ($Profile -eq 'Req03') {
        Get-LastRecordRowForMappings $targetWs $resolvedMappings $targetInfo.DataStart
    } else {
        Get-LastRecordRow $targetWs $targetInfo.DataStart
    }
    $writeStart = if ($Profile -eq 'Req02' -and $WriteMode -eq 'Replace') {
        $targetInfo.DataStart
    } elseif ($result.existingLastRow -gt 0) {
        $result.existingLastRow + 1
    } else {
        $targetInfo.DataStart
    }
    $result.writeStartRow = $writeStart
    if ($Profile -eq 'Req02' -and $WriteMode -eq 'Replace' -and $dataRows.Count -gt 0) {
        $clearEnd = [math]::Max($result.existingLastRow, $writeStart + $dataRows.Count - 1)
        if ($clearEnd -ge $writeStart) {
            Assert-WriteRegion $targetWs $resolvedMappings $writeStart ($clearEnd - $writeStart + 1)
            $stage = '清理自定义SKU旧数据'
            foreach ($mapping in $resolvedMappings) {
                $letter = $mapping.Target.Letter
                $range = $targetWs.Range("${letter}${writeStart}:${letter}${clearEnd}")
                try { $range.ClearContents() }
                finally { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($range) }
            }
        }
    } else {
        Assert-WriteRegion $targetWs $resolvedMappings $writeStart $dataRows.Count
    }
    $stage = if ($Profile -eq 'Req02') { '写入自定义SKU数据' } elseif ($Profile -eq 'Req03') { '写入获取价格数据' } else { '写入追加数据' }

    if ($Profile -eq 'Req03' -and $dataRows.Count -gt 0) {
        foreach ($mapping in $resolvedMappings) {
            $block = New-Object 'object[,]' $dataRows.Count, 1
            $columnValues = $sourceColumnCache[[int]$mapping.Source.Column]
            for ($index = 0; $index -lt $dataRows.Count; $index++) {
                $value = Get-BlockValue $columnValues ($dataRows[$index] - $sourceDataStart)
                $block[($index), 0] = Convert-Req03Value $value $mapping.Definition.ValueType
            }
            $letter = $mapping.Target.Letter
            $endRow = $writeStart + $dataRows.Count - 1
            $range = $targetWs.Range("${letter}${writeStart}:${letter}${endRow}")
            try { $range.Value2 = $block }
            finally { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($range) }
        }
        $result.rowsWritten = $dataRows.Count
    } else {
        if ($dataRows.Count -gt 0) {
            $writeEnd = $writeStart + $dataRows.Count - 1
            foreach ($mapping in $resolvedMappings) {
                $columnValues = $sourceColumnCache[[int]$mapping.Source.Column]
                $block = New-Object 'object[,]' $dataRows.Count, 1
                for ($index = 0; $index -lt $dataRows.Count; $index++) {
                    $value = Get-BlockValue $columnValues ($dataRows[$index] - $sourceDataStart)
                    if ($null -eq $value) { $value = '' }
                    $block[($index), 0] = $value
                }
                $letter = $mapping.Target.Letter
                $range = $targetWs.Range("${letter}${writeStart}:${letter}${writeEnd}")
                try {
                    $range.Value2 = $block
                    if ($Profile -ne 'Req02') {
                        $alignment = if ((Normalize-Text $mapping.Target.Leaf) -eq 'color') { -4131 } else { 5 }
                        $range.HorizontalAlignment = $alignment
                    }
                } finally { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($range) }
            }
        }
        $result.rowsWritten = $dataRows.Count
        if ($Profile -eq 'Mainline' -and $dataRows.Count -gt 0 -and $constantMappings.Count -gt 0) {
            $writeEnd = $writeStart + $dataRows.Count - 1
            $activeConstantMappings = @($constantMappings | Where-Object {
                $key = $_.Definition.Key
                $mainlineConstantInput.ContainsKey($key) -and
                    -not [string]::IsNullOrWhiteSpace([string]$mainlineConstantInput[$key])
            })
            if ($activeConstantMappings.Count -gt 0) {
                Assert-WriteRegion $targetWs $activeConstantMappings $writeStart $dataRows.Count
            }
            foreach ($mapping in $activeConstantMappings) {
                $key = $mapping.Definition.Key
                $rawValue = $mainlineConstantInput[$key]
                $block = New-Object 'object[,]' $dataRows.Count, 1
                $converted = Convert-MainlineConstantValue $rawValue $mapping.Definition.ValueType
                if (-not $converted.Converted -and $mapping.Definition.ValueType -eq 'Number') {
                    $result.warnings += "商品基础数据常量列 $($mapping.Definition.Requested) 的值 [$rawValue] 无法转换为数值，已按文本写入。"
                }
                for ($index = 0; $index -lt $dataRows.Count; $index++) {
                    $block[($index), 0] = $converted.Value
                }
                $letter = $mapping.Target.Letter
                $range = $targetWs.Range("${letter}${writeStart}:${letter}${writeEnd}")
                try {
                    $range.Value2 = $block
                    if ($mapping.Definition.ContainsKey('HorizontalAlignment')) {
                        $range.HorizontalAlignment = [int]$mapping.Definition.HorizontalAlignment
                    }
                }
                finally { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($range) }
            }
        }
    }

    }

    # 「物流数据」的 D:G 格式基准是从**原始模板**读的，那份工作簿在本实例里一直
    # 开到 finally。而输出默认名现在就是模板文件名（C37），Excel 不允许把一个
    # 工作簿另存为与另一个**已打开文档同名**的文件（即使目录不同），于是每一批
    # 都在「保存」这一步失败，报「要保存的文件不能与已打开的文档重名」。
    # 基准在写入前已经取完（Apply-Req05WriteFormat），这里提前关闭并释放，
    # 让 SaveAs 时实例内不再有同名文档。其它方案不打开模板，走不到这里。
    if ($req05TemplateWb) {
        try { $req05TemplateWb.Close($false) } catch {}
        if ($req05TemplateWs) {
            try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($req05TemplateWs) } catch {}
        }
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($req05TemplateWb) } catch {}
        $req05TemplateWs = $null
        $req05TemplateWb = $null
    }

    $stage = '保存输出文件'
    $excel.EnableEvents = $true
    $excel.ScreenUpdating = $true
    $applicationOptimized = $false
    $targetWb.SaveAs($resolvedOutput)
    $result.output = $targetWb.FullName
    $result.success = $true
    $result.message = if ($dataRows.Count -eq 0) { '未发现源数据行；已生成未填充的输出副本。' } else { '映射完成。' }
    if ($result.warnings.Count -gt 0) {
        $result.message += " 数值转换警告 $($result.warnings.Count) 条，已按文本写入。"
    }
}
catch {
    $result.message = $_.Exception.Message
    $result.stage = $stage
    if ($stage -eq '保存输出文件') {
        # 两种失败原因完全不同，提示不能混：重名是「同一实例里有同名文档」，
        # 与用户是否开着 WPS 无关；占用才是「文件被锁」。混在一起会让人关错东西。
        $hint = if ($result.message -match '重名|名称相同|same name') {
            '该文件名与另一个已打开的工作簿同名，Excel 不允许同时打开两个同名文档。请改用不同的输出文件名，或关闭同名文档后重试。'
        } else {
            '请确认输出文件未在 Excel/WPS 中打开，或选择新的文件名。'
        }
        $result.message = "无法保存到 $resolvedOutput。" + $hint + '原始错误：' + $result.message
    }
    $result.errorLine = $_.InvocationInfo.ScriptLineNumber
    $result.errorType = $_.Exception.GetType().FullName
    if ($result.message -match '80010108|RPC_E_DISCONNECTED') {
        $result.message = 'Excel 连接已断开。请重新运行任务；如果再次失败，请提供本次使用的 A/B 文件路径。原始错误：' + $result.message
    }
}
finally {
    # A disconnected Excel instance must not suppress the original result.
    if ($excel -and $applicationOptimized) {
        try { $excel.EnableEvents = $true } catch {}
        try { $excel.ScreenUpdating = $true } catch {}
    }
    if ($sourceWb) { try { $sourceWb.Close($false) } catch {} }
    if ($req05TemplateWb) { try { $req05TemplateWb.Close($false) } catch {} }
    if ($targetWb) { try { $targetWb.Close($false) } catch {} }
    # 先释放工作表/区域引用，再 Quit（C44）。只 Quit 不释放时 Excel 会认为仍有
    # 活引用，进程留在后台；随后 Office 的异常关闭恢复还会以 /restore 拉起一个
    # 停在「开始屏幕」的可见窗口——用户看到的就是「填充完成后又冒出一个 Excel」。
    foreach ($object in @($sourceUsed, $sourceWs, $sourceUnitsWs, $sourcePriceWs, $targetWs, $req05TemplateWs, $sourceWb, $req05TemplateWb, $targetWb)) {
        if ($object) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($object) } catch {} }
    }
    if ($excel) {
        try { $excel.Quit() } catch {}
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) } catch {}
    }
    if ($workingTargetPath -and (Test-Path -LiteralPath $workingTargetPath)) {
        Remove-Item -LiteralPath $workingTargetPath -Force -ErrorAction SilentlyContinue
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

$result | ConvertTo-Json -Depth 8 -Compress
if (-not $result.success) { exit 1 }
