param(
    [string]$Target,
    [switch]$KeepOutput
)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)

# 独立探针：只验证「文件 C 的着色语义」（PROJECT.md C36），不重复 verify_ean.ps1
# 已覆盖的边界（不足/已占用/历史批次隔离）。
#
# 与 verify_ean.ps1 的分工：
#   verify_ean  case E 只跑两批，验证「红 → 黄」，即相邻不同色；
#   本探针     跑五批，验证 红 → 黄 → 蓝 → 红 → 黄 的完整循环与回绕，
#              并逐条断言：只染 EAN 列、表头不染、旁列不染、不删行、
#              已填色行内容不参与校验、下一批颜色取自最后一条填色行。
#
# 所有断言都直接读 Excel COM 的 Interior.Color / ColorIndex，不看脚本自报。
#
# 用法：powershell -NoProfile -ExecutionPolicy Bypass -File tests\probe_ean_colors.ps1

if (-not $Target) { $Target = Join-Path (Split-Path $PSScriptRoot -Parent) '文件\01\B模板01.xlsx' }

$repo = Split-Path $PSScriptRoot -Parent
$mapper = Join-Path $repo 'excel_mapper.ps1'
$eanScript = Join-Path $repo 'excel_ean.ps1'
$generator = Join-Path $PSScriptRoot 'make_multirow_fixture.ps1'

$Rows = 3
$BatchCount = 5
$CodeCount = $Rows * $BatchCount
$HeaderRow = 1
$FirstDataRow = 2

$work = Join-Path $env:TEMP ('wsa_ean_color_' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Force -Path $work | Out-Null

$failures = New-Object System.Collections.Generic.List[string]
function Assert-True([bool]$Condition, [string]$Message) {
    if ($Condition) { Write-Output "  ok   $Message" }
    else { Write-Output "  FAIL $Message"; $failures.Add($Message) }
}

function Invoke-Child([string]$Script, [hashtable]$Arguments) {
    $lines = & powershell -NoProfile -ExecutionPolicy Bypass -File $Script @Arguments 2>&1
    $code = $LASTEXITCODE
    $text = ($lines | ForEach-Object { [string]$_ }) -join "`n"
    $json = $lines | Where-Object { ([string]$_).TrimStart().StartsWith('{') } | Select-Object -Last 1
    $payload = $null
    if ($json) { try { $payload = [string]$json | ConvertFrom-Json } catch {} }
    return [pscustomobject]@{ Code = $code; Text = $text; Payload = $payload }
}

# 建立文件 C：A 列是表头 + 编码，B 列放标记值用于确认「只染 EAN 列」。
function New-EanWorkbook([string]$Path, [string[]]$Codes) {
    $excel = $null; $wb = $null; $ws = $null
    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $wb = $excel.Workbooks.Add()
        $ws = $wb.Worksheets.Item(1)
        $ws.Name = 'WAL_EAN'
        $header = $ws.Cells.Item($HeaderRow, 1)
        $header.NumberFormat = '@'
        $header.Value2 = 'EAN编码'
        $sideHeader = $ws.Cells.Item($HeaderRow, 2)
        $sideHeader.NumberFormat = '@'
        $sideHeader.Value2 = '备注'
        $row = $FirstDataRow
        foreach ($code in $Codes) {
            $cell = $ws.Cells.Item($row, 1)
            $cell.NumberFormat = '@'
            $cell.Value2 = [string]$code
            $side = $ws.Cells.Item($row, 2)
            $side.NumberFormat = '@'
            $side.Value2 = ('keep-' + ($row - 1))
            $row++
        }
        $wb.SaveAs([System.IO.Path]::GetFullPath($Path), 51)
    } finally {
        if ($cell) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($cell) }
        if ($ws) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ws) }
        if ($wb) { try { $wb.Close($false) } catch {} }
        if ($excel) { try { $excel.Quit() } catch {} }
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
}

# 一次打开读回 A/B 两列的值与填充状态：值用 Value2，填充用 ColorIndex 判空、
# Color 取实际颜色（ColorIndex=-4142 表示未填充，Color 对白底会返回 16777215，
# 不能用来判空）。
function Read-EanSheet([string]$Path, [int]$MaxRow) {
    $excel = $null; $wb = $null; $ws = $null
    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $wb = $excel.Workbooks.Open([System.IO.Path]::GetFullPath($Path), 0, $true)
        $ws = $wb.Worksheets.Item(1)
        $sheet = @{ ValueA = @(); ValueB = @(); ColorA = @(); IndexA = @(); ColorB = @(); IndexB = @() }
        for ($row = 1; $row -le $MaxRow; $row++) {
            $a = $ws.Cells.Item($row, 1)
            $b = $ws.Cells.Item($row, 2)
            try {
                $sheet.ValueA += [string]$a.Value2
                $sheet.ValueB += [string]$b.Value2
                $sheet.IndexA += [long]$a.Interior.ColorIndex
                $sheet.ColorA += [long]$a.Interior.Color
                $sheet.IndexB += [long]$b.Interior.ColorIndex
                $sheet.ColorB += [long]$b.Interior.Color
            } finally {
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($a)
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($b)
            }
        }
        return $sheet
    } finally {
        if ($ws) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ws) }
        if ($wb) { try { $wb.Close($false) } catch {} }
        if ($excel) { try { $excel.Quit() } catch {} }
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
}

function Read-Column([string]$Path, [string]$SheetName, [string]$Letter, [int]$From, [int]$To) {
    $excel = $null; $wb = $null; $ws = $null; $range = $null
    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $wb = $excel.Workbooks.Open([System.IO.Path]::GetFullPath($Path), 0, $true)
        $ws = $wb.Worksheets.Item($SheetName)
        $range = $ws.Range("${Letter}${From}:${Letter}${To}")
        $values = $range.Value2
        $result = @()
        if ($values -is [System.Array]) {
            for ($i = 1; $i -le $values.GetLength(0); $i++) { $result += [string]$values.GetValue($i, 1) }
        } elseif ($null -ne $values) {
            $result += [string]$values
        }
        return ,$result
    } finally {
        if ($range) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($range) }
        if ($ws) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ws) }
        if ($wb) { try { $wb.Close($false) } catch {} }
        if ($excel) { try { $excel.Quit() } catch {} }
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
}

# 改文件 C 的某一格：用来伪造「已用行内容非法」与「最后一条填色行是蓝色」。
function Set-EanCell([string]$Path, [int]$Row, [int]$Column, [string]$Value, [long]$Color) {
    $excel = $null; $wb = $null; $ws = $null; $cell = $null
    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $wb = $excel.Workbooks.Open([System.IO.Path]::GetFullPath($Path))
        $ws = $wb.Worksheets.Item(1)
        $cell = $ws.Cells.Item($Row, $Column)
        if ($null -ne $Value) {
            $cell.NumberFormat = '@'
            $cell.Value2 = [string]$Value
        }
        if ($Color -ge 0) { $cell.Interior.Color = $Color }
        $wb.Save()
    } finally {
        if ($cell) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($cell) }
        if ($ws) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ws) }
        if ($wb) { try { $wb.Close($false) } catch {} }
        if ($excel) { try { $excel.Quit() } catch {} }
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
}

$RED = 255
$YELLOW = 65535
$BLUE = 16711680
$NONE = -4142

try {
    Write-Output "== 准备：$Rows 行夹具 + 基准输出（Product ID 为空，第 7 行起） =="
    $fixture = Join-Path $work 'A_rows.xlsx'
    & $generator -OutputPath $fixture -Rows $Rows | ForEach-Object { Write-Output "   $_" }
    $base = Join-Path $work 'base.xlsx'
    $mapResult = Invoke-Child $mapper @{
        SourcePath = $fixture; TargetPath = $Target; OutputPath = $base
        Profile = 'Mainline'; RowMode = 'Visible'; OutputMode = 'Replace'
    }
    Assert-True ($mapResult.Code -eq 0 -and $mapResult.Payload.success) '基准映射成功（第 7 行起 3 行）'
    Assert-True ([int]$mapResult.Payload.writeStartRow -eq 7) "基准 writeStartRow=7（实际 $($mapResult.Payload.writeStartRow)）"

    $codes = @()
    for ($index = 0; $index -lt $CodeCount; $index++) {
        $codes += ('69{0:D11}' -f (300000000 + $index))
    }
    $eanMain = Join-Path $work 'WAL_EAN_main.xlsx'
    New-EanWorkbook $eanMain $codes

    Write-Output ''
    Write-Output "== 主用例：连续 $BatchCount 批，各 $Rows 条，验证 红→黄→蓝→红→黄 =="
    $expectedColors = @($RED, $YELLOW, $BLUE, $RED, $YELLOW)
    $expectedNames = @('红色', '黄色', '蓝色', '红色', '黄色')
    for ($batch = 1; $batch -le $BatchCount; $batch++) {
        $out = Join-Path $work ("out_$batch.xlsx")
        Copy-Item -LiteralPath $base -Destination $out
        $run = Invoke-Child $eanScript @{
            OutputPath = $out; EanPath = $eanMain; StartRow = 7; RowCount = $Rows
        }
        Assert-True ($run.Code -eq 0 -and $run.Payload.success) "第 $batch 批执行成功"
        Assert-True ([string]$run.Payload.fillColor -eq $expectedNames[$batch - 1]) `
            "第 $batch 批 JSON fillColor = $($expectedNames[$batch - 1])（实际 $($run.Payload.fillColor)）"
        Assert-True ([int]$run.Payload.eanUsed -eq $Rows) "第 $batch 批 eanUsed = $Rows"
        # 1:1 顺序：本批写入的 Product ID 必须就是本批消费的那几条，顺序一致。
        $written = Read-Column $out 'Product Content And Site Exp' 'G' 7 (6 + $Rows)
        $firstExpected = $codes[($batch - 1) * $Rows]
        Assert-True ($written[0] -eq $firstExpected) `
            "第 $batch 批 G7 = $firstExpected（实际 $($written[0])，验证按行顺序 1:1 分配）"
    }

    $sheet = Read-EanSheet $eanMain (1 + $CodeCount + 1)

    Write-Output ''
    Write-Output '== 断言 1：每一批的 3 行同色，且颜色值精确 =='
    for ($batch = 1; $batch -le $BatchCount; $batch++) {
        $okRows = $true
        for ($offset = 0; $offset -lt $Rows; $offset++) {
            # 数据从 Excel 第 2 行开始；数组下标 = 行号 - 1。
            $rowIndex = (($batch - 1) * $Rows) + $offset + 1
            if ($sheet.ColorA[$rowIndex] -ne $expectedColors[$batch - 1]) { $okRows = $false }
        }
        Assert-True $okRows ("第 $batch 批 ${Rows} 行底色均为 " + $expectedColors[$batch - 1] + "（" + $expectedNames[$batch - 1] + "）")
    }

    Write-Output ''
    Write-Output '== 断言 2：相邻批不同色，已填过的批颜色不被后批改写 =='
    $adjacentOk = $true
    $historyOk = $true
    for ($batch = 2; $batch -le $BatchCount; $batch++) {
        $prev = $sheet.ColorA[(($batch - 2) * $Rows) + 1]
        $curr = $sheet.ColorA[(($batch - 1) * $Rows) + 1]
        if ($prev -eq $curr) { $adjacentOk = $false }
    }
    Assert-True $adjacentOk '相邻两批颜色两两不同'
    for ($batch = 1; $batch -le ($BatchCount - 1); $batch++) {
        if ($sheet.ColorA[(($batch - 1) * $Rows) + 1] -ne $expectedColors[$batch - 1]) { $historyOk = $false }
    }
    Assert-True $historyOk '前四批的颜色在后续批次执行后仍未改变'

    Write-Output ''
    Write-Output '== 断言 3：只染 EAN 列，表头与旁列不动 =='
    Assert-True ($sheet.IndexA[0] -eq $NONE) "表头 A1 未被染色（ColorIndex=$($sheet.IndexA[0])）"
    Assert-True ($sheet.IndexB[0] -eq $NONE) '表头 B1 未被染色'
    $sideClean = $true
    for ($row = 1; $row -lt $sheet.IndexB.Count; $row++) {
        if ($sheet.IndexB[$row] -ne $NONE) { $sideClean = $false }
    }
    Assert-True $sideClean 'B 列（备注）全部未被染色，证明只填 EAN 那一格'
    $sideIntact = $true
    for ($row = 0; $row -lt $CodeCount; $row++) {
        if ($sheet.ValueB[$row + 1] -ne ('keep-' + ($row + 1))) { $sideIntact = $false }
    }
    Assert-True $sideIntact 'B 列原有值未被改写'

    Write-Output ''
    Write-Output '== 断言 4：不删除任何行，编码原样留在原位 =='
    $allPresent = $true
    for ($index = 0; $index -lt $CodeCount; $index++) {
        if ($sheet.ValueA[$index + 1] -ne $codes[$index]) { $allPresent = $false }
    }
    Assert-True $allPresent "文件 C 的 $CodeCount 条编码全部仍在原行、原顺序（未删除、未改写）"
    Assert-True ($sheet.ValueA[1 + $CodeCount] -eq '') '已用编码之后的第一行仍为空，没有多写数据'
    Assert-True ($sheet.IndexA[1 + $CodeCount] -eq $NONE) '该空行也未被染色'

    Write-Output ''
    Write-Output '== 断言 5：13 位编码触发「14 characters」提示（现状事实） =='
    $outWarn = Join-Path $work 'out_warn.xlsx'
    Copy-Item -LiteralPath $base -Destination $outWarn
    $warnEan = Join-Path $work 'WAL_EAN_warn.xlsx'
    New-EanWorkbook $warnEan @($codes[0], $codes[1], $codes[2])
    $warnRun = Invoke-Child $eanScript @{
        OutputPath = $outWarn; EanPath = $warnEan; StartRow = 7; RowCount = $Rows
    }
    $warnText = ([string[]]$warnRun.Payload.warnings) -join ' '
    Assert-True ($warnRun.Code -eq 0 -and $warnRun.Payload.success) '13 位编码不会被拒绝'
    Assert-True ($warnText -like '*14 characters*') '同时给出「模板要求 14 characters」的警告'

    Write-Output ''
    Write-Output '== 断言 6：已填色行的内容不参与校验（改成非法值仍能继续分配） =='
    $eanSkip = Join-Path $work 'WAL_EAN_skip.xlsx'
    $skipCodes = @()
    for ($index = 0; $index -lt (2 * $Rows); $index++) { $skipCodes += ('69{0:D11}' -f (400000000 + $index)) }
    New-EanWorkbook $eanSkip $skipCodes
    $skipOut1 = Join-Path $work 'out_skip1.xlsx'
    Copy-Item -LiteralPath $base -Destination $skipOut1
    $skip1 = Invoke-Child $eanScript @{
        OutputPath = $skipOut1; EanPath = $eanSkip; StartRow = 7; RowCount = $Rows
    }
    Assert-True ($skip1.Code -eq 0 -and $skip1.Payload.success) '前置批次成功（前 3 行填红）'
    Set-EanCell $eanSkip 2 1 'NOT-A-CODE' -1
    Assert-True ((Read-EanSheet $eanSkip 4).ValueA[1] -eq 'NOT-A-CODE') '已把第 2 行（已填红）改成非法值'
    $skipOut2 = Join-Path $work 'out_skip2.xlsx'
    Copy-Item -LiteralPath $base -Destination $skipOut2
    $skip2 = Invoke-Child $eanScript @{
        OutputPath = $skipOut2; EanPath = $eanSkip; StartRow = 7; RowCount = $Rows
    }
    Assert-True ($skip2.Code -eq 0 -and $skip2.Payload.success) '已填色行内容非法时，第二批仍能成功（不校验已用行）'
    Assert-True ([string]$skip2.Payload.fillColor -eq '黄色') '第二批仍按红色之后取黄色'
    $skipSheet = Read-EanSheet $eanSkip (1 + 2 * $Rows)
    Assert-True ($skipSheet.ColorA[4] -eq $YELLOW) "第二批从第 5 行（第一个未填色行）开始填黄（实际 $($skipSheet.ColorA[4])）"
    Assert-True ($skipSheet.ValueA[1] -eq 'NOT-A-CODE') '那行非法内容原样保留，未被清洗或改写'

    Write-Output ''
    Write-Output '== 断言 7：下一批颜色取自「最后一条已填色行」，不是按批次计数 =='
    $eanLast = Join-Path $work 'WAL_EAN_last.xlsx'
    $lastCodes = @()
    for ($index = 0; $index -lt (2 * $Rows); $index++) { $lastCodes += ('69{0:D11}' -f (500000000 + $index)) }
    New-EanWorkbook $eanLast $lastCodes
    $lastOut1 = Join-Path $work 'out_last1.xlsx'
    Copy-Item -LiteralPath $base -Destination $lastOut1
    $null = Invoke-Child $eanScript @{
        OutputPath = $lastOut1; EanPath = $eanLast; StartRow = 7; RowCount = $Rows
    }
    # 手工把最后一条已填色行（第 4 行）改成蓝色：若实现是「按已填色批次数推断」，
    # 下一批会得到黄色；若实现是「读最后一条填色行的颜色 +1」，会得到红色。
    Set-EanCell $eanLast ($FirstDataRow + $Rows - 1) 1 $null $BLUE
    $lastOut2 = Join-Path $work 'out_last2.xlsx'
    Copy-Item -LiteralPath $base -Destination $lastOut2
    $lastRun = Invoke-Child $eanScript @{
        OutputPath = $lastOut2; EanPath = $eanLast; StartRow = 7; RowCount = $Rows
    }
    Assert-True ($lastRun.Code -eq 0 -and $lastRun.Payload.success) '改色后仍能执行'
    Assert-True ([string]$lastRun.Payload.fillColor -eq '红色') `
        "最后一条填色行为蓝色 → 下一批取红色（实际 $($lastRun.Payload.fillColor)）"

    Write-Output ''
    Write-Output '== 断言 8：表头名按名称定位，不认列字母 =='
    # 把 EAN 编码整体挪到 B 列、A 列留空，脚本应仍能按表头找到它。
    $eanShift = Join-Path $work 'WAL_EAN_shift.xlsx'
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    try {
        $wb = $excel.Workbooks.Add()
        $ws = $wb.Worksheets.Item(1)
        $ws.Name = 'WAL_EAN'
        $header = $ws.Cells.Item(1, 2)
        $header.Value2 = 'EAN编码'
        for ($index = 0; $index -lt $Rows; $index++) {
            $cell = $ws.Cells.Item(2 + $index, 2)
            $cell.NumberFormat = '@'
            $cell.Value2 = [string]$codes[$index]
        }
        $wb.SaveAs([System.IO.Path]::GetFullPath($eanShift), 51)
    } finally {
        if ($wb) { try { $wb.Close($false) } catch {} }
        try { $excel.Quit() } catch {}
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
    $shiftOut = Join-Path $work 'out_shift.xlsx'
    Copy-Item -LiteralPath $base -Destination $shiftOut
    $shiftRun = Invoke-Child $eanScript @{
        OutputPath = $shiftOut; EanPath = $eanShift; StartRow = 7; RowCount = $Rows
    }
    Assert-True ($shiftRun.Code -eq 0 -and $shiftRun.Payload.success) '表头在 B 列时仍能定位（按名称而非列字母）'
    $shiftSheet = Read-EanSheet $eanShift (1 + $Rows)
    Assert-True ($shiftSheet.IndexA[1] -eq $NONE) 'A 列（无表头）未被误染'
    Assert-True ($shiftSheet.ColorB[1] -eq $RED) "B 列的编码行被填红（实际 $($shiftSheet.ColorB[1])）"
}
finally {
    if (-not $KeepOutput) {
        Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
    } else {
        Write-Output "kept: $work"
    }
}

Write-Output ''
if ($failures.Count -gt 0) {
    Write-Output "FAILED: $($failures.Count) 项断言未通过"
    foreach ($item in $failures) { Write-Output "  - $item" }
    exit 1
}
Write-Output "PASSED: 文件 C 着色语义（$BatchCount 批 × $Rows 行，红→黄→蓝→红→黄）"
exit 0
