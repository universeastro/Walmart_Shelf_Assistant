param(
    [int]$Rows = 5,
    [int]$Extra = 2,
    [string]$Target,
    [switch]$KeepOutput
)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)

# Black-box verification of excel_ean.ps1 (step 4 of the chain):
#   1. a normal batch consumes exactly N codes, writes them as text, and marks
#      the consumed rows in file C with the current theme fill color (red);
#   2. the surplus codes stay (unfilled), in order, and no backup folder exists;
#   3. an undersized file C fails with the required message and writes nothing;
#   4. a Product ID that already has a value is refused, not overwritten;
#   5. a second batch fills with the NEXT color (yellow), so adjacent batches
#      never share a color, and already-filled rows are skipped.
#
# Every assertion is made against real Excel COM output, not against the
# script's own JSON alone.

if (-not $Target) { $Target = Join-Path (Split-Path $PSScriptRoot -Parent) '文件\01\B模板01.xlsx' }

$repo = Split-Path $PSScriptRoot -Parent
$mapper = Join-Path $repo 'excel_mapper.ps1'
$eanScript = Join-Path $repo 'excel_ean.ps1'
$generator = Join-Path $PSScriptRoot 'make_multirow_fixture.ps1'

$work = Join-Path $env:TEMP ('wsa_ean_' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Force -Path $work | Out-Null
# T118：不再落任何磁盘备份。文件 C 就在 $work 下，脚本若还备份会在这里建
# 「EAN备份」目录 —— 全程断言它不存在。
$backupDir = Join-Path $work 'EAN备份'

$failures = New-Object System.Collections.Generic.List[string]
function Assert-True([bool]$Condition, [string]$Message) {
    if ($Condition) { Write-Output "  ok   $Message" }
    else { Write-Output "  FAIL $Message"; $failures.Add($Message) }
}

function New-EanWorkbook([string]$Path, [string[]]$Codes) {
    $excel = $null; $wb = $null; $ws = $null; $cell = $null
    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $wb = $excel.Workbooks.Add()
        $ws = $wb.Worksheets.Item(1)
        $ws.Name = 'WAL_EAN'
        $header = $ws.Cells.Item(1, 1)
        $header.NumberFormat = '@'
        $header.Value2 = 'EAN编码'
        $row = 2
        foreach ($code in $Codes) {
            $cell = $ws.Cells.Item($row, 1)
            $cell.NumberFormat = '@'
            $cell.Value2 = [string]$code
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

function Invoke-Child([string]$Script, [hashtable]$Arguments) {
    $lines = & powershell -NoProfile -ExecutionPolicy Bypass -File $Script @Arguments 2>&1
    $code = $LASTEXITCODE
    $text = ($lines | ForEach-Object { [string]$_ }) -join "`n"
    $json = $lines | Where-Object { ([string]$_).TrimStart().StartsWith('{') } | Select-Object -Last 1
    $payload = $null
    if ($json) { try { $payload = [string]$json | ConvertFrom-Json } catch {} }
    return [pscustomobject]@{ Code = $code; Text = $text; Payload = $payload }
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
        # Comma-array: a one-element result would otherwise unroll into a
        # plain string and the caller's [0] would return its first character.
        return ,$result
    } finally {
        if ($range) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($range) }
        if ($ws) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ws) }
        if ($wb) { try { $wb.Close($false) } catch {} }
        if ($excel) { try { $excel.Quit() } catch {} }
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
}

function Get-LastRow([string]$Path, [string]$SheetName, [string]$Letter) {
    $excel = $null; $wb = $null; $ws = $null; $cell = $null
    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $wb = $excel.Workbooks.Open([System.IO.Path]::GetFullPath($Path), 0, $true)
        $ws = $wb.Worksheets.Item($SheetName)
        $cell = $ws.Cells.Item($ws.Rows.Count, $Letter).End(-4162)
        return [int]$cell.Row
    } finally {
        if ($cell) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($cell) }
        if ($ws) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ws) }
        if ($wb) { try { $wb.Close($false) } catch {} }
        if ($excel) { try { $excel.Quit() } catch {} }
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
}

function Read-FillColor([string]$Path, [string]$SheetName, [int]$Row, [int]$Column) {
    # 返回该单元格的 Interior.Color；未填充返回 0（用 ColorIndex=-4142 判定）。
    $excel = $null; $wb = $null; $ws = $null; $cell = $null
    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $wb = $excel.Workbooks.Open([System.IO.Path]::GetFullPath($Path), 0, $true)
        $ws = $wb.Worksheets.Item($SheetName)
        $cell = $ws.Cells.Item($Row, $Column)
        if ([long]$cell.Interior.ColorIndex -eq -4142) { return 0 }
        return [long]$cell.Interior.Color
    } finally {
        if ($cell) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($cell) }
        if ($ws) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ws) }
        if ($wb) { try { $wb.Close($false) } catch {} }
        if ($excel) { try { $excel.Quit() } catch {} }
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
}

function Set-TargetCell([string]$Path, [string]$SheetName, [string]$Address, [string]$Formula = '', [bool]$Merge = $false) {
    # 给输出文件的目标区域制造「公式」或「合并单元格」，用于验证第④步的保护性拒绝。
    $excel = $null; $wb = $null; $ws = $null; $range = $null
    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        # 上一步映射器的 Excel 实例可能要过几秒才真正退出，文件短暂被锁；
        # 这时 Open 会拿到只读工作簿，改格式/合并都会失败。重试到可写为止。
        for ($attempt = 0; $attempt -lt 6; $attempt++) {
            $wb = $excel.Workbooks.Open([System.IO.Path]::GetFullPath($Path), 0, $false)
            if (-not $wb.ReadOnly) { break }
            $wb.Close($false)
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb)
            $wb = $null
            Start-Sleep -Milliseconds 500
        }
        if ($null -eq $wb -or $wb.ReadOnly) { throw "测试文件仍被占用：$Path" }
        $ws = $wb.Worksheets.Item($SheetName)
        $range = $ws.Range($Address)
        if ($Formula) {
            # 目标列通常是文本格式（@），直接赋 '=...' 会被 Excel 当文本存起来，
            # 必须先改成常规格式，公式才会生效。本机 Excel 上 `NumberFormat`
            # 的 setter 会抛「不能设置类 Range 的 NumberFormat 属性」，
            # 用 NumberFormatLocal 才可靠（与映射器写格式的口径一致）。
            $range.NumberFormatLocal = 'G/通用格式'
            $range.Formula = $Formula
        }
        if ($Merge) { $range.Merge() }
        $wb.Save()
    } finally {
        if ($range) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($range) }
        if ($ws) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ws) }
        if ($wb) { try { $wb.Close($false) } catch {} }
        if ($excel) { try { $excel.Quit() } catch {} }
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
}

$codes = @()
for ($index = 0; $index -lt ($Rows + $Extra); $index++) {
    $codes += ('69{0:D11}' -f (100000000 + $index))
}

try {
    Write-Output "== case A: rows=$Rows extra=$Extra =="
    $fixture = Join-Path $work 'A_ean.xlsx'
    & $generator -OutputPath $fixture -Rows $Rows | ForEach-Object { Write-Output "   $_" }

    $outputA = Join-Path $work 'out_A.xlsx'
    $mapResult = Invoke-Child $mapper @{
        SourcePath = $fixture; TargetPath = $Target; OutputPath = $outputA
        Profile = 'Mainline'; RowMode = 'Visible'; OutputMode = 'Replace'
    }
    Assert-True ($mapResult.Code -eq 0 -and $mapResult.Payload.success) 'step 1 mapping succeeds'
    Assert-True ([int]$mapResult.Payload.writeStartRow -eq 7) "step 1 reports writeStartRow=7 (got $($mapResult.Payload.writeStartRow))"
    Assert-True ([int]$mapResult.Payload.rowsWritten -eq $Rows) "step 1 reports rowsWritten=$Rows (got $($mapResult.Payload.rowsWritten))"

    $eanA = Join-Path $work 'WAL_EAN_A.xlsx'
    New-EanWorkbook $eanA $codes

    $eanResult = Invoke-Child $eanScript @{
        OutputPath = $outputA; EanPath = $eanA; StartRow = 7; RowCount = $Rows
    }
    Assert-True ($eanResult.Code -eq 0) "excel_ean.ps1 exits 0 (got $($eanResult.Code))"
    Assert-True ($eanResult.Payload -and $eanResult.Payload.success) 'JSON reports success'
    Assert-True ([int]$eanResult.Payload.eanUsed -eq $Rows) "eanUsed=$Rows"
    Assert-True ([int]$eanResult.Payload.eanRemaining -eq $Extra) "eanRemaining=$Extra"
    Assert-True ([string]$eanResult.Payload.targetColumn -eq 'G') "target column resolved by header to G (got $($eanResult.Payload.targetColumn))"

    $written = Read-Column $outputA 'Product Content And Site Exp' 'G' 7 (6 + $Rows)
    $expected = $codes[0..($Rows - 1)]
    $match = $true
    for ($index = 0; $index -lt $Rows; $index++) {
        if ($written[$index] -ne $expected[$index]) { $match = $false }
    }
    Assert-True $match "Product ID G7:G$(6 + $Rows) holds the first $Rows codes as text"
    Assert-True ((Read-Column $outputA 'Product Content And Site Exp' 'G' 4 4)[0] -eq 'Product ID') 'header G4 is untouched'

    # 不再删除：文件 C 保留全部行，前 N 行被填红、剩余行未填充。
    $filledColor = Read-FillColor $eanA 'WAL_EAN' 2 1
    Assert-True ($filledColor -eq 255) "first consumed row filled red (got $filledColor)"
    $filledLast = Read-FillColor $eanA 'WAL_EAN' (1 + $Rows) 1
    Assert-True ($filledLast -eq 255) "last consumed row filled red (got $filledLast)"
    $unfilled = Read-FillColor $eanA 'WAL_EAN' (2 + $Rows) 1
    Assert-True ($unfilled -eq 0) "first surplus row stays unfilled (got $unfilled)"
    $surplus = Read-Column $eanA 'WAL_EAN' 'A' (2 + $Rows) (1 + $Rows + $Extra)
    $orderOk = $true
    for ($index = 0; $index -lt $Extra; $index++) {
        if ($surplus[$index] -ne $codes[$Rows + $index]) { $orderOk = $false }
    }
    Assert-True $orderOk 'the surplus codes stay in their original order'

    $backups = @(Get-ChildItem -LiteralPath $backupDir -Filter '*.xlsx' -ErrorAction SilentlyContinue)
    Assert-True (-not (Test-Path -LiteralPath $backupDir)) "no EAN备份 folder is created (found $($backups.Count) file(s))"

    Write-Output '== case B: file C is short by one =='
    $outputB = Join-Path $work 'out_B.xlsx'
    $null = Invoke-Child $mapper @{
        SourcePath = $fixture; TargetPath = $Target; OutputPath = $outputB
        Profile = 'Mainline'; RowMode = 'Visible'; OutputMode = 'Replace'
    }
    $eanB = Join-Path $work 'WAL_EAN_B.xlsx'
    New-EanWorkbook $eanB $codes[0..($Rows - 2)]
    $shortResult = Invoke-Child $eanScript @{
        OutputPath = $outputB; EanPath = $eanB; StartRow = 7; RowCount = $Rows
    }
    Assert-True ($shortResult.Code -eq 1) 'a short file C exits 1'
    Assert-True ([string]$shortResult.Payload.errorCode -eq 'EAN_INSUFFICIENT') 'errorCode=EAN_INSUFFICIENT'
    Assert-True ([string]$shortResult.Payload.message -eq '匹配商品上架模板EAN不足，请更新EAN编码文件。') 'message is the required sentence'
    $untouched = Read-Column $outputB 'Product Content And Site Exp' 'G' 7 (6 + $Rows)
    Assert-True (@($untouched | Where-Object { $_ -ne '' }).Count -eq 0) 'no Product ID is written when file C is short'
    Assert-True ((Read-FillColor $eanB 'WAL_EAN' 2 1) -eq 0) 'file C is not filled when the batch is refused'
    Assert-True (-not (Test-Path -LiteralPath $backupDir)) 'no EAN备份 folder appears for a refused batch'

    Write-Output '== case C: Product ID already filled =='
    $eanC = Join-Path $work 'WAL_EAN_C.xlsx'
    New-EanWorkbook $eanC $codes[0..($Rows - 1)]
    $occupied = Invoke-Child $eanScript @{
        OutputPath = $outputA; EanPath = $eanC; StartRow = 7; RowCount = $Rows
    }
    Assert-True ($occupied.Code -eq 1) 'a filled Product ID range exits 1'
    Assert-True ([string]$occupied.Payload.message -like '*已有值*') 'the error names the already-filled row'
    $stillThere = Read-Column $outputA 'Product Content And Site Exp' 'G' 7 (6 + $Rows)
    Assert-True ($stillThere[0] -eq $codes[0]) 'the existing Product ID is not overwritten'
    Assert-True ((Read-FillColor $eanC 'WAL_EAN' 2 1) -eq 0) 'file C is not filled when the target is occupied'

    Write-Output '== case D: an older batch in the same output keeps its own Product IDs =='
    # Simulates a second run appended to the same output: step 4 must fill only
    # the batch reported by step 1, never the rows already below it.
    $outputD = Join-Path $work 'out_D.xlsx'
    $null = Invoke-Child $mapper @{
        SourcePath = $fixture; TargetPath = $Target; OutputPath = $outputD
        Profile = 'Mainline'; RowMode = 'Visible'; OutputMode = 'Replace'
    }
    $append = Invoke-Child $mapper @{
        SourcePath = $fixture; TargetPath = $Target; OutputPath = $outputD
        Profile = 'Mainline'; RowMode = 'Visible'; OutputMode = 'AppendExisting'
    }
    Assert-True ($append.Code -eq 0 -and $append.Payload.success) 'a second batch is appended to the same output'
    Assert-True ([int]$append.Payload.writeStartRow -eq (7 + $Rows)) "the second batch starts at row $(7 + $Rows)"
    $eanD = Join-Path $work 'WAL_EAN_D.xlsx'
    New-EanWorkbook $eanD $codes[0..($Rows - 1)]
    $scoped = Invoke-Child $eanScript @{
        OutputPath = $outputD; EanPath = $eanD; StartRow = 7; RowCount = $Rows
    }
    Assert-True ($scoped.Code -eq 0 -and $scoped.Payload.success) 'step 4 succeeds on the first batch'
    $firstBatch = Read-Column $outputD 'Product Content And Site Exp' 'G' 7 (6 + $Rows)
    Assert-True ($firstBatch[0] -eq $codes[0]) 'the first batch received the first code'
    $secondBatch = Read-Column $outputD 'Product Content And Site Exp' 'G' (7 + $Rows) (6 + 2 * $Rows)
    Assert-True (@($secondBatch | Where-Object { $_ -ne '' }).Count -eq 0) 'the second batch keeps empty Product IDs'
    $secondSku = Read-Column $outputD 'Product Content And Site Exp' 'D' (7 + $Rows) (7 + $Rows)
    Assert-True ($secondSku[0] -ne '') 'the second batch rows are still intact'

    Write-Output '== case E: a second batch fills the NEXT color (adjacent batches differ) =='
    # 同一份文件 C 连续跑两批：第一批红、第二批黄；已填色的行被跳过，从第一个
    # 未填色行继续取。
    $outputE1 = Join-Path $work 'out_E1.xlsx'
    $outputE2 = Join-Path $work 'out_E2.xlsx'
    $null = Invoke-Child $mapper @{
        SourcePath = $fixture; TargetPath = $Target; OutputPath = $outputE1
        Profile = 'Mainline'; RowMode = 'Visible'; OutputMode = 'Replace'
    }
    $null = Invoke-Child $mapper @{
        SourcePath = $fixture; TargetPath = $Target; OutputPath = $outputE2
        Profile = 'Mainline'; RowMode = 'Visible'; OutputMode = 'Replace'
    }
    $eanE = Join-Path $work 'WAL_EAN_E.xlsx'
    # 两批各 $Rows 条，需至少 2*$Rows 条编码。
    $eanECodes = @()
    for ($index = 0; $index -lt (2 * $Rows); $index++) {
        $eanECodes += ('69{0:D11}' -f (200000000 + $index))
    }
    New-EanWorkbook $eanE $eanECodes
    $batch1 = Invoke-Child $eanScript @{
        OutputPath = $outputE1; EanPath = $eanE; StartRow = 7; RowCount = $Rows
    }
    Assert-True ($batch1.Code -eq 0 -and $batch1.Payload.success) 'first batch succeeds'
    Assert-True ([string]$batch1.Payload.fillColor -eq '红色') "first batch color is 红色 (got $($batch1.Payload.fillColor))"
    $batch2 = Invoke-Child $eanScript @{
        OutputPath = $outputE2; EanPath = $eanE; StartRow = 7; RowCount = $Rows
    }
    Assert-True ($batch2.Code -eq 0 -and $batch2.Payload.success) 'second batch succeeds'
    Assert-True ([string]$batch2.Payload.fillColor -eq '黄色') "second batch color is 黄色 (got $($batch2.Payload.fillColor))"
    $row1Color = Read-FillColor $eanE 'WAL_EAN' 2 1
    $rowNextColor = Read-FillColor $eanE 'WAL_EAN' (2 + $Rows) 1
    Assert-True ($row1Color -eq 255) "first batch rows stay red (got $row1Color)"
    Assert-True ($rowNextColor -eq 65535) "second batch rows are yellow, adjacent batches differ (got $rowNextColor)"

    Write-Output '== case F: Product ID 区间含公式时拒绝写入 =='
    # 公式求值为空字符串时，「已有值」检查放行；若没有公式/合并保护，本步会覆盖
    # 模板里的公式。保护必须在前三步产物上原地生效，且不消耗文件 C。
    $outputF = Join-Path $work 'out_F.xlsx'
    $null = Invoke-Child $mapper @{
        SourcePath = $fixture; TargetPath = $Target; OutputPath = $outputF
        Profile = 'Mainline'; RowMode = 'Visible'; OutputMode = 'Replace'
    }
    Set-TargetCell $outputF 'Product Content And Site Exp' 'G7' -Formula '=""'
    $eanF = Join-Path $work 'WAL_EAN_F.xlsx'
    New-EanWorkbook $eanF $codes[0..($Rows - 1)]
    $guardedFormula = Invoke-Child $eanScript @{
        OutputPath = $outputF; EanPath = $eanF; StartRow = 7; RowCount = $Rows
    }
    Assert-True ($guardedFormula.Code -eq 1) 'a formula in the Product ID range exits 1'
    Assert-True ([string]$guardedFormula.Payload.message -like '*公式或合并单元格*') 'the guard explains formula/merged cells'
    Assert-True ((Read-FillColor $eanF 'WAL_EAN' 2 1) -eq 0) 'file C is not filled when the formula guard refuses'

    Write-Output '== case G: Product ID 区间含合并单元格时拒绝写入 =='
    $outputG = Join-Path $work 'out_G.xlsx'
    $null = Invoke-Child $mapper @{
        SourcePath = $fixture; TargetPath = $Target; OutputPath = $outputG
        Profile = 'Mainline'; RowMode = 'Visible'; OutputMode = 'Replace'
    }
    Set-TargetCell $outputG 'Product Content And Site Exp' 'G7:G8' -Merge $true
    $eanG = Join-Path $work 'WAL_EAN_G.xlsx'
    New-EanWorkbook $eanG $codes[0..($Rows - 1)]
    $guardedMerge = Invoke-Child $eanScript @{
        OutputPath = $outputG; EanPath = $eanG; StartRow = 7; RowCount = $Rows
    }
    Assert-True ($guardedMerge.Code -eq 1) 'a merged Product ID range exits 1'
    Assert-True ([string]$guardedMerge.Payload.message -like '*公式或合并单元格*') 'the guard explains merged cells'
    Assert-True ((Read-FillColor $eanG 'WAL_EAN' 2 1) -eq 0) 'file C is not filled when the merge guard refuses'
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
    Write-Output "FAILED: $($failures.Count) assertion(s)"
    exit 1
}
Write-Output "PASSED: excel_ean.ps1 ($Rows rows, $Extra surplus)"
exit 0
