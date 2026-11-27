# 黑箱边界测试：只经 excel_mapper.ps1 命令行接口，覆盖全 5 个 profile 的
# 参数边界、文件身份、数据边界、模式矩阵与常量。
#
# 判据：
#   · 负向用例：退出码非 0 + 输出文件不存在 + message 可读（非空、含可读文案）
#   · 正向用例：退出码 0 + success=true + rowsWritten 达到预期
#
# 用法（仓库根目录）：
#   powershell.exe -NoProfile -ExecutionPolicy Bypass -File tests\blackbox_boundary.ps1
# 退出码 0 = 全过，1 = 有失败。

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
$repo = Split-Path $PSScriptRoot -Parent
$mapper = Join-Path $repo 'excel_mapper.ps1'
$work = Join-Path $env:TEMP ('wsa_blackbox_' + [guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory -Path $work)

$script:passed = 0
$script:failed = 0
$script:failures = @()

function Assert-True([bool]$cond, [string]$name, [string]$detail = '') {
    if ($cond) { $script:passed++ } else {
        $script:failed++
        $script:failures += "$name" + $(if ($detail) { " — $detail" } else { '' })
    }
}

function Run-Mapper([string]$source, [string]$target, [string]$output, [string]$profile,
                    [hashtable]$extra = @{}) {
    $args = @(
        '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $mapper,
        '-SourcePath', $source, '-TargetPath', $target, '-OutputPath', $output,
        '-Profile', $profile
    )
    foreach ($key in $extra.Keys) { $args += $key; $args += [string]$extra[$key] }
    # 缺参/非法枚举时子进程把绑定错误写到 stderr；在 Stop 策略下 native 命令的
    # stderr 会变成终止错误。这里局部降为 Continue，并把 stderr 合并后整体捕获。
    $prevEap = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    try {
        # -Width 防止超长 JSON 被控制台宽度折行，否则 ConvertFrom-Json 会拿到半行。
        $all = (& powershell.exe @args 2>&1 | Out-String -Width 100000)
        $code = $LASTEXITCODE
    } finally {
        $ErrorActionPreference = $prevEap
    }
    $json = $null
    # 成功时 stdout 是纯 JSON 一行；失败时 stderr 混入报错文本。先整体解析，
    # 失败则取「第一个 {」到结尾再试（stderr 报错文本里的 { 都出现在 JSON 之后）。
    $trimmed = $all.Trim()
    try { $json = $trimmed | ConvertFrom-Json } catch {
        $startIdx = $trimmed.IndexOf('{')
        if ($startIdx -ge 0) {
            try { $json = $trimmed.Substring($startIdx) | ConvertFrom-Json } catch { $json = $null }
        }
    }
    return @{ Code = $code; Json = $json; Raw = $trimmed }
}

# 每个 profile 一组真实 A/B（A 统一用 A模板02.xls——01 是只有表头的样例、无数据行）
$templates = @{
    Mainline = @{ A = Join-Path $repo '文件\01\A模板02.xls'; B = Join-Path $repo '文件\01\B模板02.xlsx' }
    Req02    = @{ A = Join-Path $repo '文件\02\A模板02.xls'; B = Join-Path $repo '文件\02\B模板.xls' }
    Req03    = @{ A = Join-Path $repo '文件\03\A模板02.xls'; B = Join-Path $repo '文件\03\XPY沃尔玛价格计算.xls' }
    Req04    = @{ A = Join-Path $repo '文件\04\A模板.xls'; B = Join-Path $repo '文件\04\B模板.xlsx' }
    Req05    = @{ A = Join-Path $repo '文件\05\模板A.xls'; B = Join-Path $repo '文件\05\模板B.xlsx' }
}

# 每 profile 一套能跑通的最小常量参数
# 注意：空字符串常量会被 PowerShell 当「缺参数」报 MissingArgument，故用
# Base64 编码的空 JSON 对象「{}」（= e30=）占位，等价于「无常量」。
$constants = @{
    Mainline = @{}
    Req02    = @{}
    Req03    = @{}
    Req04    = @{ '-Req04UnitConstantsBase64' = 'e30=' }
    Req05    = @{ '-ShippingTemplateId' = '202609999003334741'; '-FulfillmentCenterId' = '10003242131'; '-ActionType' = 'Add' }
}

Write-Output "==== 1. 参数边界（不依赖具体 profile） ===="

# 1.1 缺必填参数
$t = $templates.Mainline
$out = Join-Path $work 'no-source.xlsx'
$r = Run-Mapper '' $t.B $out 'Mainline'
Assert-True ($r.Code -ne 0) '缺 SourcePath 应失败'
Assert-True (-not (Test-Path -LiteralPath $out)) '缺 SourcePath 不应产生输出'

$r = Run-Mapper $t.A '' $out 'Mainline'
Assert-True ($r.Code -ne 0) '缺 TargetPath 应失败'

$r = Run-Mapper $t.A $t.B '' 'Mainline'
Assert-True ($r.Code -ne 0) '缺 OutputPath 应失败'

# 1.2 非法枚举值（ValidateSet 拒绝）
$r = Run-Mapper $t.A $t.B $out 'NoSuchProfile'
Assert-True ($r.Code -ne 0) '非法 -Profile 应失败'
$r = Run-Mapper $t.A $t.B $out 'Mainline' @{ '-RowMode' = 'Bogus' }
Assert-True ($r.Code -ne 0) '非法 -RowMode 应失败'
$r = Run-Mapper $t.A $t.B $out 'Mainline' @{ '-OutputMode' = 'Bogus' }
Assert-True ($r.Code -ne 0) '非法 -OutputMode 应失败'

# 1.3 源路径不存在 / 是文件夹
$out2 = Join-Path $work 'no-srcfile.xlsx'
$r = Run-Mapper (Join-Path $work '不存在.xls') $t.B $out2 'Mainline'
Assert-True ($r.Code -ne 0) '源文件不存在应失败'
Assert-True (-not (Test-Path -LiteralPath $out2)) '源文件不存在不应产生输出'
$r = Run-Mapper $work $t.B $out2 'Mainline'
Assert-True ($r.Code -ne 0) '源路径是文件夹应失败'

# 1.4 输出覆盖 A 或 B
$out3 = Join-Path $work 'cover-a.xlsx'
$r = Run-Mapper $t.A $t.B $t.A 'Mainline'
Assert-True ($r.Code -ne 0) '输出覆盖文件 A 应失败'
$r = Run-Mapper $t.A $t.B $t.B 'Mainline'
Assert-True ($r.Code -ne 0) '输出覆盖文件 B 应失败'

Write-Output "==== 2. 文件身份边界 ===="

# 2.1 空文件（无数据行）
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false; $excel.DisplayAlerts = $false
$emptySrc = Join-Path $work 'empty-source.xlsx'
$wb = $excel.Workbooks.Add()
$wb.Worksheets.Item(1).Range('A1').Value2 = 'SKU'
$wb.SaveAs($emptySrc, 51); $wb.Close($false)
$excel.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)

$r = Run-Mapper $emptySrc $t.B (Join-Path $work 'empty-out.xlsx') 'Mainline'
# 空源是「正向但 0 行」：映射器应成功、rowsWritten=0（既有契约）
Assert-True ($r.Code -eq 0 -and $r.Json.success -eq $true) '空源应成功（0 行）'
Assert-True ($r.Json.rowsWritten -eq 0) '空源 rowsWritten 应为 0'

# 2.2 Req04 缺关键工作表（用空源冒充）
$r = Run-Mapper $emptySrc $templates.Req04.B (Join-Path $work 'req04-nosheet.xlsx') 'Req04'
Assert-True ($r.Code -ne 0) 'Req04 源缺工作表应失败'
Assert-True ($r.Raw -match '工作表|缺少') 'Req04 缺工作表错误应可读'

Write-Output "==== 3. 数据边界（重复 SKU / 空 SKU / 特殊字符） ===="

# 3.1 重复 SKU：重复检测只存在于 Req04（Get-Req04SourceRows），主线/Req02/Req03
#     的读取路径不做去重。这里用 Req04 A 模板，在「导入 单位转换」表第 2/3 行
#     写相同 SKU（列 A），触发 fail-closed。用 All 模式，避免隐藏行被跳过。
$dupSrc = Join-Path $work 'dup-sku.xlsx'
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false; $excel.DisplayAlerts = $false
$wb = $excel.Workbooks.Open($templates.Req04.A, 0, $false)
$s = $wb.Worksheets.Item('导入 单位转换')
# 取消第 3 行隐藏并改成与第 2 行相同的 SKU（列 A），制造同表重复
$s.Rows.Item(3).Hidden = $false
$v2 = $s.Cells(2, 1).Value2
$s.Cells(3, 1).Value2 = $v2
$wb.SaveAs($dupSrc, 51); $wb.Close($false)
$excel.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
$r = Run-Mapper $dupSrc $templates.Req04.B (Join-Path $work 'dup-out.xlsx') 'Req04' @{ '-RowMode' = 'All'; '-Req04UnitConstantsBase64' = 'e30=' }
Assert-True ($r.Code -ne 0) '重复 SKU 应 fail-closed 失败'
Assert-True ($r.Raw -match '重复|SKU') '重复 SKU 错误应可读'

Write-Output "==== 4. 模式矩阵（RowMode × OutputMode=Replace） ===="

# 只测 Replace：AppendExisting 需要前置输出文件（既有契约），放在第 6 节单独测。
# 每个用例间加短暂停顿，避免连续起 Excel 实例导致 COM 状态污染（Req05 的
# PasteSpecial 格式粘贴对此敏感，连续跑会偶发「不能取得类 Range 的 PasteSpecial 属性」）。
foreach ($profile in @('Mainline', 'Req02', 'Req03', 'Req04', 'Req05')) {
    $t = $templates.$profile
    $const = $constants.$profile
    foreach ($rowMode in @('Visible', 'All')) {
        $out = Join-Path $work "matrix-$profile-$rowMode$($t.B.Substring($t.B.LastIndexOf('.')))"
        $extra = @{ '-RowMode' = $rowMode; '-OutputMode' = 'Replace' }
        foreach ($k in $const.Keys) { $extra[$k] = $const[$k] }
        $r = Run-Mapper $t.A $t.B $out $profile $extra
        $name = "$profile $rowMode + Replace"
        Assert-True ($r.Code -eq 0 -and $r.Json.success -eq $true) "$name 应跑通" $r.Raw
        Assert-True ($r.Json.rowsWritten -gt 0) "$name 应写入 >0 行" $r.Raw
        Start-Sleep -Milliseconds 600
    }
}

Write-Output "==== 5. 常量边界 ===="

# 5.1 Mainline 非法 Base64 JSON
$r = Run-Mapper $templates.Mainline.A $templates.Mainline.B (Join-Path $work 'bad-mainline-const.xlsx') 'Mainline' @{ '-MainlineConstantsBase64' = 'not-json' }
Assert-True ($r.Code -ne 0) 'Mainline 非法常量 JSON 应失败'

# 5.2 Req04 非法 Unit 常量 JSON
$r = Run-Mapper $templates.Req04.A $templates.Req04.B (Join-Path $work 'bad-req04-const.xlsx') 'Req04' @{ '-Req04UnitConstantsBase64' = 'not-json' }
Assert-True ($r.Code -ne 0) 'Req04 非法常量 JSON 应失败'

# 5.3 Req05 三项参数为空：映射器不强制（GUI 层才校验），空值应仍能跑通（写入空单元格）
$r = Run-Mapper $templates.Req05.A $templates.Req05.B (Join-Path $work 'req05-noparams.xlsx') 'Req05'
Assert-True ($r.Code -eq 0 -and $r.Json.success -eq $true) 'Req05 空参数应仍能跑通（映射器不强制）' $r.Raw

# 5.4 Req05 B 不是 .xlsx（用 .xls 冒充）
$r = Run-Mapper $templates.Req05.A $templates.Req03.B (Join-Path $work 'req05-badB.xlsx') 'Req05' @{ '-ShippingTemplateId' = 'x'; '-FulfillmentCenterId' = 'y'; '-ActionType' = 'z' }
Assert-True ($r.Code -ne 0) 'Req05 B 非 .xlsx 应失败'

Write-Output "==== 6. 幂等 / 追加起点 ===="

# 6.1 Replace 后 AppendExisting 起点应为末行+1（先 Replace 生成基准，再 Append）
$outBase = Join-Path $work 'req02-base.xlsx'
$r1 = Run-Mapper $templates.Req02.A $templates.Req02.B $outBase 'Req02' @{ '-RowMode' = 'Visible'; '-OutputMode' = 'Replace' }
Assert-True ($r1.Code -eq 0) 'Req02 Replace 应成功'
$r2 = Run-Mapper $templates.Req02.A $templates.Req02.B $outBase 'Req02' @{ '-RowMode' = 'Visible'; '-OutputMode' = 'AppendExisting' }
Assert-True ($r2.Code -eq 0) 'Req02 AppendExisting 应成功'
Assert-True ($r2.Json.existingLastRow -gt 0 -and $r2.Json.writeStartRow -eq ($r2.Json.existingLastRow + 1)) 'Req02 AppendExisting 应按末行+1 追加' $r2.Raw

Write-Output ""
Write-Output ("=" * 70)
Write-Output "黑箱边界测试：$($script:passed)/$($script:passed + $script:failed) 项通过"
if ($script:failed -gt 0) {
    Write-Output "失败项："
    foreach ($f in $script:failures) { Write-Output "  - $f" }
}
Write-Output ("=" * 70)
Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
if ($script:failed -gt 0) { exit 1 } else { exit 0 }
