# Excel COM 测试会话助手（tests 下的 verify / probe / fixture 脚本共用）
#
# # 背景（T162）
# 这些测试脚本用 PowerShell 直连 Excel COM 造夹具、校验结果。原先写法是
# `New-Object -ComObject Excel.Application` + 末尾 `$excel.Quit()`：
#   · 脚本作用域里还留着 Worksheet / Range / Workbook 的 RCW；
#   · 循环里链式 `$ws.Cells.Item($r, $c).Value2` 每次都会产生一个临时 RCW；
#   · Quit() 之后这些 RCW 才在 GC 终结器里 Release，此时 Excel 正在退出，
#     对已断开的 COM 对象释放会把 EXCEL.EXE 搞崩（事件日志里是
#     combase.dll 0xc0000005 / ntdll.dll 0xc0000409 / VBE7.DLL_unloaded）；
#   · Office 崩溃恢复随后自动拉起一个无参数、停在「开始屏幕」的 EXCEL.EXE。
#
# 实测（2026-12-17，本机）：
#   · 只要 Quit() 之前还持有已 Close 的 Workbook/Worksheet 引用，即便随后
#     ReleaseComObject(Application) + GC，EXCEL.EXE 也会滞留十几秒后崩溃；
#   · 显式释放子对象（或先清空脚本作用域的 COM 引用）再 Quit → 0 崩溃。
#   · Close() 之后已无法通过 .Application 判断对象归属，所以按「脚本作用域里的
#     COM 引用一律清空」处理（这些测试脚本只操作 Excel COM）。
#
# # 约定
#   · 只用 New-TestExcel 创建实例，只用 Stop-TestExcel 结束实例；
#   · Release-TestComObject 替代裸 [Marshal]::ReleaseComObject（$null 安全）；
#   · Stop-TestExcel 步骤：
#       1) 清空调用者（脚本）作用域里所有 COM 引用（含已 Close 的对象、数组元素）；
#       2) 不保存地关闭仍打开的工作簿（防 Quit 弹确认/挂起）；
#       3) Excel 存活时 GC 两次（链式临时 RCW 在此安全释放）；
#       4) 最后 Quit + FinalReleaseComObject(Application) + GC。

function Release-TestComObject {
    param($Object)
    if ($null -eq $Object) { return }
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Object) } catch {}
}

function New-TestExcel {
    $excel = New-Object -ComObject Excel.Application
    try { $excel.Visible = $false } catch {}
    try { $excel.DisplayAlerts = $false } catch {}
    return $excel
}

function Stop-TestExcel {
    param($Excel)
    if ($null -eq $Excel) { return }

    # 1) 松手：调用者（脚本）作用域里的 COM 引用全部置空。
    #    Scope 1 = 调用 Stop-TestExcel 的脚本作用域（函数内直接取，避免嵌套作用域歧义）。
    foreach ($var in @(Get-Variable -Scope 1)) {
        try {
            $value = $var.Value
            if ($null -eq $value) { continue }
            if ([System.Runtime.InteropServices.Marshal]::IsComObject($value)) {
                $var.Value = $null
                continue
            }
            # 数组里可能装着 workbook / worksheet 引用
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
    # 清掉清理循环自己留下的最后一个 COM 引用，防止它在 GC 阶段仍被根住
    $value = $null
    $element = $null

    # 2) 关闭尚未关闭的工作簿（不保存），避免 Quit 时弹保存确认或挂住
    try { $Excel.DisplayAlerts = $false } catch {}
    try {
        for ($i = [int]$Excel.Workbooks.Count; $i -ge 1; $i--) {
            $book = $null
            try {
                $book = $Excel.Workbooks.Item($i)
                $book.Close($false)
            } catch {}
            finally { if ($book) { Release-TestComObject $book } }
        }
    } catch {}
    $book = $null

    # 3) 在 Excel 还活着时把 RCW（含链式临时对象）全部 GC 释放
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()

    # 4) 最后才 Quit + 释放 Application
    try { $Excel.Quit() } catch {}
    try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($Excel) } catch {}
    $Excel = $null
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
