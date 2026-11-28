param(
    [Parameter(Mandatory = $true)][string[]]$Path,
    [switch]$Quiet
)

# PowerShell 侧静态检查（PowerShell 5.1 + PSScriptAnalyzer 缺失时也能跑）。
# 用 Parser::ParseFile 拿到 AST，查三类问题：
#   1. 定义了但全文件从未被调用的函数；
#   2. 函数内「赋值过、却从未被读取」的变量（死变量）；
#   3. 「读取过、但全文件从未赋值」的变量 —— 拼写笔误的典型症状
#      （PS 5.1 对未定义变量默认取 $null，不会报错，只会让 SaveAs($null) 静默走偏）。
#
# 只读分析，不修改任何文件。
# 退出码：0 = 未发现问题；1 = 发现问题；2 = 有文件解析失败。
#
# 用法：
#   powershell -NoProfile -ExecutionPolicy Bypass -File tests/ps_static_check.ps1 `
#       -Path excel_mapper.ps1,excel_ean.ps1

$ErrorActionPreference = 'Stop'

# `powershell -File` 会把逗号原样当成字符串的一部分（"a.ps1,b.ps1" 是一整个参数），
# 这里统一拆开，让命令行与脚本内调用两种写法都能用。
$Path = @(
    $Path |
        ForEach-Object { $_ -split ',' } |
        ForEach-Object { $_.Trim() } |
        Where-Object { $_ }
)

$automatic = @(
    '_', 'PSItem', 'args', 'input', 'this', 'PSHOME', 'PSScriptRoot', 'PSCommandPath',
    'PSCmdlet', 'MyInvocation', 'LASTEXITCODE', 'Error', 'Matches', 'null', 'true', 'false',
    'PID', 'PWD', 'HOME', 'Host', 'ExecutionContext', 'StackTrace', 'PSVersionTable',
    'OFS', 'ShellId', 'ErrorActionPreference', 'WarningPreference', 'VerbosePreference',
    'DebugPreference', 'InformationPreference', 'ProgressPreference', 'ConfirmPreference',
    'OutputEncoding', 'PSDefaultParameterValues', 'env', 'function', 'foreach', 'switch'
)

$findings = 0
$parseFailures = 0

foreach ($file in $Path) {
    $fileFindings = 0
    if (-not (Test-Path -LiteralPath $file -PathType Leaf)) {
        $parseFailures++
        Write-Output ("[MISSING] " + $file)
        continue
    }
    $resolved = (Resolve-Path -LiteralPath $file).Path
    $tokens = $null
    $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($resolved, [ref]$tokens, [ref]$errors)
    $name = Split-Path -Leaf $file
    if ($errors.Count -gt 0) {
        $parseFailures++
        Write-Output ("[PARSE-ERROR] " + $name + " : " + $errors[0].Message)
        continue
    }

    # ---- 1. 未被调用的函数 -------------------------------------------------
    $funcs = $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)
    $callNames = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($c in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true)) {
        $n = $c.GetCommandName()
        if ($n) { [void]$callNames.Add($n) }
    }
    foreach ($f in $funcs) {
        if (-not $callNames.Contains($f.Name)) {
            $findings++
            $fileFindings++
            Write-Output ("[uncalled-function] {0}:{1}  {2}" -f $name, $f.Extent.StartLineNumber, $f.Name)
        }
    }

    # ---- 写入 / 读取集合（全文件） -----------------------------------------
    $writes = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($a in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] }, $true)) {
        foreach ($v in $a.Left.FindAll({ param($n) $n -is [System.Management.Automation.Language.VariableExpressionAst] }, $true)) {
            [void]$writes.Add($v.VariablePath.UserPath)
        }
    }
    foreach ($p in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.ParameterAst] }, $true)) {
        [void]$writes.Add($p.Name.VariablePath.UserPath)
    }
    foreach ($fe in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.ForEachStatementAst] }, $true)) {
        [void]$writes.Add($fe.Variable.VariablePath.UserPath)
    }

    # 判定「这次出现是读取还是写入位置」，按函数作用域统计读取次数。
    $readsByFunc = @{}
    $allReads = @{}
    foreach ($v in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.VariableExpressionAst] }, $true)) {
        $isWritePos = $false
        $parent = $v.Parent
        while ($parent) {
            if ($parent -is [System.Management.Automation.Language.AssignmentStatementAst] -and
                $parent.Left.Extent.StartOffset -le $v.Extent.StartOffset -and
                $parent.Left.Extent.EndOffset -ge $v.Extent.EndOffset) { $isWritePos = $true; break }
            if ($parent -is [System.Management.Automation.Language.ForEachStatementAst] -and
                $parent.Variable.Extent.StartOffset -eq $v.Extent.StartOffset) { $isWritePos = $true; break }
            $parent = $parent.Parent
        }
        if ($isWritePos) { continue }

        $varName = $v.VariablePath.UserPath
        if (-not $allReads.ContainsKey($varName)) { $allReads[$varName] = 0 }
        $allReads[$varName]++

        $owner = $v
        while ($owner -and -not ($owner -is [System.Management.Automation.Language.FunctionDefinitionAst])) {
            $owner = $owner.Parent
        }
        if ($owner) {
            $key = $owner.Name
            if (-not $readsByFunc.ContainsKey($key)) { $readsByFunc[$key] = @{} }
            if (-not $readsByFunc[$key].ContainsKey($varName)) { $readsByFunc[$key][$varName] = 0 }
            $readsByFunc[$key][$varName]++
        }
    }

    # ---- 2. 函数内赋值但从未读取 -------------------------------------------
    foreach ($f in $funcs) {
        $written = @{}
        foreach ($a in $f.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] }, $true)) {
            foreach ($v in $a.Left.FindAll({ param($n) $n -is [System.Management.Automation.Language.VariableExpressionAst] }, $true)) {
                if (-not $written.ContainsKey($v.VariablePath.UserPath)) {
                    $written[$v.VariablePath.UserPath] = $v.Extent.StartLineNumber
                }
            }
        }
        if ($f.Body.ParamBlock) {
            foreach ($p in $f.Body.ParamBlock.Parameters) {
                $written[$p.Name.VariablePath.UserPath] = $f.Extent.StartLineNumber
            }
        }
        foreach ($fe in $f.FindAll({ param($n) $n -is [System.Management.Automation.Language.ForEachStatementAst] }, $true)) {
            $written[$fe.Variable.VariablePath.UserPath] = $fe.Extent.StartLineNumber
        }
        $funcReads = $readsByFunc[$f.Name]
        foreach ($varName in $written.Keys) {
            if ($automatic -contains $varName) { continue }
            if ($varName -like 'script:*' -or $varName -like 'global:*' -or $varName -like 'env:*') { continue }
            $count = 0
            if ($funcReads -and $funcReads.ContainsKey($varName)) { $count = $funcReads[$varName] }
            if ($count -eq 0) {
                $findings++
            $fileFindings++
                Write-Output ("[var-never-read] {0}:{1}  {2}  (in {3})" -f $name, $written[$varName], $varName, $f.Name)
            }
        }
    }

    # ---- 3. 读取但全文件从未赋值 -------------------------------------------
    foreach ($varName in ($allReads.Keys | Sort-Object)) {
        if ($automatic -contains $varName) { continue }
        if ($varName -like 'script:*' -or $varName -like 'global:*' -or $varName -like 'env:*' -or $varName -like 'local:*') { continue }
        if (-not $writes.Contains($varName)) {
            $findings++
            $fileFindings++
            Write-Output ("[read-never-assigned] {0}  {1}" -f $name, $varName)
        }
    }

    if (-not $Quiet) {
        Write-Output ("-- {0}: functions={1} findings-this-file={2}" -f $name, $funcs.Count, $fileFindings)
    }
}

Write-Output ("TOTAL findings=$findings parseFailures=$parseFailures")
if ($parseFailures -gt 0) { exit 2 }
if ($findings -gt 0) { exit 1 }
exit 0
