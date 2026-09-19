# 「开始填充」异地报错分析

> **作者**：Claude　**日期**：2026-09-19　**任务**：`T89`
> 第 1–7 节为 T89 修复前分析；第 8 节为 T90 已实现与复核状态。当前代码不再具有下述所有旧行为。
> T91 审查更正：本机成功仅证明所测文件和环境下可用，不能完全排除异地副本损坏或其他未覆盖的产品缺陷；D4 仍为未复现的候选风险。
> 每条缺陷都标注了**证据等级**：`已复现` / `代码确认` / `部分确认`。
> 未复现的推断一律明说，不要当成已证事实。

## 1. 背景与已排除项

用户报告：打包后的 APP 复制到另一台电脑上**能正常启动**，但点击「开始填充」时报错。
（此前一轮的「启动失败」假设已被证伪，见 §6。）

**本机交付副本未发现损坏**：

- 本机用与 `app.py` **完全相同的命令行**直接调用 `_internal\excel_mapper.ps1` 跑同一份
  文件 A/B，返回 `success:true`，耗时 27.2 秒。
- 交付的三份 EXE 与 `_internal` 逐文件哈希一致，T88 的交付边界未变。

**结论**：本机所测流程成功；异地环境、输入路径和副本完整性仍需现场证据。
下面 D1–D5 包含可复现故障、诊断缺陷及候选风险，不能统称为“必然失败”。

## 2. 缺陷清单

调用链参考：`app.py:1607-1616`（`subprocess.run` → 取 stdout 最后一行当 JSON）
→ `excel_mapper.ps1`（`$stage` 标记 → catch → JSON → `exit 1`）。

### D1 —— 路径含方括号 `[` `]` ⇒ 必然失败（证据等级：**已复现**）

`Resolve-Path` 把 `[` `]` 当作**通配符字符类**，路径里含方括号时解析不到，返回 `$null`，
随即在参数绑定处抛出异常。映射器里有 **3 处** `Resolve-Path` 全部没有 `-LiteralPath`：

| 行号 | 代码 | 影响 |
|---|---|---|
| `excel_mapper.ps1:1040` | `$excel.Workbooks.Open((Resolve-Path $SourcePath).Path, 0, $true)` | 文件 A 路径含方括号 ⇒ 阶段「读取文件 A」 |
| `excel_mapper.ps1:1043` | `(Resolve-Path $TargetPath).Path` | 文件 B 路径含方括号 ⇒ 同一阶段失败 |
| `excel_mapper.ps1:1113` | `$excel.Workbooks.Open((Resolve-Path $TargetPath).Path, 0, $true)` | Req05 分支同上 |

另有一处非 `-LiteralPath` 的路径判断：`excel_mapper.ps1:1019`
`if (-not (Test-Path $outputDirectory))` —— 输出目录名含方括号时会被误判为不存在。

**本机复现**（文件 B 路径为 `…\kitbr[1]\B模板01[1].xlsx`）：

```
退出码  : 1      耗时: 3.9 秒
{"success":false,…,"message":"Cannot bind argument to parameter 'LiteralPath'
 because it is null.","stage":"读取文件 A","errorLine":1045,
 "errorType":"System.Management.Automation.ParameterBindingValidationException"}
```

注意 `errorLine:1045` 指向的是 `Copy-Item`，**真正的元凶是 1043 行的 `Resolve-Path`** ——
`$baseTargetPath` 已经是 `$null`，异常在下一行才炸出来。

**触发条件极日常**：从网页/邮件下载或解包出来的文件常被命名为 `B模板01[1].xlsx`。

**建议方向**：把 3 处 `Resolve-Path X` 换成 `Resolve-Path -LiteralPath X`，
或统一改用文件内已在使用的 `[System.IO.Path]::GetFullPath($X)`
（`excel_mapper.ps1:1001`/`1020`/`1021` 已是这个写法，语义正确且不涉通配符）。
**保持全文件一致**，不要只改其中一处。
建议同时在 `app.py` 侧对三个路径做前置校验，命中 `[`/`]` 时直接给出中文提示，
不要等映射器抛参数绑定异常。

> ⚠ **本节的原始建议有一条是错的（2026-09-19 复核后更正）。**
> 原文写「`1019` 行补 `-LiteralPath`」——**`New-Item` 在 PowerShell 5.1 上根本没有
> `-LiteralPath` 参数**（只有 `-Path`；`Test-Path`/`Copy-Item`/`Remove-Item`/`Resolve-Path` 才有）。
> 照此改动会让**任何输出目录尚不存在的调用直接失败**，报
> `ParameterBindingException: 找不到与参数名称"LiteralPath"匹配的参数`，且目录建不出来 ——
> 与方括号无关的普通路径也一起被修坏。`1019` 行的正确写法是
> `Test-Path -LiteralPath` + `New-Item -Path`（前者判断、后者创建）。
> 判断某 cmdlet 是否支持该参数，先查 `(Get-Command <名>).Parameters.Keys`。

**补充（2026-09-19 复核新发现）：`-LiteralPath` 只能修好输入侧，输出侧的方括号 Excel 自己拒收。**
用输出目录干净、仅文件 A/B 路径含 `[1]` 的夹具实测 ⇒ 映射**完整成功**（`rowsRead=1`，输出文件生成）。
但把方括号放在**输出路径**上 ⇒ 映射全部跑完（`rowsWritten=1`）后死在
`excel_mapper.ps1:1590` 的 `$targetWb.SaveAs($resolvedOutput)`：

```
stage=保存输出文件  errorLine=1590  errorType=COMException
message: 无法保存到 …\out[1]\o.xlsx。原始错误：无法访问该文件。请尝试以下方法:
         • 确保文件名和文件夹路径不包含以下任何字符:<  >  ?  [  ]  :  | 或  *
```

这是 **Excel `Workbook.SaveAs` 自身的限制，映射器层面无解**。因此输出路径的方括号
**必须**在 `app.py` 侧前置拦截并给出中文提示 —— 这条不是可选优化，是必需项。

### D2 —— 输出路径过长 ⇒ 报错完全不提长度（证据等级：**已复现**）

`excel_mapper.ps1:1044`：

```powershell
$workingTargetPath = Join-Path $outputDirectory ('.walmart_shelf_assistant_' + [guid]::NewGuid().ToString('N') + [System.IO.Path]::GetExtension($baseTargetPath))
```

工作副本的**文件名**长度为前缀 25 + GUID 32 + 扩展名：`.xls` 为 61 字符，`.xlsx` 为 62 字符。57 是不含扩展名的固定长度，并非相对原文件名多出的字符数。
加上输出目录本身，很容易越过 MAX_PATH。此时 `Workbooks.Open` 失败并返回
`不能取得 Workbooks 的 Open 属性` —— **没有任何长度提示**。

**本机复现**：`stage:读取模板副本`，`errorType:COMException`，
`message:不能取得 Workbooks 的 Open 属性`。

**建议方向**：在生成 `$workingTargetPath` 后显式检查总长度，超限时抛出可读错误
（例如「输出目录过深，请换一个更短的目标文件夹」）；或缩短前缀（如 `.wsa_` + 短 GUID），
把固定开销压下来。

### D3 —— 阶段归属错误，把用户引向错误方向（证据等级：**代码确认**）

`Copy-Item`（在**输出目录**里创建私有工作副本）位于 `excel_mapper.ps1:1045`，
而 `$stage` 直到 `1046` 行才切到「读取模板副本」。因此 1045 行失败时，
上报的阶段是 **「读取文件 A」**：

```powershell
1045:    Copy-Item -LiteralPath $baseTargetPath -Destination $workingTargetPath -Force
1046:    $stage = if ($OutputMode -eq 'AppendExisting') { '读取现有输出副本' } else { '读取模板副本' }
```

输出目录不可写、磁盘已满、目录只读时，弹窗会告诉用户「读取文件 A 失败」——
而文件 A 根本没问题。用户会去检查完全无关的地方。

**建议方向**：在 1045 行**之前**插入一个独立阶段（如 `$stage = '准备输出副本'`）。
顺带：D1 复现中 `errorLine:1045` 配上「读取文件 A」这个阶段，本身就是这句错误的直接体现。

### D4 —— 「来自 Internet」标记传染给工作副本，且无受保护视图处理（证据等级：**部分确认**）

`Copy-Item` 会保留**备用数据流**，包括 Mark-of-the-Web 的 `Zone.Identifier`。
仓库内的模板实际带着该标记：

```
文件/01/B模板01.xlsx  →  Zone.Identifier: ZoneId=3, HostUrl=https://seller.walmart.com/
```

复现确认：`Copy-Item` 后工作副本**同样带 `Zone.Identifier`**。
而映射器对受保护视图**零处理** —— 全文件搜索
`Protected|ReadOnly|Zone|Unblock|AutomationSecurity` 仅命中 `EnableEvents`。

**未确认的部分（如实说明）**：本机受保护视图设置下，映射器**仍然成功**
（`success:true`），即**本机没能复现 PV 拦截**。但受保护视图的拦截策略是
**每台机器各自配置**的（Excel 信任中心 / 组策略 / Office 版本），
一旦那台电脑开启拦截，症状就是 `Workbooks.Open` 失败、
报错形状与 D2 相同的 `不能取得 Workbooks 的 Open 属性`。
故本条列为**待那台电脑结果确认**的候选原因，**不是已证事实**。

**建议方向**（成本低、收益明确）：创建 `$workingTargetPath` 之后立刻清掉该流：

```powershell
Remove-Item -LiteralPath $workingTargetPath -Stream Zone.Identifier -ErrorAction SilentlyContinue
```

或对工作副本执行 `Unblock-File`。注意工作副本是私有临时文件，
清标记不影响用户的原始文件。

### D5 —— 映射脚本丢失时报英文解析错（证据等级：**代码确认**）

`app.py:1615-1616`：

```python
raw = completed.stdout.strip().splitlines()
payload = json.loads(raw[-1]) if raw else {"success": False, "message": completed.stderr.strip()}
```

`_internal\excel_mapper.ps1` 缺失时，`powershell.exe` 把**启动横幅写到 stdout**，
`json.loads` 抛异常，落到 `app.py:1618-1619` 的兜底分支，
弹窗显示 `Expecting value: line 1 column 1 (char 0)` —— 纯英文、且与真实原因无关。

（常见成因：杀毒软件误删 `_internal` 内的 `.ps1`、或复制产物时漏拷。）

**建议方向**：`json.loads` 失败时不要直接把异常文本当消息，
改为在 `_internal\excel_mapper.ps1` 不存在时给出明确中文提示，
并在消息里附上 `completed.stderr` 的**尾部若干行**（截断即可），便于事后回溯。
这与 `T88` §4 记录的**可诊断性缺口**（集成用例失败时不打印映射器 stderr）是同一类问题，
可一并处理。

## 3. 错误文案 → 阶段 → 原因 对照表

给现场排查用。映射器的全部 `$stage` 取值：
`检查输出路径`、`启动 Excel`、`读取文件 A`、`准备输出副本`（T90 新增）、`读取模板副本`/`读取现有输出副本`、
`匹配并写入数据`、`写入支线 05 数据`、`检查追加位置`、`写入支线 04 数据`、
`检查替换区域`、`清理支线旧数据`、`写入支线数据`/`写入支线 03 数据`/`写入追加数据`、
`保存输出文件`。

| 用户看到的文案 | `stage` | 真实原因 |
|---|---|---|
| `无法将参数绑定到参数"LiteralPath"，因为该参数是空值。` | 读取文件 A | **D1** 路径含方括号 |
| `不能取得 Workbooks 的 Open 属性` | 读取模板副本 | **D2** 路径过长，或 **D4** 受保护视图 |
| `检索 COM 类工厂中 CLSID 为 {00024500-…} 的组件时失败…80040154 没有注册类` | 启动 Excel | 未安装 Microsoft Excel，或装的是 WPS |
| `输出文件被占用或不可写：…` | 检查输出路径 | 输出文件正被 Excel 打开，或目录不可写 |
| `Expecting value: line 1 column 1 (char 0)` | （无阶段） | **D5** `excel_mapper.ps1` 丢失 |
| `输出文件不能覆盖原始 B 模板…` | 检查输出路径 | 输出名与文件 B 同名 |

## 4. 现场取证工具（**未入库**，仅记录位置）

位于交付目录 `D:\沃尔玛上架助手APP打包\诊断工具\`，**不在本仓库内**，
本轮经用户确认**不入库**（含 2.6 MB 二进制 `WalmartShelfAssistant_console.exe`）。
内容与用途：

- `diagnose.bat` → `diagnose.ps1`：环境报告（OS/位数、文件计数与字节数、Excel ProgID 与
  `CurVer`、WPS ProgID、组策略、Mark-of-the-Web、窗口化与非窗口化两次启动测试）。
- `test_mapping.bat` → `test_mapping.ps1` + `路径.txt`：用**与 `app.py` 逐字相同的命令行**
  复现「开始填充」，把 stdout/stderr 原样落盘，并判定最后一行是否为合法 JSON。
- `说明.txt`：给用户的用法与上面那张对照表。

该工具已在**本机两个场景**验证有效：正常路径 ⇒ 判定「成功」；
方括号路径 ⇒ 先警告、再原样打出 D1 的 `stage`/`errorLine`/`errorType`/`message`。

## 5. 本轮**未覆盖**（如实记录，勿当成已测）

- **未取得那台电脑的实际报错文案** —— 上述 D1–D5 是**候选原因**，
  在拿到弹窗原文或 `映射测试结果.txt` 之前，**不能断言哪一条是本次故障的成因**。
- **D4 未在本机复现受保护视图拦截**（本机映射仍成功）。
- **D5 未实测**（未实际删除 `_internal\excel_mapper.ps1` 观察弹窗），仅代码走查确认。
- 未在 Windows 7 / 8.1 / 32 位系统上验证（按 PEP 11 与 Python 3.14 的支持矩阵，
  这些平台**预期不支持**，非本次故障方向）。
- 未验证 WPS 环境下 `Excel.Application` 的 ProgID 劫持行为。

## 6. 已排除的假设（避免重复排查）

| 假设 | 结论 | 证据 |
|---|---|---|
| 打包产物损坏 / 复制不完整 | **本机所核副本未发现；异地副本未核** | 三份 EXE 与 `_internal` 哈希一致；本机同命令行跑通 |
| 干净电脑上启动崩溃 | **仅验证本机空配置，不能代替干净电脑验证** | 整包复制到临时目录 + 空 `LOCALAPPDATA` + 无 `settings.json`，2.3 秒出窗口，`Responding=True`，残留进程 0 |
| `T84` 设置迁移路径不安全 | **排除** | 无设置文件路径已实测走通 |
| 映射器本身有功能缺陷 | **本机所测正常流程通过，不能排除其他缺陷** | 与 `T79`/`T80`/`T82` 冻结基线逐字节相同（md5 `91a3c428c91677a4090705457af7aaff`）；本机真实模板跑通 |

## 7. 建议的修复优先级

1. **D1**（已复现、触发条件最日常、改动最小）—— 3 处 `-LiteralPath` + `app.py` 前置校验。
2. **D3**（一行改动，直接决定 D1/D2 的报错能否被正确定位）。
3. **D5**（报错可读性；与 `T88` §4 的可诊断性缺口同源）。
4. **D2**（长度前置检查）。
5. **D4**（清 `Zone.Identifier`，一行；但需那台电脑的结果确认是否命中）。

## 8. 实现与独立复核状态（2026-09-19，`T90`）

Codex 已按第 7 节顺序实现 D1–D5，**并经 Claude 独立复跑通过**。
本轮改动的文件：`excel_mapper.ps1`、`app.py`。

| 项 | 实现 | 复核证据 |
|---|---|---|
| D1 输入侧 | 3 处 `Resolve-Path` 改 `-LiteralPath` | 文件 A/B 路径含 `[1]` ⇒ `success:true`，输出生成 |
| D1 输出侧 | `app.py` 前置拦截三个路径的 `[`/`]`，给中文提示 | 三个路径逐一注入方括号 ⇒ 均出「路径包含 Excel 不支持的方括号…请重命名」 |
| D2 | 工作副本路径 > 259 字符时抛出带实际长度的中文错误 | 目录深 215 字符 ⇒ 报「路径长度 278」 |
| D3 | `$stage = '准备输出副本'` 置于长度检查**之前** | 同上用例 ⇒ `stage=准备输出副本`（不再是「读取文件 A」） |
| D4 | `Copy-Item` 后清工作副本的 `Zone.Identifier` 流 | 带标记模板 `True` → 执行后 `False`；仍可正常映射 |
| D5 | `MAPPER.is_file()` 前置检查 + `JSONDecodeError` 回落 stderr 原文（截断 1000 字符） | 三个分支直接执行测试均通过 |

**回归复跑（Claude 独立执行）**：六模块 **96/96 OK**；
`verify_mapping.ps1` **match=12 mismatch=0**（`EXIT=0`）；
`verify_multirow.ps1 -Rows 372` **4464 格全中**、`-Rows 5 -BlankAt 3` 通过；
`verify_req05` / `verify_req02` / `verify_req03` / `verify_append` / `verify_autofilter`
**五个分支脚本 `EXIT=0`**；校验前后 `app.py` / `excel_mapper.ps1` 哈希逐字节未变，残留 Excel 进程 0。

**仍未确定**：那台异地电脑的实际报错文案始终没拿到（见 §5），
所以**本次异地故障究竟是不是 D1 命中，仍无定论**。
