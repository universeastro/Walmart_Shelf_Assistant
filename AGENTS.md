> 当前界面方案名（2026-11-27，C19 改名与排序；C31 新增「一键生成」排第一）：一键生成（Triple02_05_010304）→ 上架全流程（Chain01_03_04）→ 自定义SKU/物流数据（Combo02_05）→ 商品基础数据（Mainline）→ 获取价格数据（Req03）→ 上传价格数据（Req04）→ 自定义SKU（Req02）→ 物流数据（Req05）。上一版名称见 PROJECT.md 顶部 C19。
> 历史版清单（2026-09-21，旧称）：主线 01 → 上架选品信息（Mainline）；支线 02 → 自定义SKU（Req02）；支线 03 → 代入价格计算（Req03）；支线 04 → 上架价格信息（Req04）；支线 05 → 填充物流信息（Req05）。下文历史记录及需求原文中的旧称保留，英文 profile、配置键与映射契约不变；当前操作说明见 README.md。

# AGENTS.md

本文件供在本仓库工作的 AI agent（Codex 等）自动读取。修改代码前请先读完。

## 项目

把文件 A（选品表）的商品字段，按多级表头名称填入文件 B（沃尔玛上架模板）的副本，
原始模板不被修改。

- `app.py` —— tkinter GUI，选 A/B/输出，子进程调用映射脚本
- `excel_mapper.ps1` —— 实际映射逻辑，PowerShell + **Excel COM**
- `excel_ean.ps1` —— 链页第④步：写 `Product ID`、消耗文件 C、失败时就地回滚（不留备份）
- `文件/` —— A 模板、B 模板、需求文档
- `docs/VERIFICATION_REPORT.md` —— **独立验证报告，动手前先看**
- `docs/CODE_REVIEW.md` —— **代码审查，10 项潜伏问题与健壮性缺陷（含修复状态表）**
- `docs/STRESS_TEST.md` —— **3000 行规模与进程稳定性压测**。含逐阶段耗时实测、
  一个已验证的免费提速（关 `ScreenUpdating`/`EnableEvents`，−25%，产物逐格一致）、
  以及耗时随机器负载波动 3 倍的数据
- `tests/fixtures/A_sample.xls` —— 测试夹具（**合成数据**），校验的唯一客观依据
- `.claude/skills/` —— Claude 侧的校验流程与脚本。**这里不会自动加载到你**，
  但下面「改完必须验证」一条已把该跑的脚本写全，可直接执行。

## 硬性约束

**1. 不要用 openpyxl / ExcelJS 保存 B 模板。**
需求第 15 条要求不破坏模板自带格式。openpyxl 保存会丢弃图表、条件格式等。
必须走 Excel COM 打开、写入、另存副本。

**2. 新增 `.ps1` 必须带 UTF-8 BOM。**
PowerShell 5.1 读无 BOM 的 `.ps1` 按 GBK 解码，中文字面量全乱、中文路径报错。
在 Bash 里用 heredoc 生成 `.ps1` 时最容易踩。脚本内容尽量保持纯 ASCII。

**3. 列字母不可信，表头名才是依据。**
需求文档里写的 B 表列字母与实际模板**系统性不符**（见验证报告 3.2）。
按列字母兜底（`fallback-column`）的映射需格外小心，改动前先确认。

**4. 测试夹具必须入库。**
放在 `tests/fixtures/`（`.gitignore` 已保留该路径）。不要放进被忽略的目录。
夹具是判断映射对错的唯一客观依据。

**5. 不要把 `Find-TargetColumns` 里的 `$columns = @{}` 改成 `[ordered]@{}`。**
`OrderedDictionary` 的索引器把 `int` 当**位置索引**而非键，
`$columns[$column] = ...` 会立刻抛 `ArgumentOutOfRangeException`（参数名 `index`）。
已实测踩到。

**6. 方案名只是界面显示名，但 `excel_mapper.ps1` 里的「自定义SKU」有四处是列名。**
`app.py` 可全文替换方案名；映射脚本里这四处必须原样保留：
`'自定义SKU/自定义'`（源列复合名）、`缺少"自定义SKU"或"自定义"字段`、
`Names = @('自定义','自定义SKU')`（表头候选）、表头多候选的报错文案。
改掉任何一处，文件 A 的列匹配就会失效，而且报错信息不会指向真正的原因。
下拉顺序的唯一来源是 `PROFILE_ORDER`（`ALL_PROFILE_LABELS` 直接取它）；
新增方案必须同时改 `PROFILE_LABELS`（或组合标签）与 `PROFILE_ORDER`，
模块导入时的集合断言会在启动阶段拦住漏项，而不是让下拉静默少一项。

**6. 新增 `.ps1` 里的中文引号只能用「」，不能用 “”。**
PowerShell 把 `“` `”` 也当双引号定界符。写在双引号字符串里会**提前结束字符串**，
报错是「表达式或语句中包含意外的标记」，且报错行在肉眼看来完全正常。
实测：`excel_ean.ps1` 首版 8 处 `“...”` 全部触发，改用 `「」` 后 `ParseFile` 立即通过。
已写进脚本头部注释。

**7. 第④步的目标区间只能取自第①步的 JSON，不要扫描输出。**
`excel_ean.ps1` 的 `-StartRow` / `-RowCount` 来自 `writeStartRow` + `rowsWritten`。
输出里可能留着历史批次行，扫描「所有有数据的行」会把 EAN 写到别人的商品上。
唯一合法的回退是 `writeStartRow or 7`（与第③步同一套坐标）。

## 改完必须验证

```powershell
powershell -NoProfile -ExecutionPolicy Bypass `
  -File .claude/skills/verify-mapping/scripts/verify_mapping.ps1 `
  -SourcePath tests/fixtures/A_sample.xls `
  -TargetPath 文件/01/B模板01.xlsx
```

退出码 `0` 全对 / `1` 有字段不一致 / `2` 源数据压根没写入。

**改动 `excel_ean.ps1` 后跑它的黑箱验证**（覆盖正常、不足、区间占用、历史批次隔离）：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File tests/verify_ean.ps1 -Rows 3 -Extra 2
```

**改动着色逻辑（C36 的三色循环）后还要跑着色专项探针**（覆盖红→黄→蓝→红→黄 的
完整循环、只染 EAN 列、表头与旁列不染、不删行、已填色行内容不校验、下一批颜色
取自最后一条填色行、表头按名称定位）：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File tests/probe_ean_colors.ps1
```

`verify_ean.ps1` 的 case E 只跑到「红 → 黄」，蓝色与回绕、以及旁列/表头是否被
误染，只有这个探针会拦。

**改动 `excel_mapper.ps1` 的映射表后，必须同步更新脚本里的 `$Pairs`**，
否则会拿旧契约校验新实现，得出假阳性。

## 静态检查（改完代码先跑这一条，比读代码快）

仓库根有 `pyproject.toml` 的 `[tool.ruff]` 段，规则只选了能发现**真实缺陷**的
`F`（未定义名 / 未用导入与变量 / 重复键）、`B`（闭包捕获循环变量、可变默认参数
等陷阱）、`E9`（语法与运行时错误）。纯风格规则刻意不启用，避免大批等价改写淹没
信号。`target-version = "py38"`：产品要在 Win7 的 Python 3.8.10 上跑，`zip(strict=)`
这类 3.10 才有的建议不该出现在报告里。

```bash
py -3.14 -m pip install ruff          # 只需一次
py -3.14 -m ruff check                # 全库
py -3.14 -m ruff check app.py         # 只看产品代码
```

PowerShell 侧不用装 PSScriptAnalyzer 也能查三类问题（`Parser::ParseFile` 的 AST），
仓库里已固化成 `tests/ps_static_check.ps1`（退出码 0 = 干净，1 = 有问题，2 = 解析失败）：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File tests/ps_static_check.ps1 `
  -Path excel_mapper.ps1,excel_ean.ps1
```

它查：定义了但从未调用的函数、赋值后从未读取的变量、**读取了却全文件从未赋值**的
变量（拼写笔误的典型症状，如 `$targeWb`）。第三个最有价值——PS 5.1 对未定义变量
默认取 `$null`，不会报错，只会让 `SaveAs($null)` 之类的调用静默走偏。

## 两个已知的误报陷阱

**不要把条件格式规则数变少当成 bug。**
Excel 会合并条件相同的相邻列规则（48 条 → 43 条），覆盖范围完全等价。
判断依据是 **sqref 覆盖范围**是否相等，不是规则数。验证报告 2.2 节有实测数据。

**不要把 `rowsRead: 0` 当成缺陷。**
`文件/01/A模板01.xls` 是纯表头空模板，返回 0 行是正确行为。要用带数据的文件验证。

## 待确认（需人工决策）

- A 表 **AI 列**同时映射到 Main Image URL 和 Additional Image URL 1 (+)，
  需求文档第 8 条与第 10 条自相矛盾。确认前不要擅自改动。
- A 表 **E 列**（空表头）强制走列字母兜底映射到 Variant Group ID，无名称校验。

## 当前测试缺口

- ~~公式保留完全未测~~ → **已补齐**：`tests/fixtures/B_formula.xlsx`
  （由 `tests/make_formula_fixture.ps1` 生成）含 5 条公式，实测 **5/5 存活且
  重算正确**，含 CSE 数组公式与跨表引用。见验证报告第 8 节。
  仍未覆盖：外部工作簿引用、定义名称、易失函数。
- ~~多行输入未测~~ → **已补齐**：`tests/make_multirow_fixture.ps1` +
  `tests/verify_multirow.ps1`。实测 5 行、含空行的 5 行、**372 行（真实规模，
  4464 格）全部通过**，行序与行数对应正确且无溢出。见验证报告第 9 节。
- ~~隐藏行跳过未测~~ → **已补齐**：`-HideAt` + `-RowMode`。
  `Visible`/`All` 两种模式、含空行组合、**全部行隐藏**的边界均已通过，
  372 行无性能回归。见验证报告第 10 节。
- ~~AutoFilter 筛选是否走同一条隐藏路径未测~~ → **已补齐**：实测确认
  AutoFilter 筛掉的行同样报告 `Hidden = $true`，与手工隐藏殊途同归。
  现同时断言 `rowsHiddenSkipped` 只统计含数据的隐藏行，不包含格式占位空行；见
  `tests/verify_autofilter.ps1` 与验证报告 10.9。
- ~~界面从没真跑过一次映射~~ → **已补齐**：`tests/verify_ui_integration.py`
  真起 Excel 走完整流程，12.5 秒跑通，并用「把 MAPPER 指向不存在的脚本」
  证伪过（确实会失败，不是空转）。见验证报告第 13 节。
- 仍未覆盖：源表多行表头、源行数超过模板容量（实测上限 372 行）。
- 仍未覆盖：高 DPI 缩放（125%/150%）下的界面布局。
- 商品基础数据 与自定义SKU 仍主要依赖合成样本；获取价格数据 已用真实 `文件/03/A模板02.xls` 和
  `XPY沃尔玛价格计算.xls` 验证 306 个可见数据行、1836 个写入单元格、数值类型、公式保护、
  非目标工作表不变及原模板哈希不变。仍未经过用户对最终业务产物的人工验收。
- `tests/verify_req02.ps1` 的 JSON 输出已显式设为 UTF-8，已覆盖 Windows CP936 默认控制台；
  新增的首次新建输出状态也已有 UI 回归用例。
- `文件/03/` 已纳入 Req03 验收范围；模板、需求文档与视频哈希见 `docs/WORKFLOW.md` §9。
  `文件/02/项目需求文档02.docx` 的未提交修改仍属用户改动，不纳入 Req03 提交。
- Req03 特殊数值边界（`NaN`、`Infinity`、十六进制文本及指数形式）已由
  `tests/verify_req03.ps1` 覆盖；窗口关闭时的进度条停止与后台回调保护由
  `tests/test_ui_layout.py` 覆盖。
- 第④步 EAN 的**回滚路径**（保存输出失败 → 把本批 EAN 插回文件 C）只有设计保证与
  代码审查，**没有自动化用例**：无法在不注入故障的前提下稳定制造「C 已保存、
  输出保存失败」。删行前的整块快照与 `rollback=restored` 分支的日志可在真实故障时
  据此排查；「读块 → 删行 → 保存 → 插回 → 写回 → 保存」这套 COM 手法本身已用带第二列
  的数据单独验证过（编码与旁列逐字恢复、EAN 单元格仍是文本格式）。
- 自 T118 起**不再生成任何磁盘备份**（原 `EAN备份\` 目录已取消）：`excel_ean.ps1`
  没有 `-BackupDir` 参数，JSON 也没有 `backupPath` 字段。看到旧日志或旧文档提到备份，
  按 `PROJECT.md` C26 理解。

## 表头定位必须走批量读取（T150）

`excel_mapper.ps1` 的 11 处表头扫描统一调 `Get-HeaderCellText`：每张工作表整块读
一次 `Value2`（表头区约 25 行 × 200 列），之后按行列从内存取。改动前是每格一次
`Cells.Item().Text`，主线要扫「12 行 × 140 列 × 每张可见表」，约 1700 次跨进程
往返，**固定烧掉 5.5 秒且与行数无关**（1000 行 9.9s、5000 行 13.5s 里的同一块）。

四条维护规则：

1. 新增表头/表头区扫描一律用 `Get-HeaderCellText`，不要再直接 `Cells.Item`。
2. **合并行仍逐格取**：组标题被合并时，组名要铺到组内每一列，`Path` 拼接
   （`Additional Image URL > Additional Image URL 1 (+)`）依赖 `MergeArea`。
   取到的文本按「行|列」缓存在 `MergedText` 里，别删这个缓存——同一格会被
   工作表评分、找叶表头、拼 Path 反复问三到四次。
3. 判断「这行有没有合并」只能查表头块覆盖的列（`Test-HeaderRowMerged`），
   **不要用 `Rows.Item($row).MergeCells`**：整行一百万格，每行几十毫秒。
4. `Range.Value(11)`（SpreadsheetML）能一次拿到 MergeAcross/MergeDown，
   读 57ms、解析 6ms，看着更省，但整次任务反而更慢（实测 6184ms vs 5147ms），
   别再走这条路。

## 两个必须知道的实测结论

**1. 源表中间的空行会被丢弃（压缩），不是复制成空行。**
5 行里第 3 行留空 → 读入 4 行，源第 4 行落到目标第 9 行。**源行号与目标行号会错位。**
若业务要求「A 表第 N 行 = B 表第 N 行」，当前实现不满足。

**2. 模板只有 3 个 Key Features 列，「五点4」「五点5」会被丢弃。**
实测确认 `文件/01/B模板01.xlsx` 只有 `Key Features (+)` / `1 (+)` / `2 (+)`，
以及 `Additional Image URL (+)` / `1 (+)`。映射器会把这 8 个字段报进 `skipped`，
GUI 写进日志面板。**这是业务侧要拍板的事——不要擅自改映射去凑这些字段。**

## 用户配置（2026-09-10 起）

`app.py` 会把五方案路径、导出范围、常量、最后方案及整套记忆存到
`%LOCALAPPDATA%\WalmartShelfAssistant\settings.json`，`destroy()` 与
`run_mapping()` 开头各保存一次，**打开又关闭但不改动任何路径时不写盘**。

两条给改动者：

1. **`ShelfAssistant(settings_path=...)` 是可注入的，测试必须用它。**
   无参构造会读写**用户真实的配置**——`tests/smoke_completion_dialog.py`
   已经因为无参构造踩过一次，记得保持注入临时路径。
2. **`_load_paths` 里的 `if isinstance(value, str):` 是承重的，不要删。**
   实测：绕过它之后，配置里一个非字符串值会让程序在 `__init__` 期间抛
   `AttributeError`，**窗口根本不出现**。该 `try` 只包住读文件与 `json.loads`，
   逐项赋值不在其中，所以类型检查必须留在原处。
   有有效 `path_memories` 时，由 `_load_path_memories` 校验字符串并恢复路径及常量；
   `_load_paths` 的旧路径赋值仅在无有效记忆时执行。记忆中的暂不可访问路径保留；
   旧单套配置仍会清空不可访问的 A/B 路径。两条加载路径都必须覆盖。

## 一个容易被漏掉的盲区

**`tests/compare_ooxml.py` 不看对齐与样式。** 它只比 dataValidation、
conditionalFormatting 的 sqref 覆盖和公式。改动涉及**单元格格式**时，
只跑它然后说「格式保留通过」是没有依据的——必须补 `tests/verify_alignment.ps1`。

**主线及既有方案的新写入 Color 单元格设为左对齐（-4131），其他映射字段仍为填充（5）。**
Color 按目标表头名称识别，不按固定列号。上传价格数据 的七个 Req04 映射字段例外，统一设为 Excel“水平对齐：常规”（1）和模板数值格式 `0.00_);[红色](0.00)`。
表头、旧数据、未写入单元格不改。对齐测试须按受影响方案实跑验证。
实测确认它**不会**污染表头或写入区之外的单元格（564 + 1022 格逐格比对一致），
也**不影响** `Value2`，故不影响上架数据。

## 一个必须避开的坑

**不要用 `$ws.Cells.Item($r,$c).Value2 = $null` 清空单元格。**
实测该赋值会让**同一脚本之后的所有写入静默失效**（不报错、读回为空），
3/3 次确定性复现。用 `.ClearContents()` 或 `.Value2 = ''` 均正常。
原因未定位（最小复现脚本重现不出来），但现象稳定。
`excel_mapper.ps1` 第 329 行把 `$null` 转成 `''` 正是因此**必须保留**。

## 另一个必须避开的坑：SaveAs 撞上「已打开的同名文档」

**Excel 不允许同一个实例里存在两个同名工作簿**，即使它们在不同文件夹。而
`excel_mapper.ps1` 保存用的是 `SaveAs`，输出默认名又是模板文件名（C37）。

Req05 为了读 D:G 格式基准，会用**同一实例**另外只读打开原始模板。于是保存时
`SaveAs` 直接抛「要保存的文件不能与已打开的文档重名。有一个打开的文档使用了当前
指定的名称」，且是在**整批数据写完之后**才失败——白跑几分钟。这个组合让「物流数据」
在默认命名下 100% 失败（T142 才修）。

规则：**`SaveAs` 之前，实例里不能有任何工作簿与目标文件名同名。** 现有做法是
Req05 在写完数据、进入保存段之前 `Close` 掉那份模板（`Apply-Req05WriteFormat`
已取完基准，其后无引用）。以后若新增「先打开某个参照工作簿再保存到同名路径」的
逻辑，必须先关参照工作簿，或干脆改读 GUID 临时副本，不要赌 Excel 会放行。

注意区分两种保存失败：**重名**与**被占用**的处置完全不同，前者关 WPS 没用。
`tests/verify_req05.ps1` 的 `same-name` 用例会拦这个回归。

## 输出框的「自动生成 / 用户手填」两种来源不能混

输出默认名 = 模板同名 + 文件 A 目录（C37）。**这个默认值必须能跟着模板改名，但绝不能覆盖用户手填的名字**，所以输出框带一个来源标记：`_output_auto[label]`（单方案）与 `_chain_output_auto`（链页）。

- 程序写输出框一律走 `_set_output_path()` / `_set_chain_output_path()`：它们会置 `_setting_output` 屏蔽 trace，再登记来源。
- **别再用 `var.set()` 直接写输出框**——那样会被当成用户手填，之后换模板就不再跟随。
- `_set_default_output()` 只在「空」、「自动生成」、或「现值恰好等于上一次算出的默认值」时重算；手填值直接 return。
- 换文件 B 由 `_target_changed` 触发，**换文件 A 由 `_source_changed` 触发**（都挂在变量 trace 上，键入/浏览/拖放都覆盖）。只换 A 不换模板时，输出名不变、**目录要跟着 A 走**。
- 手填值的判据是「两个条件同时不成立」：`_output_auto` 为假 **且** 现值 ≠ `_last_default_output[label]`。第二个条件专治「重启后从 settings 读回的自动值」——它没有标记，但内容就是默认值（`_load_paths` 的旧式配置分支会调 `_remember_default_outputs()` 把它记住）。
- 链页同理，但**手填保护要放在「缺 A/D 就清空」之前**：手填值与默认规则无关，输入缺项时也不该被擦掉（`tests/test_chain_flow.py::test_chain_final_output_survives_template_change_when_manual` 锁这条；改动时最容易在这里翻车）。

把判断写成「输出框非空就不动」会退化成「换模板后输出仍是旧名字」：扩展名不同时被开跑前校验拦住，**扩展名相同时更糟——校验只比扩展名，程序会静默写到旧模板名（甚至上一批次）的文件里**。`tests/test_ui_layout.py::test_auto_output_follows_new_template_name_and_extension`、`test_auto_output_follows_source_directory`、`test_restored_default_output_still_follows_after_restart` 与 `tests/test_chain_flow.py::test_chain_final_output_follows_new_template` 锁这几个方向。

### 店铺记忆里的输出名口径（C40）

切换「路径记忆」会重算输出框，规则只有两条：

1. **用户手填的输出名随记忆保存、随记忆恢复**（`_snapshot_memory` 写 `output` / `chain_output`，`_apply_memory_paths` 恢复后按 `auto=False` 写回）；
2. **自动生成的名字不随记忆搬**——它是「模板名 + 文件 A 目录」当场算出来的，各店铺模板名不同，搬过去就会写进别的店铺的文件。

所以切换后一定是「先清空、按当前 A/B 重算默认值，再把手填值盖回去」，最后 `_remember_default_outputs()` 刷新「上一次默认值」。把顺序写反（先恢复手填再重算），或让 `_apply_memory_paths` 原样恢复整格 output，都会复现 T151 修的问题：手填名被默认名顶掉，用户以为在写 A 文件、实际写向另一个文件。`tests/test_path_memories.py::test_manual_output_survives_switching_path_memories` 锁这条。

### 测试入口必须两条都跑

`unittest discover -p "test_*.py"` **不包含** `tests/verify_*.py`。`verify_ui_integration.py`（真起 Excel 的 GUI→映射器端到端）与 `verify_path_settings.py` 都在这个空档里，T151 就是「单测 171 全绿但 GUI 端到端一直红」漏了半个月的：
`py -m unittest tests.verify_ui_integration tests.verify_path_settings -v` 必须一起跑。

## 另一个必须避开的坑：逗号比减号结合得更紧

**二维数组下标里的减法必须加括号。**

写批量赋值时很自然会写成：

```powershell
$block[$r - 1, $c - 1] = $value      # ❌
```

PowerShell 里**逗号运算符的优先级高于 `-`**，上式被解析成
`$r - (1, $c) - 1`，于是拿一个整数去减 `Object[]`，报出

```
方法调用失败，因为 [System.Object[]] 不包含名为"op_Subtraction"的方法。
```

这个报错**完全指不到真正的出错行**，极易误判。正确写法：

```powershell
$block[($r - 1), ($c - 1)] = $value  # ✅
```

实测代价：在压测脚手架里花了两轮排查，先误判成「`.ps1` 少了 UTF-8 BOM」
（本文件上面那条约束），改完纯 ASCII 后**报错一字不变**，才定位到优先级。

## 打包（已实测，2026-09-10）

入口是 `build.ps1`，产出 `dist\WalmartShelfAssistant\`（onedir，约 26 MB）。
**`.spec` 不入库**（已加进 `.gitignore`），参数写在 `build.ps1` 里以免漂移。

三条实测结论，改打包参数前先看：

1. **`app.py` 不需要任何冻结适配。** 实测冻结后
   `Path(__file__).resolve().parent` == `_internal`，而
   `--add-data "excel_mapper.ps1;."` 正好把脚本放进 `_internal\`，
   `MAPPER` 自然解析正确。**不要**去加 `sys._MEIPASS` 判断，那是多余的。
2. **目标电脑不需要装 Python。** 实测运行中的 exe 加载的是
   `_internal\python314.dll` / `tcl90.dll`，与系统 Python 无关。
3. **目标电脑必须装 Microsoft Excel。** 硬门槛，`excel_mapper.ps1` 走
   `New-Object -ComObject Excel.Application`，打包绕不过去。见 README。

`build.ps1` 末尾会断言 `_internal\excel_mapper.ps1` 存在——少了它程序能启动、
点「开始填充」才报错，属于最难排查的一类失败。`excel_ean.ps1` 同理：链页跑到
第④步才会失败，断言与 `--add-data` 必须同步保留（Win7 构建的 `$file` 清单里也有）。

`install.ps1` 把 `dist\` **复制**到 `%LOCALAPPDATA%\Programs\WalmartShelfAssistant\`
并在桌面建快捷方式（免管理员权限）。**刻意不用链接指向 `dist\`**：
`build.ps1` 每次删除重建 `dist\`，链接会让快捷方式在下次打包后失效。
`dist\` 不存在时 `install.ps1` 会自动先跑 `build.ps1`。

## 写 Tk 多线程测试必须用 mainloop()，不能用 update() 忙等

**只有当主线程阻塞在 `mainloop()` 里**（`_tkinter` 的 `dispatching` 已置位）、
跨线程的 `self.after(0, cb)` 才会被排队投递。主线程若只是循环调
`window.update()` 泵事件，工作线程里的 `self.after(...)` 会直接抛
`RuntimeError: main thread is not in main loop`，**回调永远送不到**。

实测代价：按 `update()` 忙等写的端到端测试，**超时 180 秒**，看起来像
「映射器挂死」；换成真实 `mainloop()` 后 12.5 秒跑完。
`app.py` 本身没问题——**是测试脚手架的问题**。

正确写法见 `tests/verify_ui_integration.py` 的 `_mainloop_until()`：
`after(0, poll)` 轮询 + 到点或到超时 `quit()`，在 `mainloop()` 里等。

## 测试工具

- `tests/probe_stage_profile.py` —— **阶段级耗时归因**（T150）。把映射器复制到临时
  目录并在每个 `$stage = ...` 处注入秒表，输出「启动 Excel / 读取文件 A / 读取模板
  副本 / 匹配并写入数据 / 写入追加数据 / 保存输出文件」的毫秒与占比；仓库里的产品
  代码不动。`--patch cellcache|calc` 可在临时副本上做 A/B 原型。
  用法 `py tests/probe_stage_profile.py --rows 1000,5000 [--fixture-dir <已有夹具目录>]`。
- `tests/compare_ooxml.py` —— 比较模板与输出的 OOXML 部件、数据验证、
  条件格式覆盖范围与公式。用法 `py tests/compare_ooxml.py <模板> <输出>`。
- `tests/make_formula_fixture.ps1` —— 生成含公式的模板夹具。
- `tests/make_multirow_fixture.ps1` —— 由 `A_sample.xls` 展开成 N 行夹具，
  `-BlankAt n` 制造空行，`-HideAt '3,5'` 隐藏指定行（**先写后藏**，藏起来的行
  仍持有值，所以映射器只能靠可见性跳过它）。列按**表头名**定位。
- `tests/verify_multirow.ps1` —— 生成夹具 → 跑映射器 → 逐格比对行序与行数。
  `-Rows 372` 为真实规模；`-RowMode All|Visible` 与 `-HideAt` 测隐藏行语义。
- `tests/verify_visible_rows.ps1` —— Codex 侧的独立实现，整块
  `UsedRange.Value2` 读入二维数组比对，与上一个工具路径不同，互为交叉验证。
- `tests/verify_autofilter.ps1` —— 对夹具施加**真实 AutoFilter**（README 让用户
  做的第一步），断言筛掉的行被跳过、唯一可见行落到目标。无参数直接跑。
- `tests/verify_alignment.ps1` —— 断言主线写入单元格为水平对齐「填充」，
  且表头区与写入区之外与模板**逐格一致**。改写入路径（`Get-ColumnBlock` /
  整块 `Range.Value2` 写入）后必跑。
  注：逐格的 `Set-CellValue` / `Get-CellValue` 已在 T139 删除（无任何调用点），
  `docs/CODE_REVIEW.md`、`docs/VERIFICATION_REPORT.md`、`HANDOFF.md` 里提到它们是
  历史记录，写入早已改为整块 `Value2`。
- `tests/smoke_completion_dialog.py` —— `CompletionDialog` 冒烟测试，
  用 `py` 跑。需可见桌面会话。
- `tests/verify_ui_integration.py` —— **GUI 与映射器的真实集成验证**（Claude 侧）。
  `tests/test_ui_layout.py` 把 `threading.Thread` patch 成 Mock，于是拼命令行、
  起子进程、解析 JSON、回填摘要那段**一行都没跑过**；这里真起 Excel 跑一遍，
  断言输出文件生成、摘要数字与映射器返回一致、控件恢复。另含「校验失败不留
  转圈」「重复点击被忽略」「状态栏随路径刷新」三例。约 16 秒，需 Excel。
- `tests/test_path_settings.py` —— 路径持久化的单元测试（Codex 侧）。
- `tests/verify_path_settings.py` —— 同一功能的**独立**边界验证（Claude 侧，
  与上一个角度不同）。两者都用
  `py -m unittest tests.<模块名> -v` 跑。

> 本仓库**没有装 pytest**，用 `unittest`。
- `tests/diag_cells.ps1` —— 读取指定单元格的公式与计算值，排查用。
- `tests/make_req02_fixture.ps1` + `tests/verify_req02.ps1` —— 自定义SKU 的合成夹具与独立验证，覆盖 Visible/All、两字段逐格一致、旧值清理、公式保留和原模板哈希。
