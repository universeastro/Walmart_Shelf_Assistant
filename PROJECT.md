> 当前界面方案名（2026-11-27，C19 改名与排序，C31 新增「一键生成」排第一）：**一键生成**（Triple02_05_010304）→ **上架全流程**（Chain01_03_04）→ **自定义SKU/物流数据**（Combo02_05）→ **商品基础数据**（Mainline）→ **获取价格数据**（Req03）→ **上传价格数据**（Req04）→ **自定义SKU**（Req02）→ **物流数据**（Req05）。上一版名称（2026-09-21：上架选品信息 / 自定义SKU / 代入价格计算 / 上架价格信息 / 填充物流信息，合并项「自定义SKU + 填充物流信息」）仅作为历史记录保留。下文历史记录及需求原文中的旧称不再改写，英文 profile、配置键与映射契约不变；当前操作说明见 README.md。

# 上传价格数据列格式契约（C41）：每列沿用模板同列格式，禁止串列（2026-11-28 用户确认）

**C41 用户裁决**：上传价格数据写出的数值列，**每一列的数字格式必须与模板里该列数据首行（第 7 行）一致**；K（Shipping Weight）、J（Selling Price）、CR（MSRP）在模板里是「常规」，不得被改成尺寸列的两位小数。写入的**值保持数值类型与原精度**（如 `10.236220472440944`），只由单元格格式决定显示为 `10.24`。

## 根因

旧实现只取一列的格式当“通用格式”：

```powershell
$req04FormatMapping = @($resolvedMappings | Where-Object { $_.Definition.Key -eq 'Length' })[0]
$req04FormatCell = $targetWs.Cells.Item($targetInfo.DataStart, $req04FormatMapping.Target.Column)
$req04NumberFormatLocal = [string]$req04FormatCell.NumberFormatLocal
$range.NumberFormatLocal = $req04NumberFormatLocal     # 套到全部七列
```

模板里 AN/AP/AT/AR 是 `0.00_);[红色](0.00)`、K/J/CR 是 `G/通用格式` 时，K/J/CR 被强行改成两位小数，与模板既有数据行不一致；换一份四列格式各不相同的模板还会互相串格式。

## 规则

1. **按列读取、按列写回**：对每个映射列读 `Cells.Item(DataStart, 该列)` 的 `NumberFormatLocal`，只写回自己那一列；读不到就保持模板原样，不阻断写入。
2. **不改值**：仍是 `Value2` 写入的数值，精度不截断；用户要的「数值类型」指这一点。
3. **模板要求（全店铺统一，2026-11-28 用户追加确认）**：格式由模板提供，程序不猜。**四个店铺记忆共用的三个模板文件**，`Product Content And Site Exp` 的第 7–16 行 AN/AP/AR/AT 一律为 `0.00_);[红色](0.00)`：

   | 模板文件 | 处理方式 |
   |---|---|
   | `QiDianSi商品上架模板_格式版.xlsx` | 由原模板复制生成（原模板四列是「常规」），`UsedRange` 仍为 16 行 |
   | `cuihuLUKA8商品上架模板.xlsx` | 模板本身四列已是目标格式，**未改动** |
   | `binjieZI商品上架模板_格式版.xlsx` | 由原模板复制生成（原模板四列是「常规」）；`binjieZI` 与 `inLunW` 两个记忆共用 |

   `settings.json` 的 `profiles.Mainline/Req04` 与 `path_memories.<店铺>.Mainline/Req04` 全部指向上述文件（`Mainline` 虽不写这七列，也一并指向，保证同一店铺只有一份模板）。改动前备份：`settings.json.bak_20261128_1939`（QiDianSi）、`settings.json.bak_20261128_1954`（binjieZI/inLunW）。

## 验收

- `tests/verify_req04.ps1` 的格式断言改为「与模板**同列**第 7 行一致」；用旧映射器跑该脚本在 `J10` 失败（`J10 未使用模板同列数值格式（J7）`），新代码 exit 0。
- `tests/verify_req04_constants.ps1` exit 0；unittest 177/177、`verify_ui_integration` + `verify_path_settings` 17/17、ruff 通过。
- 真机用格式版模板跑 921 行：AN `10.24`、AP `1.18`、AT `7.87`、AR `0.26`，K/J/CR 保持常规，底层值仍为 `10.236220472440944`。
- **全店铺核对（2026-11-28 追加）**：三份模板逐列查 r7/r10/r16 四列格式均为 `0.00_);[红色](0.00)`；三个店铺用各自真实素材实跑 Req04 — QiDianSi 921 行、cuihuLUKA8 2007 行、binjieZI 1386 行，四列显示均为两位小数，K/J/CR 保持常规。`inLunW` 与 `binjieZI` 共用同一模板与同一源文件，未重复跑。

# EAN 填充颜色契约（C36）：红黄蓝循环填充替代删除（2026-11-27 用户确认）

**C36 用户裁决**：EAN 文件 C 里的数据映射完成后，不再删除，改为**主题颜色填充**：① 只填充 EAN 那一列的单元格底色；② 颜色为标准红 `#FF0000`、黄 `#FFFF00`、蓝 `#0000FF`，按红→黄→蓝顺序循环；③ 同一批数据用同一种颜色；④ 相邻两批不能同色；⑤ 已填色的行视为历史已用，下一批从第一个未填色行开始取、跳过已填色行。

## 规则

1. **不删除、只填色**：`excel_ean.ps1` 的 `EntireRow.Delete()` 改为对取用行 EAN 列 `Interior.Color` 赋值。文件 C 数据只增不减，靠颜色区分「已用/未用」。
2. **颜色轮换**：三色循环 `红(255) → 黄(65535) → 蓝(16711680)`。下一批颜色 = 扫描文件 C 里**最后一个已填色行**的颜色，取循环中的下一色；全新文件 C 从红色开始。这样天然保证相邻两批不同色。
3. **已填色判定**：用 `Interior.ColorIndex`（未填充 = -4142 = xlNone）判断，不能用 `Interior.Color`——后者对白底返回 16777215，会误判为已填色。
4. **读取跳过已填色行**：遍历 EAN 列时，已填色行跳过（不计入可用、不校验其内容），未填色行才参与格式/空/重复校验并计入 `eanValues`。`eanAvailable`/`eanRemaining` 语义改为「未填色条数」。
5. **回滚**：填充是可逆的。输出保存失败时，把刚填色的行 `Interior.ColorIndex = -4142` 清掉再存文件 C，`rollback = 'restored'`。比原来的「插回删除的行」更简单安全。
6. **不足判断**：`未填色条数 < RowCount` 时走 `EAN_INSUFFICIENT` 拒绝，不改动任何文件。

## 验收标准

- `verify_ean.ps1` 新增 case E：连续两批，第一批填红、第二批填黄（相邻不同色），已填色行被跳过、未覆盖历史。全量 exit 0。
- `excel_ean.ps1` 返回 JSON 新增 `fillColor`（红/黄/蓝）字段，`eanRemaining` = 剩余未填色条数。

## 取代关系

本契约**取代 C18 ④**（物理删除已用行）与 **C26**（取消备份）的「删除」执行方式；C26「不留磁盘备份」仍然有效（填充同样不留备份，回滚靠清色）。C18 的其余裁决（按行顺序 1:1 分配、仅本批新增行、13 位原样文本、富余只取 N 条、不足整链失败）不变。

---

# 输出默认路径契约（C37 / C43）：跟随文件 A 目录、默认名一律带「_已填充」、禁止覆盖输入

**C37 用户裁决**：链页（上架全流程）与一键生成页的「输出文件」默认值 = **文件 A 所在目录 + 文件 D（上架模板）的文件名与扩展名**。理由：用户希望全部产物（中间产物、最终输出）都落在本次任务的文件夹里；输出本身是填充后的模板，与模板同名最直观。

> **C43 修订（2026-12-11 用户裁决）**：默认名不再与模板完全同名，而是 **`<模板主名>_已填充<扩展名>`**，目录仍跟随文件 A。原规则下 A 与模板同目录时派生值正好等于模板本身，开跑必被「输出不能覆盖输入」拦下，等于每次都要手工改名；C42 曾在冲突时自动加后缀，C43 改为**一律带后缀**，这种重合在结构上就不存在了。理由是产物一眼可辨是填充结果，且不再依赖条件判断。
>
> 本条与 C35、C38 一样是**补登记**：代码早已按此实现并经用户确认，但 `PROJECT.md` 一直没写条目，只有 `app.py` 的注释在引用 `C35/C37`。补登记后，注释引用才有出处。

## 规则

1. **默认值只在「空」或「仍属自动生成」时重算**（2026-11-28 T146 修订，T148 补强）：输出框区分「自动生成」与「用户手填」两种来源（`_output_auto` / `_chain_output_auto`）。自动生成的值在换模板（文件 B / 文件 D）或换文件 A 目录时随之重算；用户手填、浏览选定、拖入的值一律不覆盖。文件 A 或文件 D 缺任一项时，仅清空**自动生成**的输出，手填值保留。
   - 修订原因：原规则「非空一律不动」导致换模板后输出仍是旧名字。扩展名不同会被开跑前校验拦住；**扩展名相同则更隐蔽——校验只比扩展名，程序会静默写到旧模板名（甚至上一批次）的文件里**，与「输出 = 模板同名」的不变量直接冲突。
   - **T148 补强（重启后的识别）**：`_output_auto` 这类标记只活在本次会话里。从 `settings.json` 读回的输出（无店铺记忆的旧式配置）没有标记，若只看标记就会把它当成手填，换模板时又退回「输出不跟着走」。因此再加一条判据：`_last_default_output` / `_last_chain_default` 记住「上一次按规则算出的默认值」，现值等于它即视为自动值。**两条判据是「或」的关系**，缺一条都会让某一类场景失效。
2. **触发时机**：文件 B / 文件 D 变量变化（`_target_changed` → `_set_default_output`；链页经 `_mark_paths_dirty` → `_update_chain_final_output`）、**文件 A 变量变化**（`_source_changed` → `_set_default_output`，只换目录时输出目录要跟着走，否则新批次的选品会被写进旧批次目录）、进入链页 / 一键生成页（`_show_profile_page`）、选完 A 或 B/D（`_choose_target` / `_choose_chain_path` 等）、以及 `_regenerate_default_outputs()`。
3. **开跑前必须拦「输出 == 输入」**：`_chain_input_files()` 列出 A / B（价格模板）/ C / D，`_chain_output_conflict()` 用 `resolve()` 做同一性判断（兼容相对路径、大小写、短路径）。冲突时的报错要**点名是哪一个输入**，不能只说「不能覆盖 A、B、C、D」。
4. **中间产物同样按 C43 命名**：中间产物名 = 「文件 B（价格模板）主名 + `_已填充` + 扩展名」、落在文件 A 目录。带后缀后它与价格模板本身结构上不会重合，C37 那条「第②步写坏价格模板」的隐患从根上消失；同名校验保留作兜底。链页与一键生成页的 ① 都仍要在开跑前拒绝任何重合。
5. **为什么必须前置**：不拦的话，第③步才在 `Assert-WriteRegion` 失败，前两步白跑几分钟，且报错不指向真正原因。
6. **派生值命名规则（C43，2026-12-11 用户裁决）**：`_default_output_for` / `_chain_default_output` 统一经 `_derived_output_path()` → `filled_output_name()` 派生，结果恒为「A 目录 + 模板主名 + `_已填充` + 扩展名」。
   - **幂等**：模板主名已以 `_已填充` 结尾时原样沿用，不叠加（拿上次产物当模板继续跑不会累积成 `X_已填充_已填充`）。
   - **手填值不受影响**：用户手选/手填的输出撞上输入仍照第 3 条拦截，报错文案明确说明「这个文件名是你填写的」。
   - **老配置兼容**：升级前存的输出是旧规则派生值（模板名本身、无后缀），加载与重算时经 `legacy_output_path()` 识别为派生值，自动升成新名字；否则它会被当成手填值，换模板不再跟随。

## 验收标准

- `test_chain_default_output_auto_deconflicts_in_same_directory`：A 与 D 同目录 → 默认输出为「B模板01_已填充.xlsx」、落在 A 目录，不等于 D。
- `test_chain_rejects_manual_output_equal_to_template`：手填输出 == 文件 D 时 `_run_chain_mapping` 起线程前仍拒绝，提示里含「文件 D（上架模板）」（C37 手填拦截保留）。
- `test_auto_output_follows_new_template_name_and_extension`：换文件 B（同扩展名、不同扩展名各一次）后默认名/扩展名跟随新模板（名带 `_已填充`），目录仍是文件 A 目录。
- `test_default_output_suffix_is_idempotent`：模板主名已带 `_已填充` 时原样沿用，不叠加；无扩展名的模板不产出多余的点。
- `test_manual_output_survives_template_change`：手填输出名在换模板后不变。
- `test_auto_output_follows_source_directory`：只换文件 A（同名文件换到新批次目录）时，默认输出的**目录**跟随新 A；手填值不随目录漂移。
- `test_restored_default_output_still_follows_after_restart`：旧式配置重启后读回的**旧规则派生值**被认作派生值，换模板时跟随并升级为新名字（C43 兼容）。
- `test_chain_final_output_follows_new_template` / `test_chain_final_output_follows_source_even_when_manual`：链页最终输出同样区分自动与手填。
- `test_triple_chain_default_output_auto_deconflicts_in_same_directory`：一键生成页同一布局下默认名带后缀，`_collect_triple_chain_job` 正常打包、无错误。
- `test_triple_chain_rejects_manual_output_equal_to_template`：一键生成页手填输出 == 文件 D 时 `_collect_triple_chain_job` 返回错误、不返回 job。
- `test_chain_middle_output_gets_filled_suffix`：价格模板与 A 同目录时，中间产物名带 `_已填充`、不撞模板，流程正常启动。
- `test_chain_rejects_middle_output_collision`：价格模板本身已叫 `X_已填充` 时幂等让中间产物撞上它，仍按 C37 拒绝。

---

# 不再由应用侧清扫 Excel 契约（C45）：彻底移除自动清扫（2026-12-17 用户确认）

**C45 用户裁决（2026-12-17）**：填充结束后不再由助手应用主动清理任何 Excel 进程。理由：应用侧清扫只认本批时间窗内的 `/automation`、`/restore`，识别不了 Office 崩溃约 10 秒后自动拉起的无参数 `EXCEL.EXE` 开始屏幕，且在批次结束瞬间强杀正在退出的 Excel 反而可能打断退出、诱发崩溃重启；用户明确目标是「不再弹出 Excel 开始屏幕窗口与任务栏图标」。

## 规则

1. **只依赖脚本自身干净退出**：保留 C44 第 1 条并加强为 C46——`excel_mapper.ps1` / `excel_ean.ps1` 的 `finally` 必须先把工作表/区域/工作簿引用全部释放（清空脚本作用域内的 COM 引用），GC 之后才 `Quit()`、释放 Application，再 GC（实测单次、3 路并发均 0 残留、0 崩溃）。
2. **应用侧清扫整体移除**：删除 `EXCEL_SWEEP_SCRIPT`、`build_excel_sweep_command()`、`_sweep_excel_leftovers()` / `_sweep_excel_leftovers_worker()`、`_batch_started_at`、`_excel_runs_started` 及全部调用点（`_set_busy_ui`、`_restore_idle_ui`、`_run_subprocess_with_timeout`、`destroy`）；`destroy()` 不再 `withdraw()`，恢复「终止在途子进程 → 保存路径 → 销毁窗口」。
3. **不碰用户 Excel**：应用不主动终止任何 `EXCEL.EXE`（含用户自己打开的、Office 恢复拉起的）。
4. **保留 `_terminate_active_subprocesses`**：关窗时终止在途 `powershell.exe` 的逻辑不变。
5. **残留风险**：若 Office 自身在退出时崩溃，仍会自动重启无参数 Excel 开始屏幕——这属于 Office 崩溃恢复，应用不再兜底；若再次复现另行处理。
6. **取代关系**：C45 取代 C44 第 2–6 条（应用侧清扫）；C44 第 1、7 条（脚本退出顺序、助手窗口行为不变）继续有效。

## 验收标准

- `unittest` 全量通过（删除 `tests/test_excel_cleanup.py` 4 条）；`tests/verify_excel_cleanup.py` 同步删除。
- 代码中无 `_sweep_excel_leftovers` / `EXCEL_SWEEP_SCRIPT` / `build_excel_sweep_command` / `_batch_started_at` / `_excel_runs_started` 残留。
- 真实 Excel 实测：单次与并发填充结束后连续观察 ≥30 秒，`EXCEL.EXE` 计数 0、无 Excel 窗口/任务栏图标。

---

# 自动化 Excel 退出顺序契约（C46）：Quit 前清空脚本作用域全部 COM 引用（2026-12-17）

**C46 裁决**：任何直接经 COM 驱动 Excel 的 PowerShell 脚本（生产脚本 `excel_ean.ps1`、`excel_mapper.ps1`，以及 `tests/` 下的 verify / probe / fixture 脚本）在 `Quit()` 之前必须**释放全部子对象引用**（Workbook / Worksheet / Range / Cells，含已 `Close()` 的对象与链式临时对象）；否则 EXCEL.EXE 会在 `Quit()` 约 9–11 秒后崩溃（事件日志 `ntdll.dll 0xc0000409` / `combase.dll 0xc0000005` / `VBE7.DLL_unloaded 0xc0000005`），Office 崩溃恢复随即拉起无参数可见「开始屏幕」，这就是填充结束后仍弹 Excel 开始屏幕的根因之一。

## 根因（2026-12-17 实测）

- 复现：`verify_req02.ps1` 每次运行都产生 2–5 次 EXCEL.EXE 崩溃；`excel_ean.ps1` 单独运行每次 1 次崩溃；崩溃均在该 Excel 会话 `Quit()` 后约 9–11 秒发生。
- 对照实验：同一份簿「显式 Release 子对象 → Quit → Release Application」→ 0 崩溃、0 残留；「只 Close 工作簿、脚本变量仍持有 Worksheet/Workbook 引用就 Quit」→ 必崩。**已 Close 的 worksheet 引用同样致命**，且 Close 之后无法再用 `.Application` 判定归属。
- `excel_ean.ps1` 旧 `finally` 只释放 `$outputWb`、`$eanWb` 与 `$excel`，`$targetWs` / `$eanWs` / `$lastCell` / `$targetUsed` 等仍活着 → 第④步每次运行都会崩一次后被 Office 拉起开始屏幕。

## 规则

1. **顺序固定**：清空调用者作用域全部 COM 引用 →（不保存地关闭仍打开的工作簿）→ 在 Excel 仍存活时 `[GC]::Collect(); [GC]::WaitForPendingFinalizers()` ×2 → `Quit()` → 释放 Application → 再 GC ×2。
2. **测试脚本统一经 `tests/_excel_test_session.ps1`**：`New-TestExcel` 创建、`Stop-TestExcel` 结束（清空调用者脚本作用域全部 COM 引用，含数组元素与已 Close 对象）；裸 `[Marshal]::ReleaseComObject(...)` 一律改用 `Release-TestComObject`（`$null` 安全）。
3. **生产脚本内联同款清理**：`excel_ean.ps1` 的 `Stop-ExcelApplication` 在 `finally` 中调用；`excel_mapper.ps1` 保留既有「先释放再 Quit」并在同一顺序上收尾。不得在 `Quit()` 之后访问任何 Excel 对象。
4. **不依赖应用侧清扫**（C45 继续有效）：只把脚本自身退出做干净，不主动终止任何 Excel。

## 验收标准

- `tests/verify_req02.ps1`、`verify_ean.ps1`、`excel_ean.ps1` 单独运行后 15 秒窗口内 Excel 应用错误事件数为 0、`EXCEL.EXE` 计数为 0。
- 13 个黑箱验证脚本全部 exit 0 且全程 Excel 崩溃事件数为 0（T162 实测）。
- 全量 unittest 192/192；`verify_ui_integration` 8/8；`e2e_t101_floating_windows.py` PASS。

---

# 填充结束后的 Excel 残留契约（C44）：不得留下可见窗口或后台实例（第 2–6 条已由 C45 取代）

**C44 用户裁决（2026-12-11）**：填充完成后，屏幕上不得再出现 Excel 窗口（尤其是停在「下午好 / 新建」开始屏幕的那一个），后台也不得留下 Excel 进程；**助手窗口本身保持原样**（不自动关闭、不最小化）。

## 现象与根因

- 现象：一次填充跑完，前台浮起一个标题为 `Excel` 的开始屏幕，助手窗口仍在原位。
- 现场证据（2026-12-11 14:05）：`EXCEL.EXE /automation -Embedding` 三个（12:12:45 / 12:13:16 / 12:13:24）——COM 起的隐藏实例在 `Quit()` 后没有退出；`EXCEL.EXE /restore` 一个（14:03:16，父进程已退出）——Office 的异常关闭恢复把 Excel 重新拉起，没有工作簿可恢复，就停在开始屏幕。
- 根因两条：① 脚本 `finally` 里先 `Quit()`、后 `ReleaseComObject()`，工作表/区域引用仍活，Excel 判定不能退出，进程留在后台；② 残留实例被强制结束后，Windows 的 Office 恢复机制以 `/restore` 拉起可见窗口。

## 规则

1. **脚本侧先释放、再 Quit**（`excel_mapper.ps1` / `excel_ean.ps1` 的 `finally`）：关闭全部工作簿 → 逐个 `ReleaseComObject` 工作表/区域/工作簿 → `Quit()` → 释放 `$excel` → `GC.Collect`。顺序不能反。
2. **应用侧任务级清扫**（`_sweep_excel_leftovers`）：`_set_busy_ui` 记录本批开始时间；整批结算（`_restore_idle_ui`）后异步清扫一次，关窗（`destroy`）时同步清扫一次（进程马上退出，后台线程来不及）。
3. **清扫只认本批窗口**（`build_excel_sweep_command`）：只处理创建时间 ≥ 本批开始时间的 `EXCEL.EXE`。第 1 轮清 `/automation`（且创建时间早于清扫开始，避免误杀用户刚点的下一批）；第 2 轮清 `/restore` 恢复窗口。
4. **绝不碰用户自己的 Excel**：早于本批创建的实例一律不动；只匹配 `/automation` 与 `/restore` 两个自动化特征，普通启动的 Excel 永不命中。
5. **没跑过 PowerShell 就不扫**：`_excel_runs_started` 计数为 0（校验失败、测试里线程被 patch）时直接返回。
6. **清扫失败不影响结果**：`subprocess.run` 超时 20s、异常全吞；清扫只是收尾兜底，不得改动已经完成的填充结论。
7. **助手窗口行为不变**：不清空界面、不自动关闭、不最小化（用户 2026-12-11 明确选择「保持现状不动」）。

## 验收标准

- `test_sweep_command_only_cleans_this_batch`：清扫命令带本批时间戳，含 `/automation`、`/restore`、`Stop-Process`，无未替换的 `{since}`。
- `test_validation_failure_does_not_sweep`：本批没起过 PowerShell → 不启动清扫。
- `test_batch_end_sweeps_once`：整批结束只扫一次，参数为本批开始时间，扫完计数归零。
- `test_close_window_sweeps_synchronously`：关窗路径同步清扫。
- 黑箱 `tests/verify_excel_cleanup.py`：`since` 晚于实例 → 该实例保留（PASS）；`since` 早于实例 → 被清掉（PASS）。
- 真实映射回归：`excel_mapper.ps1` 直接调用 `rowsWritten=1 / mappings=12`、结束后 `EXCEL.EXE` 计数 0；`verify_mapping.ps1` match=12 mismatch=0；`verify_ean.ps1` PASSED。

---

# 可滚动区域滚轮契约（C38）：框内任意位置可滚，按坐标命中（2026-11-28 补登记）

**C38 用户裁决**：「内容溢出、带滚动条」的区域，鼠标停在框内**任意位置**滚轮即可上下滑动（输入框 / 下拉框 / 标签 / 分组边框 / 空白处），右侧滚动条保留不动。

## 规则

1. **逐控件绑定不足以覆盖**：Tk 在 Windows 上把滚轮事件发给**焦点控件**而非鼠标下的控件，焦点在滚动区外时框内滚轮失效。因此新增全局兜底 `_global_mousewheel` + `bind_all("<MouseWheel>", ..., add="+")`。
2. **命中顺序**：先用 `winfo_containing(event.x_root, event.y_root)` 取鼠标下的控件，取不到才回退 `event.widget`。反过来（T133 修的那次）会让「焦点在滚动区外、鼠标在框内」的目标场景继续失效。
3. **只处理已知画布**：链页 / 一键生成 / 首栏三个常量画布、主页面 `page_canvas`。其它区域返回 `None` 放行，日志 Text 与下拉框保留自带滚动。
4. **不可滚动时放行**：画布没有可滚动空间（`_canvas_scrollable` 为 False）时返回 `None` 而不是 `break`，让事件继续冒泡，别把别的控件的滚动一起吞掉。
5. **可滚性以内容高度为准，不看滚动条是否显示**（2026-11-28 修）：视口高度与 `scrollregion` 靠 `<Configure>` 维护，启动或切页时事件顺序会留下「内容 741px、`scrollregion` 还是 186px、滚动条被 `grid_remove` 掉」的组合；旧实现里 `_scroll_page_view` / `_global_mousewheel` 都以 `page_scrollbar.winfo_manager()` 判断，遇到这种状态直接放行——文件区怎么滚都不动，且没有新事件来纠正。现在统一走 `_sync_page_scroll_area()`：先按当前页 `winfo_reqheight()` 修好 `scrollregion` 与滚动条，再决定能不能滚；`_fit_page_viewport()` 在推不出可用高度（窗口过矮）时也不再直接 return，而是只对齐滚动范围。启动时补一次 `after_idle(self._fit_page_viewport)`，`destroy()` 里 `after_cancel` 掉，避免销毁后触发 Tcl「invalid command name」。

## 验收标准

- `probe_wheel_scroll.py` 7/7（含「日志 Text 滚轮放行」一条）。
- `tests/test_page_scroll.py` 5/5：滚动条被误隐藏 + `scrollregion` 停在旧值时，滚轮仍能滚并顺手恢复滚动条；内容不超出时放行不吞事件；`_page_cavity()` 返回 None 时滚动范围仍跟当前页一致。
- 新增可滚动区域时，滚动目标画布要同时覆盖容器、内部 label、entry 与画布空白处四个位置。

---

# EAN 不足时保留已有输出契约（C35）：last_output 指向最终输出（2026-11-27 补登记）

**C35 用户裁决**：第④步因 EAN 不足失败时，前三个过程已经把结果写进最终输出文件，这些产物**保留**，界面文案为「前三个过程的输出已保留」。

## 规则

1. **`last_output` 指向 final_output**：EAN 不足分支把 `self.last_output` 与 `_profile_last_outputs[CHAIN_LABEL]` 设为 `Path(final_output).resolve()`，「打开输出位置」按钮保持可用——否则文案说「已保留」但按钮是灰的，用户找不到产物。
2. **其它失败一律清空**：EAN 不足之外的任何失败都把 `last_output` 置 None，因为中途失败时输出可能是半成品，不应引导用户去打开。
3. **判定依据是错误码**：只认 `errorCode == "EAN_INSUFFICIENT"`，不靠 message 文案匹配。

## 验收标准

- `test_finish_chain_shows_ean_shortage_message`：EAN 不足时 `last_output` 等于 final_output、按钮可用、文案含「输出已保留」。

---

# 一键生成任务顺序契约（C32）：① 上架全流程 → ② 自定义SKU → ③ 物流数据（2026-11-27 用户确认）

**C32 用户裁决**：调整「一键生成」页三个任务的上下顺序为 ① 上架全流程、② 自定义SKU、③ 物流数据（C31 原为 ① 自定义SKU、② 物流数据、③ 上架全流程）。

## 规则

1. **只改界面顺序与标题序号**：三个区块的变量绑定、分隔线数量、就绪判定、并行执行全部不变（原本写在这里的「行内物流常量折叠」已于 2026-11-28 按 C39 删除，见 C32 同节第 5 条）。并行执行本身无先后，改的只是页面展示顺序与报错/日志里的「① ② ③」指代。
2. **序号连带的文案要一起改**：`_triple_cross_checks` 的输入/输出互斥报错、「① 最终输出已存在…」日志、`_collect_triple_chain_job` / `_run_triple_mapping` 的 docstring 里的序号，都从旧的「③=上架全流程」改成「①=上架全流程」。漏一处就会出现「界面上架全流程是 ①，报错却写 ③」的错位。
3. **`TRIPLE_TASKS` 顺序**：登记元组改成 `(CHAIN_LABEL, "自定义SKU", "物流数据")`，与页面一致（并行执行不依赖它，但日志「开始一键生成：A + B + C」按字典插入序展示，`_run_triple_mapping` 里先插 CHAIN 再插另外两个）。

## 验收标准

- 三个区块标题自上而下 = ① 上架全流程 / ② 自定义SKU / ③ 物流数据（`test_triple_task_order_is_chain_then_sku_then_shipping`，递归扫 Label）。
- 全量 unittest 157 项；`e2e_t101` PASS；`probe_ui_tier_a` 38/38。

---

# 常量列共享契约（C33）：同店三组常量各只有一份变量，多页同步（2026-11-27 用户确认）

**C33 用户裁决**：「同一店铺的任一方案的常量列变化时，其他方案如有相对应的常量列，则同时变化」。经查，代码**已实现**此行为（常量随店铺记忆隔离 + 同店多页共用同一份变量），本契约把这条「代码事实」提升为显式约定，并补聚焦测试锁定。

## 现状（已实现，无需新逻辑）

1. **三组常量各只有一份变量**：
   - 商品基础数据 22 项 → `_mainline_constant_vars`
   - 上传价格数据 4 项 → `_req04_unit_vars`
   - 物流数据 3 项 → `_profile_req05_vars["物流数据"]`

   单方案页、合并页（行内物流常量）、链页（两组）、一键生成页（三组）的输入框**都绑这同一份变量**，所以「在一键生成页填 BrandName，切到商品基础数据页，值已经在」。

2. **常量随店铺记忆隔离**：`_memory_constant_groups` 返回上面三组，`_snapshot_memory` 把它们写进每个店铺条目，`_load_path_memories` / `_apply_memory_paths` 切店铺时读回。所以「店铺 A 填的常量」与「店铺 B 填的常量」是两套，切店铺跟着换（与路径一致）。

3. **旧配置的迁移**：`_load_path_memories` 里，旧记忆只有路径没有常量时，从 `profiles` 里的共享常量继承一次并标脏。

## 规则

1. **不要给任何组合页单独造常量变量**：一键生成页、链页的常量必须继续绑 `_mainline_constant_vars` / `_req04_unit_vars` / `_profile_req05_vars["物流数据"]`，否则「同店多页同步」立刻失效。`test_triple_constants_share_the_single_profile_variables` 会拦。
2. **新增常量字段**时，若它属于这三组之一，只改 `MAINLINE_CONSTANT_FIELDS` / `REQ04_UNIT_FIELDS` / `REQ05_FIELDS` 与对应变量表；`_memory_constant_groups` 无需动（它已覆盖三组）。
3. **`自定义SKU`、`获取价格数据` 没有常量列**，这是既定的（它们不写批次常量），不是遗漏。

## 验收标准

- 一键生成页三组常量与单方案页是同一份变量对象（`test_triple_constants_share_the_single_profile_variables`，含重启持久化）。
- 既有 `test_constants_are_independent_for_all_groups_and_survive_restart`、`test_old_memories_inherit_shared_constants_once_and_empty_is_preserved` 等 4 个用例继续通过（它们已覆盖「切店铺常量跟着换」）。

---

# 一键生成常量弹窗高度契约（C34）：只露第一组，与上架全流程同策略（2026-11-27 用户确认）

**C34 用户裁决**：「一键生成」常量列弹窗的窗口高度，以「打开时只能完整看到第一组（商品基础数据 22 项），其余组靠滑动窗口查看」为准，与「上架全流程」弹窗的行为一致。

## 规则

1. **`CONSTANTS_WINDOW_SIZE["一键生成"] = (900, 560)`**（原为 680）。560 下画布高 478px，正好夹在第一组 bottom（475px）与第二组 top（481px）之间：第一组完整可见，② 上传价格数据、③ 物流数据完全藏到滚动区下方。
2. **为什么能直接对齐链页的高度**：一键生成三组的前两组几何与链页完全相同（① 组 bottom 475、② 组 top 481，实测）；它只比链页多第三组，第三组在 588px 之后，本来就超出 560 的视口。所以「只露第一组」对一键生成与链页是同一个数值。
3. **不改**：分组标题格式、说明行、滚轮/滚动条绑定、宽度 900、居中——这些本就与链页一致。改动仅 `CONSTANTS_WINDOW_SIZE` 一个值（含注释）。

## 验收标准

- 打开「一键生成」常量弹窗：窗口 900×560，第一组 22 项完整可见，第二、三组不出现在初始视口内，右侧竖向滚动条可下滑查看（截图 `%TEMP%\t126\triple_constants_560.png` 核对）。
- 全量 unittest 157/157；`measure_ui_budget` PASS；`verify_path_settings` 9/9。

---

# 一键生成契约（C31）：三任务并行、排第一、常量三组、滑窗（2026-11-27 用户确认）

**C31 用户裁决**：① 新增方案「一键生成」，排在方案顺序**第一**（也是启动默认页）；② 页面 = 顶部一行共用「文件 A（初始数据）」+ 三个任务竖排，任务之间用一条分隔线隔开；③ 点「开始填充」三个任务**并行**执行；④ 三任务 = ① 自定义SKU + ② 物流数据 + ③ 上架全流程（四步串行，**含** EAN 分配）；⑤ 常量列在「商品基础数据 22 + 上传价格数据 4」后面追加「物流数据 3」项，共 29 项；⑥ 页面放不下时**竖向滚动**（滑窗）；⑦ 一个任务失败不影响其余两个。

> **C32 取代本条裁决④的排列**：三个任务的上下顺序改为 ① 上架全流程 → ② 自定义SKU → ③ 物流数据，任务集合与「③ 含 EAN」不变。

## 数据归属（无第二套配置）

九个输入框全部绑到既有方案那一份变量，`settings.json` 结构不变、无迁移：

| 位置 | 绑定 |
|---|---|
| 共用文件 A | `商品基础数据.source` |
| ① B / 输出 / 范围 | `自定义SKU.target / output / row_mode` |
| ② B / 输出 / 范围 / 3 常量 | `物流数据.target / output / row_mode / req05` |
| ③ B（价格模板） | `获取价格数据.target` |
| ③ C（EAN） | `chain_ean_var` |
| ③ D（上架模板） | `商品基础数据.target` |
| ③ 最终输出 | `chain_final_output_var`（与链页同一份） |
| ③ 范围 | `商品基础数据.row_mode` |

## 规则

1. **共用 A 只在用户操作时同步**：① ② 的 source 在「编辑本页 A 那一行（键入/粘贴/失焦/浏览/拖放）」与「开跑前」两个时刻被覆盖；**不在**进页/切页/启动时同步——否则打开程序就会把 ① ② 各自保存的 source 静默覆盖掉，破坏「五个单方案路径各自独立」（C23）的承诺。进页只补最终输出默认值。
2. **执行 = 三个线程**：① ② 走 `_run_worker`，③ 走 `_run_chain_worker(job_id=CHAIN_LABEL)`。③ 的四步结果被 `_finish_chain_job` 压成一个 payload 交给 `_finish_parallel`，所以进度「已完成 N/3」、部分失败、界面恢复都复用合并页那套。
3. **失败语义 = 其余继续**：`_finish_parallel` 逐个结算，全部结束才 `_show_parallel_summary`；汇总文案按实际条数（`3 个任务均已完成`）。
4. **校验（开跑前一次拦下）**：九框齐备；三输出两两不同；任一输出不得落在六个输入（A、①B、②B、③B/C/D）或③中间产物上；文件 C 可写；路径不含方括号。①② 输出已存在时沿用「替换/继续写入」弹窗，③ 的第①步本就是替换生成。
5. **常量三组**：常量列弹窗新增「一键生成 常量列」面板，顺序 ① 商品基础数据(22) → ② 上传价格数据(4) → ③ 物流数据(3)，共用一根竖向滚动条；计数「商品基础数据 已填 x/22 · 上传价格数据 已填 x/4 · 物流数据 已填 x/3」。
   - **2026-11-28 用户裁决（C39）**：页面上 ③ 标题右侧的「▶ 物流数据 常量列（已填 n/3）」按钮**及其行内面板已删除**，③ 标题外观与 ② 一致（纯 Label）。理由：同一份物流常量已完整出现在「常量列」浮窗里，页面上再放一份是重复，用户会误以为要填两处。物流常量只在浮窗里填，绑定变量不变（`_profile_req05_vars["物流数据"]`），已填值不受影响。**合并页（C13）② 标题右侧的同类按钮不受影响，仍保留**。
6. **滑窗**：页面跑在 `page_canvas` 里，内容超视口自动出滚动条、滚轮已绑（`_bind_page_wheel`）。720×620 下必然滚动，属预期行为。
7. **新页与 C28 的关系**：`PROFILE_ORDER` 首位换成 `TRIPLE_LABEL`，`PROFILE_ORDER[0]` 即默认页——C28「停第一页」的机制不变，只是第一项变了。

## 验收标准

- 下拉八项、首位「一键生成」；启动默认停本页（`test_triple_page_is_first_and_builds_nine_entries`）。
- 九框全空 → 全橙框 + 状态「请补全…」；填齐 → 全白 + 「就绪（三个任务将同时执行）」（`test_triple_ready_requires_all_nine_and_marks_missing`）。
- ③ 打包四步、kind=chain（`test_triple_chain_job_packs_four_steps`）；输出互撞被拦（`test_triple_cross_check_rejects_shared_output`）。
- 开跑登记 3 个任务、起 3 个线程（`test_run_triple_spawns_three_jobs`）。
- 常量面板三组 22/4/3（`test_triple_constants_panel_has_three_groups`）。
- 全量 unittest 155 项；`measure_ui_budget` PASS；`verify_path_settings` 9/9；`e2e_t101` PASS；`probe_ui_tier_a` 38/38。

---

# 合并页 B 行统一契约（C30）：① 改叫「（自定义模板）」，两张表合成一张（2026-11-27 用户确认）

**C30 用户裁决**：① 把合并页 ① 的「文件 B（自定义SKU）」改名为「文件 B（自定义模板）」，与单方案页一致；② 改名后两张标签表内容完全重合，按方案 A **合并成一张** `TARGET_LABELS`，删除 `COMBO_TARGET_LABELS`。

## 背景

C27 第①条曾要求合并页 ① 单叫「（自定义SKU）」、与单方案页「（自定义模板）」刻意不同，为此单列了一张 `COMBO_TARGET_LABELS`。用户现在改为统一，差异消失，两张表变成 100% 重复。

## 规则

1. **唯一来源**：B 行文案只由 `TARGET_LABELS`（5 条）决定。`COMBO_TARGET_LABELS` 已删除，**不要**再为合并页单独造表；将来若某页确实需要第三种叫法，再拆，且要先拿到用户裁决。
2. **两条路径查同一张表**：`_build_combo_page`（合并页 ①②）与 `_collect_parallel_job`（合并页校验）都改成 `TARGET_LABELS[label]`；单方案页 `_build_single_profile_page` 与 `run_mapping` 本来就查它。
3. **表里不需要 `COMBO_LABEL` 键**：`run_mapping` 在 `_active_profile_label == COMBO_LABEL` 时就 `return` 转去 `_run_parallel_mapping()`，`TARGET_LABELS[self._active_profile_label]` 永远拿不到组合页标签。加这个键反而让「本表按方案索引还是按页面索引」变含糊。
4. **链页与其余方案不动**：链页 B=价格模板、D=上架模板，「文件 D（上架模板）」保持原样。
5. **列宽零变化**：「文件 B（自定义SKU）」与「文件 B（自定义模板）」实测都是 129px（A 行 117px）。合并页输入框位置、宽度完全不变，`test_all_path_rows_share_one_grid_column` 仍靠「五行同属一张 grid」兜底。
6. **报错前缀随表**：合并页现在读作「自定义SKU 文件 B（自定义模板）：未填写路径」，重复感比原来轻（原来的「自定义SKU 文件 B（自定义SKU）」）。

## 验收标准

- 合并页 ① 的 B 行显示「文件 B（自定义模板）」，② 仍是「文件 B（物流模板）」。
- 七个方案页的 B 行文案全部等于 `TARGET_LABELS` 对应值（`test_every_profile_labels_file_b_by_its_template`，合并页从同一张表取期望）。
- 合并页五行输入框 `winfo_x()` / `winfo_width()` 完全一致（实测 151 / 761）。
- 全量 unittest 148 项；`measure_ui_budget` PASS；`verify_path_settings` 9/9；`e2e_t101` PASS。
- `app.py` 内不再出现 `COMBO_TARGET_LABELS` 标识符（只在注释里留一句历史说明）。

---

# 路径框缺项样式统一契约（C29）：链页「输出文件」也走 Missing.TEntry（2026-11-27 用户确认）

**C29 用户裁决**：① 上架全流程页最后一行「输出文件」的输入框，改成和上面四行**同一套规则**——留空显示橙色缺项框（`Missing.TEntry`：边 `#b45309`、底 `#fff8eb`），填了就回白底灰框（`TEntry`）；② 输出文件同时纳入「就绪」判断与提示，消除「橙框 + 就绪」的自相矛盾。

## 背景

全程序只有这一个框没跟上规则。它用 `register=False` 创建（不属 `PATH_KEYS`），既不在 `_path_vars` 的遍历里，也不在 `_refresh_ready_status` 的链页特例（`ean`、`price_target`）里，于是永久停在 ttk 默认样式：同一页四行橙框、最后一行灰框。又因为 `chain_final_output_var` 上没有 trace，「文件 D 填好后自动命名」这一步也不会让它变样。

## 规则

1. **样式判定只有一个地方**：`_refresh_ready_status`。链页特例必须同时包含 `ean`、`price_target`、`final_output` 三项，判断口径统一为「`value.strip()` 为空 → `Missing.TEntry`，否则 `TEntry`」。
2. **`chain_final_output_var` 必须有写回调**（`_on_chain_output_changed`）：`_mark_paths_dirty` 的刷新发生在 `_update_chain_final_output()` 赋值**之前**，光靠它会让边框慢一拍。回调与 `_mark_paths_dirty` 用同一守卫（`self.running` 时不刷、`status_label` 未建时不刷），避免运行中覆盖进度文字。
3. **就绪口径含输出文件**：`ready` 要 A、B（价格模板）、C、D（上架模板）与最终输出五项齐备；未齐时状态写「请补全文件 A、文件 B、文件 C、文件 D 和输出文件」。开跑前校验本来就拦空输出，两者口径必须一致。
4. **`self._path_vars` 的 `output` 不是链页这一行**：链页复用「商品基础数据」的变量字典，那个 `output` 是单方案页的输出框，不能拿来判断链页输出。
5. **新增路径行必须挂样式**：`_file_row(register=False)` 的行要自己登记进 `_profile_path_entries` / `_chain_entries` 并加入对应特例。兜底测试会扫全部七个页面，凡 `ttk.Entry`（`Constant.TEntry` 除外）的 style 为空串即失败。
6. **`_file_row` 本身不改**：橙框与白框的 padding 相同（行高都是 41px），列宽与行序零变化。

## 验收标准

- 链页空表：五个框全部 `Missing.TEntry`；状态「请补全…和输出文件」（`test_chain_final_output_gets_the_same_missing_style`）。
- 四项填齐、输出名自动带上后，输出框自动转 `TEntry` 且状态变「就绪（四个过程将顺序执行）」。
- 清空输出：边框回橙、状态回「请补全…」（不靠再点一次按钮）。
- 七个方案的路径框样式全部 ∈ {`TEntry`, `Missing.TEntry`}（`test_every_path_entry_carries_a_missing_or_normal_style`）。
- 全量 unittest 148 项；`measure_ui_budget` PASS；`verify_path_settings` 9/9；`e2e_t101` PASS；`probe_ui_tier_a` 38/38。

---

# 启动固定第一页契约（C28）：不再恢复上次方案（2026-11-27 用户确认）

**C28 用户裁决**：「启动程序时，默认打开第一个页面，即方案排序中为第一的」。即 `PROFILE_ORDER[0]`（当前是「上架全流程」），**每次**启动都从这一页开始。

C19 ③ 原来是「没有配置时才停第一页，有 `last_profile` 就恢复上次方案」。用户现在要的是**每次打开都在同一个起点**，不再接着上次的页面。

## 规则

1. **唯一来源**：`profile_var` 与 `_active_profile_label` 的初值都取 `PROFILE_ORDER[0]`，不写死 `CHAIN_LABEL`——将来调整方案顺序时默认页自动跟着走。
2. **不读 `last_profile`**：`_load_paths` 里读取 `last_profile` 并 `profile_var.set(...)` 的分支整体删除（含 `Combo02_05` / `Chain01_03_04` 两个特判）。
3. **继续写 `last_profile`**：键仍按「保存时所在页面」写入，只作降级兼容（老版本便携包打开时还能回到上次页面），本版本读到也不用。配置结构、`profiles`、`path_memories` 一律不变，无迁移。
4. **旧配置的路径迁移照旧**：v1 顶层 `source/target/output` 仍迁到它所属方案的变量里（`_profile_label_for_target`），只是不再顺带切换页面；`_paths_dirty` 仍置位，下次保存改写成 v2。
5. **旧并行开关失效**：`profiles.Req02.parallel_req05: true` 原本用于「启动落到合并页」，C28 之后无处可落，读取时直接忽略；保存时该键自然消失。
6. **记忆不影响页面**：切换/恢复店铺记忆只换路径与常量，页面始终是第一页（记忆里本来也不存页面）。

## 验收标准

- 七个方案的 `last_profile` 取值轮流写进配置，启动后 `profile_var` / `_active_profile_label` / 下拉显示文字**全部**是 `PROFILE_ORDER[0]`（`test_startup_always_lands_on_first_page_of_profile_order`）。
- 合并页代码写进 `last_profile` 也不恢复（`test_startup_opens_first_profile_even_when_last_profile_is_combo`）。
- 各方案的路径、导出范围、常量仍按方案恢复（`switch()` 到对应页即可看到）。
- 全量 unittest 146 项通过；`verify_path_settings.py` 9/9。

---

# 文件 B 按模板命名契约（C27）：七个位置五种叫法（2026-11-27 用户确认）

**C27 用户裁决**：① 合并页 ① 用「（自定义SKU）」、单方案页用「（自定义模板）」，**刻意不同名**，不要统一；② 开跑校验的报错前缀跟随新名；③ 接受含「自定义」的标签变宽 13px（输入框右移 12px）。

> **C30 取代本条裁决①，并连带修改边界 1、边界 4 与下表第 1 行**：合并页 ① 已改名为「文件 B（自定义模板）」，`COMBO_TARGET_LABELS` 删除、并入 `TARGET_LABELS`。下表的「文件 B（自定义SKU）」是当时原文，按 C30 读作「（自定义模板）」；裁决②③、边界 2/3/5/6 继续有效。

「文件 B（目标文件）」这个通用名看不出该填哪份模板：同一个位置，商品基础数据要填上架模板、获取价格数据要填价格模板、物流数据要填物流模板，只能靠记。本契约按各方案实际模板命名。

## 映射表

| 位置 | 方案键 | 标签 |
|---|---|---|
| ① 自定义SKU（合并页） | `自定义SKU` | 文件 B（自定义SKU） |
| ② 物流数据（合并页） | `物流数据` | 文件 B（物流模板） |
| 商品基础数据 | `商品基础数据` | 文件 B（上架模板） |
| 获取价格数据 | `获取价格数据` | 文件 B（价格模板） |
| 上传价格数据 | `上传价格数据` | 文件 B（上架模板） |
| 自定义SKU（单方案） | `自定义SKU` | 文件 B（自定义模板） |
| 物流数据（单方案） | `物流数据` | 文件 B（物流模板） |

## 边界

1. **两张表**：`TARGET_LABELS`（单方案页 5 条）与 `COMBO_TARGET_LABELS`（合并页 2 条）。合并页 ① 与单方案页同名方案不同标签，无法用一张表表达。
2. **链页不动**：链页的 B 行是「文件 B（价格模板）」、D 行是「文件 D（上架模板）」，与本轮新名一致，不需要改。
3. **键与配置不动**：`PATH_KEYS` 仍是 `source`/`target`/`output`，`settings.json` 无迁移。
4. **校验跟随**：`run_mapping` 与 `_collect_parallel_job` 的报错前缀改为同表取值。合并页因此会出现「自定义SKU 文件 B（自定义SKU）：…」的重复感，用户已确认可接受。
5. **列宽**：实测「文件 B（自定义SKU）」「文件 B（自定义模板）」= 129px，比 A 行 117px 宽 12px；其余三种模板名 116px。**C25 边界 3 中「A 与 B 等宽」不再成立**，但「五行同属一张 grid」的要求不变——合并页正是靠它把五行左边缘锁在一起（测试 `test_all_path_rows_share_one_grid_column`）。
6. **浏览对话框标题**保持泛称「选择文件 B」，不随方案变。

## 验收标准

- 七个方案页各恰好命中表中标签（合并页两行），`test_every_profile_labels_file_b_by_its_template` 同时锁住两张常量表与页面文案。
- 720×620 下七个方案控件不出界；`measure_ui_budget` 门限全过；合并页最窄目标输入框 ≥ 360px。
- 全量 unittest 145 项通过。

---

# 文件 C 不留备份契约（C26）：删行前读进内存，失败就地插回（2026-11-27 用户确认）〔C36 起「删行」改为「填色」，回滚改为清色，其余不变〕

**C26 用户裁决**：「不需要备份」——取消 C18 ④ 的「物理删除已用行 + 自动备份」，文件 C 同目录不再生成 `EAN备份\`。

C18 原设计把文件 C 整本复制一份到 `EAN备份\{原名}_{yyyyMMdd_HHmmss}{扩展名}`，用来在输出保存失败时覆盖回去。代价是用户每跑一次就多一份整本副本，需要自己清理；而对文件 C 这种「一列编码、用完即删」的一次性消耗品，整本快照属于过重的保险。

## 规则

1. **不落任何磁盘备份**：不建目录、不复制文件，`excel_ean.ps1` 的 `-BackupDir` 参数与 JSON 的 `backupPath` 字段一并删除，`app.py` 里两处「文件 C 备份」日志同步删除。
2. **回滚改为就地**：删行前把要删的**整块**（`EAN编码` 表头行 + 1 起、共 N 行，跨该行已用的全部列）读进内存（`$consumedBlock`）；输出保存失败时 `Rows("首:末").Insert(xlShiftDown)` 插回原位，先给 EAN 列设 `@` 文本格式再写回矩阵，然后重新保存文件 C。`rollback` 字段仍是 `restored`／`failed`／`not-needed`。
3. **写回顺序不变**：仍先存文件 C、后存输出。反过来（先存输出）一旦存 C 失败，输出已带 EAN 而 C 未消耗，下次会同一批编码重复上架，比丢几条编码更难发现。
4. **失败提示**：`restored` 时 `message` 追加「输出未保存，已把本批 N 条 EAN 放回文件 C。」；`failed` 时追加具体异常并指明「请手工把这 N 条 EAN 补回文件 C 第 X 行起」，不再提备份路径。
5. **多列安全**：文件 C 若除 `EAN编码` 外还有别的列，回滚按「用到的全部列」快照与写回，不会只恢复编码列而丢掉旁的列。
6. **成功路径零残留**：一次成功的运行只在输出与文件 C 上留结果，工作目录不新增任何文件或文件夹。

## 验收标准

- 正常批次跑完后，文件 C 同目录**没有** `EAN备份\`（`tests/verify_ean.ps1` 全程断言该目录不存在）。
- 被拒批次（EAN 不足、`Product ID` 已占用）同样不生成任何目录或文件。
- 回滚机制（删行 → 保存 → 插回 → 再保存）在带第二列的数据上验证：编码与旁列都逐字恢复、EAN 单元格仍是文本格式。
- `tests/verify_ean.ps1` 全绿；全量 unittest 144 项通过。

---

# 文件 A 统一命名契约（C25）：七个方案一律叫「初始数据」（2026-11-27 用户确认）

**C25 用户裁决**：① 抽 `SOURCE_LABEL` 常量统一引用；② 两处校验提示一并改为「文件 A（初始数据）」；③ 合并页那行日志叙述句改为「已按共用文件 A 同步物流数据的初始数据。」

C24 只把链页的 A 改成「初始数据」，单方案页与合并页仍叫「源数据」，同一个文件在七个方案里两个称呼。本契约扩到全部方案，并收口到一个常量。

## 规则

1. **唯一来源**：`app.py` 模块级 `SOURCE_LABEL = "文件 A（初始数据）"`。界面标签（单方案页 5 个、合并页、链页）、开跑校验报错前缀、并行任务校验前缀、链页路径校验、链页启动日志全部引用它，代码里不再出现该字面量。
2. **键与配置不动**：`PATH_KEYS` 仍是 `source`/`target`/`output`，`settings.json` 的路径键不变，没有任何迁移。
3. **列宽不变**：「文件 A（初始数据）」与「文件 B（目标文件）」同为 8 个全角字，标签列（最长行决定）宽度不变，输入框左边缘不位移；合并页五行仍共用一张 grid。
4. **叙述句同步**：合并页共用 A 的日志、`_sync_combo_shared_source` 的 docstring 一并改称「初始数据」，避免「文件」与「文件里的行」两种含义都叫「源数据」。
5. **历史章节不改写**：C17/C18/C24 等章节里出现的「文件 A（源数据）」，生效后一律读作「文件 A（初始数据）」。

## 验收标准

- 七个方案页（`PROFILE_ORDER`）各自恰好一行标签文字以「文件 A」开头，且等于 `SOURCE_LABEL`（`test_every_profile_labels_file_a_as_initial_data`）。
- 单方案页、合并页路径行左边缘与宽度逐像素一致。
- 全量 unittest 144 项通过；`measure_ui_budget.py` PASS；`verify_path_settings.py` 9/9。

---

# 链页字段命名契约（C24）：A→B→C→D 字母序、去一条分隔线（2026-11-27 用户确认）

**C24 用户裁决**：① 只删「输入行」与「输出文件」之间那条横线；② 文件 B（上架模板）与价格计算模板 B **互换位置**，C 夹在两者之间（按字母序）；③ 改名**只作用于「上架全流程」页**，单方案页的「文件 A（源数据）」「文件 B（目标文件）」保持原名。

本契约把 C17/C18 描述里的旧称谓（文件 A（源数据）、文件 B（上架模板）、价格计算模板 B）在**链页**上改为下表；历史章节原文不改写。路径变量、配置键、映射脚本均不变。

## 链页行序与标签

| 行 | 标签 | 绑定变量 | 说明 |
|---|---|---|---|
| 0 | 文件 A（初始数据） | `商品基础数据.source` | 也是获取价格数据的 A |
| 1 | 文件 B（价格模板） | `获取价格数据.target` | 原第 4 行上移 |
| 2 | 文件 C（EAN编码） | `chain_ean_var`（链页私有） | 第④步输入，用完消耗 |
| 3 | 文件 D（上架模板） | `商品基础数据.target` | 原第 2 行下移，与第③步共用 |
| 4 | 输出文件 | `chain_final_output_var` | 默认「日期+店铺名+商品上架模板」 |
| 5 | （分隔线） | — | **仅此一条** |
| 6 | 导出范围 | `商品基础数据.row_mode` | 前三个过程统一 |

## 边界

1. **`_chain_entries` 的键不变**：仍是 `source` / `price_target` / `ean` / `target` / `final_output`。只改行号与标签文字，浏览按钮、拖拽接收、红框标记、就绪判定、`_run_chain_mapping` 取值的代码路径一律不动。
2. **字母序不是依赖序**：文件 C 排在 B 与 D 之间只是命名跟着行序走，EAN 写的是最终输出 `Product ID`，不依赖上架模板那一行。
3. **分隔线只剩一条**：位于「输出文件」与「导出范围」之间。删掉的那条原在价格模板行与输出文件之间；输入行与输出文件靠 `pady=6` 行距自然分组。
4. **标签列宽不变**：「文件 A（初始数据）」与「文件 A（源数据）」同宽，「文件 D（上架模板）」与「文件 B（上架模板）」同宽，grid 标签列（最长行决定）宽度不变，输入框左边缘不位移。
5. **连带文案**：状态栏缺省「请补全文件 A、文件 B、文件 C 和文件 D」；开跑校验报错前缀、处理记录四行路径日志、两个浏览对话框标题同步新称谓；日志顺序按 A→B→C→D 打印。
6. **缺项红框覆盖五行**：`ean` 与 `price_target` 不在 `_path_vars` 里，`_update_ready_status` 的链页分支单独为它们按变量是否为空设 `Missing.TEntry`（此前价格模板空着不标红，与 A/D 不一致）。

> **C29 修正了本条的执行缺口**：边界 6 写的是「五行」，但 `final_output` 一直没进刷新名单，实际只有四行会变橙；边界 5 的状态文案也漏了输出文件。C29 补齐这两点，并把「输出文件」纳入就绪判断。

## 验收标准

- 链页从上到下五行标签依次为「文件 A（初始数据）」「文件 B（价格模板）」「文件 C（EAN编码）」「文件 D（上架模板）」「输出文件」。
- 链页 `ttk.Separator` 恰好 1 个，行号 = 输出文件行 + 1。
- 任一路径为空时该行输入框为 `Missing.TEntry`，填好后回到 `TEntry`。
- 输出默认名仍取自「文件 D」所在目录，`_update_chain_final_output` 行为不变。
- 全量 unittest 143 项通过；`measure_ui_budget.py` 门限全过。

---

# 链页常量列滚动契约（C23）：只露第一组、内部滚动（2026-11-27 用户确认）

**C23 用户裁决**：① 上架全流程弹窗高度收到**第一组 22 项占满、第二组一行都不露**；② 打开与切回时**滚动条回顶部**；③ 分组标题**随内容滚走，不做吸顶**。

本契约把 C22「尺寸」里的上架全流程 `900×676` 改为 `900×560`：676 时内容 592px 一屏放完、滚动条形同摆设；486 时裁掉第一组最后 4 行；577 时又会露出第二组标题约 14px。C22 的其余条款（居中、跟随、宽度 900、窄窗 200、订阅机制）继续有效。

## 边界

1. **尺寸**：`CONSTANTS_WINDOW_SIZE["上架全流程"] = (900, 560)`。判据是两侧夹出来的，不是拍脑袋：实测 ① 组边框底距画布顶 **475px**、② 组边框顶 **481px**，画布必须落在 475~481 之间才能同时满足"第一组完整"与"第二组不露"；560 给出画布 **478px**，两侧各留 3px 容差。
2. **必须滚动**：内层内容需求高 **592px** > 画布 478px，滚动行程 114px（`yview` 从 `(0.0, 0.807)` 到 `(0.193, 1.0)`）。滚到底时 ② 组最后一行底边 463px，仍在画布内。
3. **回顶部**：`_select_constants_panel()` 末尾对链页画布 `yview_moveto(0.0)`。这一处覆盖三条路径——首次打开、关掉重开、切到别的方案再切回。否则上次滚到底、重新打开会停在中段，看起来像上半部分丢了。
4. **滚轮覆盖空白区**：除每个输入框与字段标签外，还要绑画布本身、说明行、两个分组的 `LabelFrame`（鼠标停在组间空隙、边框、画布底色上也能滚）。`_scroll_constants` 返回 `"break"`，滚到边界不会把滚动传给主窗口。
5. **不吸顶**：① 组标题会随内容滚出视野，滚到 ② 组时靠 ② 组自己的标题判断位置。做吸顶需要两套坐标或重建控件，收益不足，明确不做。

## 验收标准

- 打开弹窗（默认滚位）时，第一组 22 项与 ① 组边框底**完整可见**，第二组**一条边都不露**（不是"大致看不到"，是边框顶 481 > 画布 478）。
- 滚到底时，第二组「上传价格数据 常量列」的标题与 4 个输入框完整可见。
- 滚到底后关掉重开、或切到别的方案再切回，`yview()[0]` 回到 0。
- 弹窗宽 900，与商品基础数据一致；主窗口 900×760 下居中。
- 全量 unittest 141 项通过。

---

# 浮窗跟随契约（C22）：宽度统一 900、固定居中、随主窗口移动（2026-11-27 用户确认）

**C22 用户裁决**：① **取消拖动记忆** —— 拖走的弹窗在下次打开或主窗口移动时回中心；② 主窗口贴屏幕边时选 **B 夹回屏幕**（可能偏离中心，但保证能看全）；③ 接受 900 宽后输入框被拉宽（与商品基础数据一致）。

本契约修改 C21 的两处：**取消"拖动后保留位置"**、**四种常量列宽度统一为 900**；C21 的居中公式、外框坐标、宽度夹紧、屏幕兜底继续有效。

## 目标

所有方案（含处理记录）的浮窗与主窗口保持相对居中，主窗口在屏幕上被拖动或缩放时，已打开的弹窗实时跟随并回到中心。

## 边界

1. **尺寸**：四种常量列统一宽 900 —— 商品基础数据 900×486、上架全流程 900×560（高度由 C23 定，只露第一组）、上传价格数据 900×200、物流数据 900×200。处理记录仍为主窗口宽 × 440。
2. **窄窗高度 168 → 200**：4 项与 3 项面板需求高 101px，168 高时客户区只剩 137px，减去 body 内边距 24 与顶栏 35 只剩 78px，第三行输入框会被窗口底边裁掉。200 留 9px 余量（`可用 = 高 - 31 标题栏 - 24 - 35 ≥ 101`）。
3. **固定居中**：`_sync_position` 每次 `show()` 都重算中心，不再判断"是否首次"；`_placed` / `_master_geometry` 已删除。用户拖走弹窗后不会立刻被拉回（避免与手抢），但主窗口一动或重新打开就回中心。
4. **跟随**：主窗口移动/缩放 → `<Configure>` → `after_idle` 合并一次 → 弹窗可见时重新居中。`after_idle` 保证拖动过程中的高频事件只算一次，且窗口未映射（`_visible=False`）时直接跳过。
5. **订阅机制（重要）**：主窗口只 `bind("<Configure>", _dispatch_configure, add="+")` 一次，浮窗与模态对话框通过 `add_configure_listener` / `remove_configure_listener` 增删回调。**不要各自 bind + unbind**：Python 3.8 的 `unbind(seq, funcid)` 会清空该序列的全部回调，模态对话框关闭时曾把浮窗的跟随监听一起删掉（`test_warning_and_error_follow_parent` 因此暴露）。
6. **屏幕兜底**：仍用 `_clamp_to_screen`（B 方案），主窗口贴边或屏幕太矮时弹窗整体挪进屏幕，允许偏离中心。

## 验收标准

- 主窗口 ≥900 宽时，四种常量列弹窗宽度都是 900；主窗口缩到 720 时夹到 720。
- 主窗口 `geometry("+520+300")`（只挪位置）后，弹窗位移与主窗口完全一致、中心偏差为 0；改大小后重新居中。
- 拖走弹窗 → 关掉再打开 → 回到中心。
- 上传价格数据、物流数据两个窄窗的三个/四个字段（含最后一行）完整可见，不被窗口底边裁切。
- 全量 unittest 139 项通过。

---

# 浮窗定位契约（C21）：处理记录与常量列相对主窗口居中（2026-11-27 用户确认）

> **拖动记忆与尺寸部分已由 C22 取代（2026-11-27）**：不再保留拖动位置（边界 6 作废）、四种常量列统一宽 900、窄窗高度 200（边界 5 中的 780×168 示例随之作废）、`_placed` 已删除。C21 的居中公式、外框坐标、宽度夹紧、屏幕兜底继续有效。

**C21 用户裁决**（2026-11-27）：① 相对**主窗口**居中，不采用屏幕居中；② **处理记录窗口一起改居中**（不只是常量列）；③ 168 高的窄窗居中后会盖住主窗口路径区，**接受**。

本契约取代 **C15 的位置部分**（「贴主窗口左上」「`FLOAT_WINDOW_TOP = 96`」「不跟随主窗口移动/缩放」）。C15 的其余条款继续有效：两窗互斥、处理记录与主窗口同宽、`LOG_WINDOW_HEIGHT = 440`、只用 `withdraw`/`deiconify` 永不 destroy、`is_open()` 以 `_visible` 为准、无常量方案隐藏按钮并强制收起、浮窗不占主窗口布局。

## 目标

两个工具窗口打开时落在主窗口正中，不再顶在主窗口左上角。四种常量列尺寸（900×676 / 900×486 / 780×168 / 780×168）与处理记录（主窗口宽 × 440）都在同一中心线上。

## 边界

1. **坐标度量统一用外框**：`winfo_x/y/width/height` 与 `geometry` 同为外框坐标（含边框与标题栏）；`winfo_rootx/rooty` 是客户区左上，与前者差 8px 边框 + 31px 标题栏，**混用会让中心偏出半个边框**（实测 8px）。定位、`set_size` 与测试断言一律用外框。
2. **公式**：`x = master_x + (master_w - w) // 2`，`y = master_y + (master_h - h) // 2`。两个外框中心点重合，因标题栏等高，客户区中心也重合。
3. **宽度上限**：`w = min(方案宽, 主窗宽)`；处理记录恒等于主窗宽（`match_master_width=True`）。主窗口缩到最小 720 宽时，900 宽的常量列不会溢出主窗口。**夹紧后的宽度不写回 `_size`**，主窗口放大后仍按方案原宽居中。
4. **屏幕兜底**：`_clamp_to_screen` 把越界坐标拉回屏幕内（四周 8px，`FLOAT_WINDOW_MIN_TOP` 即该值），适用于主窗口贴屏幕边、屏幕比弹窗还矮的情况。
5. **尺寸变化保中心**：`set_size` 打开态下以当前外框中心为新窗口中心重设宽高（900×676 ↔ 780×168 切换不会歪到左上）；关闭态只记 `_size` 并置 `_placed = False`，下次打开按新尺寸重新居中。
6. **重算时机**：`show()` 时若「从未摆过」或「主窗口外框几何与上次不同」就重新居中；否则保留当前位置——用户把窗口拖到别处，关掉再打开仍在拖到的位置（沿用 C15 的拖动记忆）。
7. **`FLOAT_WINDOW_TOP` 已删除**：常量换成 `FLOAT_WINDOW_MIN_TOP = 8`，语义由「顶边下移量」变为「距屏幕边缘的最小留白」。

## 验收标准

- 主窗口 900×760 时，四种常量列尺寸与处理记录的外框中心与主窗中心偏差均为 `(0, 0)`；上下留白相等（上架全流程 676 高时上下各 42px）。
- 弹窗开着切方案（物流数据 780×168 → 商品基础数据 900×486），中心不动、宽度夹到主窗宽。
- 主窗口 720×620 贴屏幕边时，弹窗不越出屏幕四边。
- 拖动浮窗后关掉再开，位置仍是拖动后的位置。
- 全量 unittest 136 项通过。

---

# 链页常量列契约（C20）：两组常量合并一块面板（2026-11-27 用户确认）

**C20 用户裁决**（2026-11-27）：① 链页弹窗用**上下两组一屏滚动**（商品基础数据在上、上传价格数据在下），不做顶部切换标签；② 工具条计数文案为 `商品基础数据 已填 3/22 · 上传价格数据 已填 0/4`。

## 目标

「上架全流程」的前三个过程分别读两组常量（第①步主线常量、第③步价格单位常量）。此前链页没有「常量列」入口：`_constants_panels()` 只登记三个单方案面板，切页时 `_select_constants_panel("上架全流程")` 取不到面板即返回 `False`，工具条按钮被 `pack_forget()`、弹窗被关闭。值本身没丢（与单方案页同一份 `StringVar`），但用户在链页既看不到也改不了。本契约把入口补回，并在同一弹窗里区分两组。

## 边界

1. **一处配置**：链页面板的输入框绑 `_mainline_constant_vars` / `_req04_unit_vars`，与「商品基础数据」「上传价格数据」两个单方案页、路径记忆、链式运行参数是**同一份变量**；不新增配置键，不改 `settings.json` 结构（仍存 `Mainline.mainline_constants` 与 `Req04.req04_unit_constants`）。
2. **面板结构**：`chain_constants_panel` = 一个竖向滚动区，内含两块 `LabelFrame`：「① 商品基础数据 常量列（22 项，写入最终输出的基础列）」与「② 上传价格数据 常量列（4 项，写入同一批行的单位列 AO / AQ / AS / AU）」。字段清单直接取 `MAINLINE_CONSTANT_FIELDS` / `REQ04_UNIT_FIELDS`，标题里的项数按 `len()` 生成，增删字段不需要改标题。
3. **尺寸**：`CONSTANTS_WINDOW_SIZE["上架全流程"] = (900, 676)`。实测内容高 592px、边框与标题占 82px，两组一屏放完、不出现内部滚动；更矮的屏幕由 `FloatWindow` 上移 + 内部滚动条兜底。
4. **滚轮**：两块共用一个画布，`_build_constant_grid(scroll_canvas=...)` 让标签与输入框的滚轮都滚这块画布（主线面板仍走 `bind_mousewheel` 的固定画布）。
5. **计数与高亮**：`_update_chain_constants_count` 生成两组分开的计数；链页按钮的「待填」高亮按两组之和判定。工具条计数标签随方案切换绑各自的计数变量（此前固定挂主线 22 项，在上传价格数据/物流数据页显示错误数字）。
6. **运行态**：`chain_constant_controls` 与其它常量输入框一起在 `_set_busy_ui` / `_restore_idle_ui` 中禁用/恢复。
7. **不动映射器**：`excel_mapper.ps1`、`excel_ean.ps1` 不改；链式第①③步的常量参数来源不变。

## 验收标准

- 链页工具条出现「常量列」按钮（在「处理记录」左侧），点击弹出「常量列 — 上架全流程」，两组常量同时可见且一屏放完。
- 在链页填一组或两组，计数实时变为 `商品基础数据 已填 n/22 · 上传价格数据 已填 m/4`；切到单方案页能看到同一个值（反之亦然）。
- 切到「自定义SKU」「获取价格数据」等无常量方案，按钮与窗口照旧隐藏；切到「上传价格数据」「物流数据」时工具条计数显示各自的 `已填 n/4`、`已填 n/3`。
- 全量 unittest 134 项通过；`measure_ui_budget.py` PASS；`verify_path_settings.py` 9/9。

---

# 方案命名与下拉顺序契约（C19）：改名、重排与默认页（2026-11-27 用户确认）

**C19 用户裁决**：① 下拉顺序为「上架全流程 → 自定义SKU/物流数据 → 商品基础数据 → 获取价格数据 → 上传价格数据 → 自定义SKU → 物流数据」；② 五个方案与合并项按上表改名，`自定义SKU` 保持原名；③ 没有可用配置时启动默认停在第一页（上架全流程），有 `last_profile` 时仍恢复上次方案（**③ 已被 C28 取代：无论有无配置都停第一页**）；④ 历史文档（`HANDOFF.md`、`docs/` 历次报告、`TASKS.md` 既有条目）中的旧称不改写。

## 改名映射

| 现名 | 旧名 | 内部 code（不变） |
|---|---|---|
| 上架全流程 | 上架全流程 | `Chain01_03_04` |
| 自定义SKU/物流数据 | 自定义SKU + 填充物流信息 | `Combo02_05` |
| 商品基础数据 | 上架选品信息 | `Mainline` |
| 获取价格数据 | 代入价格计算 | `Req03` |
| 上传价格数据 | 上架价格信息 | `Req04` |
| 自定义SKU | 自定义SKU | `Req02` |
| 物流数据 | 填充物流信息 | `Req05` |

## 边界

1. **只改显示名**：`settings.json` 的 `last_profile`、`profiles` 键、`path_memories` 的路径表都按内部 code 存储，改名前后的配置**完全互通**，不做迁移、不丢路径与常量。
2. **顺序唯一来源是 `PROFILE_ORDER`**：`ALL_PROFILE_LABELS = PROFILE_ORDER`，模块导入时断言其集合等于 `set(PROFILE_LABELS) | {COMBO_LABEL, CHAIN_LABEL}`。新增方案必须同时改 `PROFILE_ORDER`，否则启动即报错而不是静默漏项。
3. **默认页**：`profile_var` 与 `_active_profile_label` 的初值为 `CHAIN_LABEL`；`_load_paths` 读到有效 `last_profile` 时覆盖。**（已被 C28 取代：初值改为 `PROFILE_ORDER[0]`，且不再读取 `last_profile`。）**
4. **不得改写的列名**：`excel_mapper.ps1` 中「自定义SKU」有四处是**文件 A 的列名**（`'自定义SKU/自定义'`、`缺少"自定义SKU"或"自定义"字段`、`Names = @('自定义','自定义SKU')`、表头候选列报错），改名时必须保留，否则源表匹配失效。该脚本中作为**方案名**出现的文案已同步为新名。
5. **旧配置迁移依赖 `_profile_label_for_target()` 的返回值**：该函数按 B 模板文件名判定方案，返回值必须是新名，否则 `profile_var.set()` 会因不在候选列表而静默回退。
6. **历史文档不改写**：这是审计轨迹的一部分；以本契约与 README 的现行表述为准。

---

# 链页第④步 EAN 分配契约（C18）：EAN 写入 Product ID 并消耗文件 C（2026-11-27 用户确认）〔C36 起「消耗（删除）」改为「红黄蓝填充标记」，裁决④的删除方式被取代，其余裁决不变〕

**C18 用户裁决**（2026-11-27，方案六项提问全部确认）：① 文件 C 无 SKU 列，**按行顺序 1:1 分配**，不做 SKU 关联；② 目标为**仅本批新增行**，输出中的历史批次行不动；③ 13 位 EAN **原样文本写入**，不补前导零成 GTIN-14；④ 消耗方式为**物理删除已用行 + 自动备份**；⑤ 文件 C 富余时**只消耗本次所需 N 条**，其余保留并上移；⑥ 不足时**整链失败**：①②③ 的输出保留、`Product ID` 不写、文件 C 不消耗，提示后更新 C 重跑整链。

**本契约扩写 C17，并取代 C17 边界 6 中「链方案不再新增持久化字段」一句**（文件 C 必须持久化）。C17 其余条款全部继续有效。

**已被 C26 部分取代**：④ 的「自动备份」取消，本节边界 3（`[-BackupDir]`）、边界 6（「不产生备份」）、边界 8（`EAN备份\` 与用备份覆盖）、验收标准里「`EAN备份\` 下有且仅有一份…」「无备份生成」等表述作废，以 C26 为准；其余条款（按行 1:1 分配、只填本批、原样文本写入、富余保留、不足整链失败）不变。

## 目标

链的三个过程产出最终输出后，新增第④步：把文件 C 的 `EAN编码` 按顺序写进最终输出 `Product ID` 列的本批新增行，然后从文件 C 删除这些行，防止同一 EAN 重复上架。

## 边界

1. **界面**：链页在「文件 B（上架模板）」下面、 「价格计算模板 B」上面新增一行「文件 C（EAN编码）」（`CHAIN_EAN_LABEL`）。就绪条件由三项变四项，缺省文案为「请补全文件 A、文件 B、文件 C 和价格计算模板 B」，就绪文案为「就绪（四个过程将顺序执行）」。
2. **区间来源**：第④步的起点与行数取第①步 JSON 的 `writeStartRow` 与 `rowsWritten`，**禁止扫描输出推断区间**。`rowsWritten == 0` 时跳过第④步（不启动 Excel、不消耗文件 C），在结果里记 `skipped`。
3. **独立脚本**：新增 `excel_ean.ps1`，参数 `-OutputPath -EanPath -StartRow -RowCount [-BackupDir]`，与映射器同款契约（stdout 末行 JSON、成功 0/失败 1）。`app.py` 的 `EAN_MAPPER` 指向它，随打包进 `_internal\`。
4. **定位方式**：目标工作表优先精确名 `Product Content And Site Exp`，缺失时按表头唯一性兜底；`Product ID` 与 `EAN编码` 都**按表头名称**定位且必须唯一（多个候选列出地址后停止）。`SKU` 列只用于校验行归属，取表头行最左侧一列。
5. **写入范围**：只写 `Product ID` 一列，按文本写入（`Value2` 赋字符串），**不改数字格式、不改对齐、不碰 `Product ID Type`**；表头、区间外单元格一律不动。
6. **前置校验**（任一不满足即整步失败，不写任何单元格、不产生备份）：文件 C 存在且可写、输出存在且可写；文件 C 每个数据行非空、匹配 `^\d{13}$`、无重复；目标区间 `Product ID` 全为空、`SKU` 全非空；可用条数 ≥ 行数。
7. **不足语义**：`message` 逐字为「匹配商品上架模板EAN不足，请更新EAN编码文件。」，另用 `errorCode="EAN_INSUFFICIENT"` 与 `detail`（可用/需要条数）区分；GUI 用 `showwarning` 展示该文案，并在处理记录里补计数。
8. **消耗与回滚**：文件 C 先备份到其同目录 `EAN备份\`（`{原名}_{yyyyMMdd_HHmmss}{扩展名}`，重名加序号），再删行保存，最后保存输出；输出保存失败时关掉文件 C 并用备份覆盖回去，`rollback` 字段记 `restored`/`failed`。备份失败即停止。
9. **持久化**：`chain_ean` 存顶层（无店铺记忆时的单套配置）；启用「路径记忆」后每套记忆多一个 `ean_path`，新建空白记忆的 `ean_path` 为空。旧配置没有该键时按空处理。
10. **只属于链页**：五个单方案页不出现文件 C，也不写 `Product ID`。

## 验收标准

- 链页 5 个路径框，顺序为 A / 上架模板 B / 文件 C / 价格计算模板 B / 输出文件；清空文件 C 时状态栏回到缺省文案且该框显示红框。
- 正常批次：本批 N 行 `Product ID` 全部等于 C 的前 N 条（文本、13 位），C 只余富余条目且顺序不变，`EAN备份\` 下有且仅有一份含原始全部条目的备份。
- 不足：`Product ID` 全空、C 未被消耗、无备份生成，弹窗文案逐字匹配需求原文。
- 区间已占用：报出具体行号并停止，原值不被覆盖，C 未被消耗。
- 历史批次隔离：同一输出里已有更早批次时，只填本批行，后续批次 `Product ID` 保持为空。
- `tests/verify_ean.ps1` 全绿（3 行与 50 行两档）；全量 unittest 130 项通过；`verify_req04` / `blackbox_boundary` / `verify_ui_integration` 无回归。

---

# 上架全流程串联契约（C17）：三过程顺序执行（2026-11-27 用户确认）

**C17 用户裁决**（2026-11-27）：① 「上架物流信息」系「上架价格信息」笔误，链路不含物流；② 最终输出为「商品上架模板.xlsx」（选品信息填基础、价格信息填价格，同一文件）；③ 中间产物命名**自动生成**为 `{当天MMDD}{店铺名}沃尔玛价格计算.xls`（店铺名取顶部「店铺管理」下拉当前项，为「默认路径」时省略店铺名）；④ 导出范围**三个过程统一一份**；⑤ 中间产物**保留存档**（A 同目录，不在界面显示）；⑥ 最终输出路径默认自动填 `{当天MMDD}{店铺名}商品上架模板.xlsx`，可手动改（「输出文件」样式）。

**C17 追加裁决**（2026-11-27，同轮）：⑦ 取消各方案「隔三行追加」规则，改为**紧贴末行**（`existingLastRow + 1`）；⑧ 程序图标换成 `文件/照片/090900e6de9f86e84bbcc33e662e7e45_compress.jpg`（皮卡丘，转多尺寸 .ico）；⑨ 链页去掉「输出前缀」框，「最终输出文件」只读框改为「输出文件」可编辑样式（标签+输入框+浏览按钮）。

## 目标

把「上架选品信息 → 代入价格计算 → 上架价格信息」串成一条流水线，新增方案「上架全流程」，点一次「开始填充」顺序执行三步，最终得到「商品上架模板.xlsx」。

## 边界

1. **链方案只在界面层存在**（`CHAIN_LABEL`/`CHAIN_CODE`），不进入 `PROFILE_LABELS`；复用「上架选品信息」「代入价格计算」「上架价格信息」的路径/范围/常量变量，不产生第二套配置。
2. **数据流**：① 选品信息 `选品.xls → 最终输出.xlsx`（基础列）；② 价格计算 `选品.xls → {MMDD}{店铺名}沃尔玛价格计算.xls`（中间产物，A 同目录，保留）；③ 价格信息 `中间产物 → 最终输出.xlsx`（价格列，与①同批行对齐）。
3. **第③步同批行对齐**：选品写 H/Q/R/S/T/U/Y… 列、价格写 J/K/AN/AP/AT/CR… 列，两组列不重叠、同一批 SKU 的同一批数据行（DataStart 均第 7 行），故价格列必须写在与选品相同的行区间，不能隔三行追加。映射器新增 `-WriteStartRow`（默认 0 = 原语义，>0 时 Req04 显式指定起点），第③步回填第①步的 `writeStartRow`。
4. **三步串行**：第③步依赖第②步的中间产物与第①步的最终输出，必须在同一后台线程顺序执行；任一步失败即停止后续步骤并报告失败环节。
5. **链页字段**：A、上架模板 B（选品+价格信息共用）、价格计算模板 B（价格计算专用）、输出文件（可编辑，默认日期+店铺名）、统一导出范围（绑定选品 row_mode）。
6. 链方案**不再新增**持久化字段（去掉 `chain_prefix`）；最终输出路径即时写入「上架选品信息」的输出变量展示，中间产物不显示。

## 验收标准

- 方案下拉 7 项，末项「上架全流程」；链页字段齐全，就绪状态要求 A/上架模板 B/价格计算模板 B 三项齐备。
- 端到端：最终输出第 7 行同时含基础列（H/Y）与价格列（J/K），SKU 列一致（同批行对齐）。
- 中间产物名 = `{MMDD}{店铺名}沃尔玛价格计算.xls`、最终输出默认名 = `{MMDD}{店铺名}商品上架模板.xlsx`（店铺名=「默认路径」时省略店铺名部分）。
- `tests/test_chain_flow.py` 8 项、全量 unittest 通过；`verify_req04.ps1`、`blackbox_boundary.ps1` 无回归。

---

# 合并页共用文件 A 契约（C16）：一行 A 供两个任务（2026-11-26 用户确认）

**C16 用户裁决**（2026-11-26，三项提问均选定）：① **合并页强制同步，单方案页仍各自独立**；② 共用 A 行**就用本来的路径行样式**（不加灰字说明、不加分组标题）；③ 两个 A 不一致时**静默同步 + 在处理记录里留一行**。

本契约**取代 C13 边界 3**（「物流 A 为空才自动填、用户改过就不再覆盖」）。

## 目标

两个任务读的是同一份选品表，合并页却要求填两遍同一个路径。合并页顶部只留**一行**「文件 A（源数据）」，放在「① 自定义SKU」之上，两个任务共用。

## 边界

1. **只有合并页合并**。数据层仍是 `_profile_path_vars["自定义SKU"]["source"]` 与 `["填充物流信息"]["source"]` 两个变量，C13 边界 1/2（不产生第二套配置）不变；单方案页各填各的 A，互不干扰。
2. 合并页的那一行绑定「自定义SKU」的 A（`COMBO_MEMBERS = ("自定义SKU", "填充物流信息")`）；页面内 ①② 两个区块各只剩「文件 B（目标文件）」「输出文件」「导出范围」。
3. **同步方向单向、无例外**：合并页里「填充物流信息」的 A 永远等于「自定义SKU」的 A。覆盖时机三个：进入合并页、共用 A 的值变化（`trace_add` 打在自定义SKU 的 source 上）、点「开始填充」校验前。用户直接写物流那一侧的变量会被静默覆盖并记一行日志——这是用户选的「两处不一致就同步」。
4. 进页/开跑时的静默同步**记一行**日志（「已按共用文件 A 同步填充物流信息的源数据。」），逐字输入的实时同步不记，避免刷屏。
5. 共用 A 行与其它路径行**完全同款**（`_file_row` + `Missing.TEntry` 缺省红框），不加灰字说明、不加分组标题。
6. 状态栏缺省文案随之调整：合并页为「请补全文件 A、两个方案的文件 B 和输出位置」（不再是「两个方案的文件 A」）；单方案页文案不变。
7. 状态栏与红框的刷新必须跟着「自定义SKU / 填充物流信息」的路径写入走：`_mark_paths_dirty` 用 `_shares_active_paths()` 判断，合并页下这两个方案的写入都算「影响当前页」，否则状态栏会停在旧文案。
8. **五行路径框同属一张 grid**：页面容器 0 列标签、1 列输入框（唯一 `weight=1`）、2 列「浏览...」；共用 A 与 ①② 的四行都直接 `grid` 在页面容器上，区块标题 / 分隔线 / 导出范围 / 常量面板一律 `columnspan=3`。不要再把某几行各自包进 Frame —— grid 的列宽只在同一容器内共享，A 行的「文件 A（源数据）」比「文件 B（目标文件）」少一个字，输入框就会左移 12px。标题行的折叠按钮也必须跨三列放：直接放第 2 列会把该列撑到按钮宽度（247px），五行输入框一起窄 130px。
9. 标签列宽度**按本页最长标签自动**，不设固定 `minsize`（换字体/DPI 或标签变长时不会裁字）。

## 验收标准

- 合并页只有 5 个路径框：`(自定义SKU, source)` + 两个方案各 `(target)`、`(output)`；顶部那行 A 之上没有任何区块标题。
- 在合并页改共用 A → 物流的 A 同步；把物流的 A 写成别的值 → 进页或开跑时被拉回，处理记录多一行同步日志。
- 在「填充物流信息」单页改 A → 合并页那行 A 不变；再进合并页时合并页的 A 覆盖物流的 A。
- 五个路径框的 `winfo_x()` 与 `winfo_width()` 完全相同（同一父容器才能直接比，见 `test_all_path_rows_share_one_grid_column`）；② 标题右侧的折叠按钮与「浏览...」右边缘齐平。
- 逐条填 5 条路径，状态栏自动从缺省文案变「就绪（两个方案将同时执行）」，5 个框的红框全部恢复；清空任一条只有那一条变红。
- 两个子进程拿到的 `-SourcePath` 相同（`tests/e2e_t101_floating_windows.py` 断言 `shared_source_ok`）。
- `tests/test_parallel_fill.py` 20 项、全量 116 项 unittest 通过；`tests/measure_ui_budget.py` 门限全过，合并页 1100×800 内容 459px 恰好不需滚动。

---

# 浮窗位置契约（C15）：处理记录与常量列同位置 + 互斥（2026-11-26 用户确认）

> **位置部分已由 C21 取代（2026-11-27）**：不再「贴主窗口左上」，改为相对主窗口居中；`FLOAT_WINDOW_TOP` 已删除；已打开的浮窗会随主窗口几何变化重新居中。以下「目标」「边界 1/2/5」中的定位表述保留为历史记录，现行契约见 C21。

**C15 用户裁决**（2026-11-26，四项提问均选定）：① 两个窗口**互斥**（开一个收起另一个）；② 处理记录窗口**与主窗口同宽**；③ **不跟随**主窗口移动/缩放；④ 处理记录高度 **440**。

本契约**取代 C14 的裁决①（两个独立窗口可并排对照）与「常量列贴上、处理记录贴下」的定位**。C14 其余条款继续有效：只用 `withdraw`/`deiconify` 永不 destroy、`is_open()` 以 `_visible` 为准、无常量方案隐藏按钮并强制收起、自动弹处理记录只保留 4 个点、浮窗不占主窗口布局。

## 目标

两个工具窗口落在**同一个位置**（贴主窗口左上），切换时不跳动；因为位置相同必然互相遮挡，改为同一时刻只显示一个。

## 边界

1. ~~定位公式两窗共用：`x = 主窗 rootx`、`y = 主窗 rooty + FLOAT_WINDOW_TOP`（`FLOAT_WINDOW_TOP = 96`），即左边缘与主窗口对齐、顶边落在方案选择那一行之下。`y` 超过屏幕下沿时上移，避免下半截出屏；`x` 由主窗口位置决定，横向不会越界。~~ **（已废，见 C21：改为外框中心对齐主窗口中心）**
2. 处理记录窗口：宽 = **主窗当前宽度**（`FloatWindow(match_master_width=True)`），高 `LOG_WINDOW_HEIGHT = 440`。主窗口缩放后，下次首次打开按新宽度算。
3. 常量列窗口：位置同上，尺寸仍按方案走（上架选品信息 900×486、上架价格信息 780×168、填充物流信息 780×168）。
4. **互斥**：`_toggle_detail` 打开任一窗口前先 `hide()` 另一个；`_auto_show_log`（校验失败/出错自动弹）同样先收起常量列。再次点同一按钮、`Esc`、窗口 × 仍然只关自己。
5. 只在**本次会话首次打开**时定位一次（`_placed`）；用户拖动后关掉再打开沿用拖后的位置。主窗口移动或缩放时，已打开的浮窗**不跟随**。
6. 不改变主窗口布局：打开任一个窗口，`page_view` 高度不变。

## 验收标准

- 分别打开两个窗口，`winfo_rootx()` 与 `winfo_rooty()` 完全相同；处理记录窗口宽度等于主窗口宽度。
- 开着常量列点「处理记录」→ 常量列消失、日志出现；反向同理；`req0x_panel.winfo_ismapped()` 随窗口开合为 0。
- 开着常量列时触发路径校验失败 → 只有处理记录窗口开着。
- 拖动日志窗口到别处，关掉再打开仍在拖后的位置。
- 主窗口移动/缩放时已打开的浮窗位置不变。
- unittest 112 项全绿（`test_detail_window.py` 13 项，新增同位置、互斥、拖动记忆、自动弹互斥 4 条）。

---

# 详情浮窗契约（C14）：处理记录与常量列改为独立弹窗（2026-11-26 用户确认）

> **C15 已取代本节的裁决①（可并排对照）与定位部分**；其余条款继续有效。以下原文保留以便回溯。

**C14 用户裁决**（2026-11-26，四项提问均选定推荐项）：① 处理记录与常量列**各用一个独立窗口**（可并排对照）；② 主窗口底部**保留一行单行摘要 + 提示**；③ **只在路径校验失败 / 参数校验失败 / 运行出错时**自动弹出处理记录，正常流程不弹；④ 点**同一按钮切换**开合，窗口 × 关闭。

本契约取代 C07-01 / C07-05 / C07-08 / C08-05 中「视图互斥切换、常量列视图霸占工作区、运行即自动切回日志」的形态；常量值与计数的语义不变，`C07-06`（视图状态不写盘）继续有效并扩展到两个窗口。

## 目标

主窗口不再常驻「尚无处理结果」日志区和页内常量面板，把垂直空间全部让给方案页面；需要看日志或填常量时才弹出窗口，看完收起。

## 边界

1. 两个窗口都是 `tk.Toplevel`（`FloatWindow`），启动时 `withdraw()`；`show / hide / toggle` 只做 `deiconify` / `withdraw`，**永不 destroy**。原因：Tk 控件不能换父容器，日志 `Text` 与常量输入框必须始终是同一份控件、绑定同一份 `StringVar`，销毁后无法重建。
2. 主窗口 `outer` 内不再有任何日志控件；`log_frame`、`LOG_AREA_MIN_HEIGHT`、`_set_mainline_detail_layout`、`_show_mainline_detail` / `_show_req04_detail` / `_show_req05_detail` / `_show_active_detail`、`_*_detail_mode` / `_*_detail_mode_pref` 全部删除，不保留第二套布局。
3. **处理记录窗口**：`anchor="bottom"`；窗口收起时 `_write_log` 照常写入，重新打开内容不丢；「清空」只清文本不改状态机。`is_open()` 用显式 `_visible` 标记判断，**不依赖 `state()`**——`deiconify()` 后窗口管理器尚未处理 map 时 `state()` 仍是 `withdrawn`，会导致「点了但不知道开没开」。
4. **常量列窗口**：三个面板用 `place(in_=constants_host)` 叠放，同一时刻只显示当前方案那个；标题为「常量列 — 方案名」，尺寸按各面板需求高度反推并随方案切换（上架选品信息 900×486、上架价格信息 780×168、填充物流信息 780×168，`FloatWindow.minsize` 下限 420×150）。无常量方案（自定义SKU、代入价格计算、合并项）隐藏按钮与计数标签并强制 `hide()`，此时 `_toggle_detail("constants")` 不打开任何窗口。
5. 工具条：「处理记录」**始终可用**（运行中也能边跑边看）；「常量列」在运行中禁用（常量此刻不该改），但用户已打开的窗口不强制关闭。已有常量而窗口收着时，「常量列」按钮使用 `MainlineAttention.TButton` 提示色；窗口开着时为普通 `TButton`。
6. 主窗口底部只留一行 `summary_label`，并与进度条、工具条一起 `pack(side="bottom")` 固定在窗口底部（先 pack 的在最下：摘要 → 工具条 → 进度）。未跑过为「尚无处理结果　·　处理记录与常量列点上方按钮查看」，成功为读取/写入/跳过行数，失败为「本次处理失败，详情见处理记录」。
7. 自动弹出只有 4 个点：路径校验失败、并行任务校验失败、`_finish` 失败分支、`_finish_parallel` 中某任务 `status == "failed"`。正常完成**不弹**。
8. 页面区仍是「内容高度靠上」：视口 = `max(PAGE_AREA_MIN_HEIGHT, min(内容高, cavity))`，`cavity = 外框高 − 2 × outer_y − 页面区以外控件需求高度`，不扣日志高度。窗口拉高时多出的空白落在表单与底部状态栏之间，**不得**把表单行拉开。窗口开合**不得**改变主窗口布局。
9. 两个窗口的开合状态不写盘，每次启动都从收起状态开始（`C07-06` 的扩展）。

## 验收标准

- 启动后两个窗口都不显示；主窗口 `outer` 子树里没有 `Text` 控件；`log` 的 widget 路径以日志窗口为前缀。
- 点一次按钮弹出、再点收起；`Esc` 与 × 只收起不销毁（`winfo_exists()` 仍为 1），重新打开内容仍在。
- 隐藏状态下写日志、填常量均生效。
- 切换三个有常量的方案：窗口标题、显示中的面板、计数标签三者同步；切到自定义SKU / 代入价格计算时按钮、计数与窗口一起消失，直接调 `_toggle_detail("constants")` 也不会弹窗。
- 路径未填点「开始填充」→ 处理记录自动弹出且未起子进程；正常完成不弹；`_finish` 失败时弹。
- 720×620 / 880×680 / 1100×800 下分别打开两个窗口，主窗口页面区高度不变；窗口拉高时多出的空白落在「开始填充」与底部状态栏之间。
- `tests/test_detail_window.py` 9 项、`test_ui_layout` 47 项、`test_parallel_fill` 17 项、`test_path_settings` 18 项、`test_path_memories` 17 项全部通过（合计 108 项）。

---

# 合并方案页契约（C13）：上下排列 + 内嵌常量（2026-11-26 用户确认）

> **C16 已取代本节的边界 3（「物流 A 为空才自动填」）与「6 个路径框」的形态**：合并页顶部只有一行共用文件 A，物流的 A 永久跟随自定义SKU 的 A。其余条款继续有效。

**C13 用户裁决**（2026-11-26）：① 合并页作为方案下拉的第 6 项进入；② 物流常量默认折叠、点击展开；③ 只为合并页加滚动，其他五页外观不变。本契约**取代 C12 的入口形态与页面布局**，C12 中「映射器零改动、输出冲突前置拒绝、失败互不影响、同一 B 只读并发允许」四条边界继续有效。

## 目标

「自定义SKU」与「填充物流信息」合并在同一页面内**上下排列**，物流的 3 项常量内嵌其中并可折叠；选中该项即代表两个任务同时执行，点「开始填充」直接并行，无需再勾选任何开关。

## 边界

1. **合并项不进入 `PROFILE_LABELS` 枚举**。它只在界面层存在，路径、导出范围、常量全部复用两个子方案的同名 `StringVar`；配置里只多一个 `last_profile: "Combo02_05"`，`profiles`、`path_memories` 结构不变。这样五个方案的初始化、保存、记忆快照遍历不受影响。
2. 合并页内修改路径等价于在对应单方案页修改，反之亦然；不产生第二套配置。
3. ~~合并页的物流 A 在为空时自动填入自定义SKU 的 A；用户显式修改后不再自动覆盖。~~ **已被 C16 取代**：合并页只有一行共用 A，物流的 A 永久跟随自定义SKU 的 A。
4. 常量区默认折叠，只显示一行「常量列（已填 n/3）」，按钮放在「② 填充物流信息」标题右侧（始终可见，不必先滚动）；展开后页面区自动滚到底。展开状态仅在同一会话内保留，不写盘。
5. 页面容器改为滚动视口：视口高度 = `min(当前页内容高度, 可用高度)`，可用高度由「外框高度 − 页面区以外控件需求高度 − 各控件 pady」反推（需求高度而非实际高度，避免布局未完成时读到旧值）；下限 `PAGE_AREA_MIN_HEIGHT = 120px`（**C14 已把处理记录移出主窗口，不再从可用高度里扣日志区**）。其他五页内容不超出视口，滚动条不出现，外观与改动前一致。合并页隐藏底部的全局「导出范围」行，两个区块各自带一套导出范围。
6. 并行执行继续复用 T99 的调度层：两个独立 `powershell.exe`、独立 Excel 实例与私有副本、跨任务输出冲突前置拒绝、失败互不影响。`excel_mapper.ps1` 仍零改动。
7. 删除「同时执行填充物流信息」复选框与左右双栏布局，不保留第二套并行入口。
8. 旧配置里 `profiles.Req02.parallel_req05: true` 视为「用户曾想并行」，启动时把 `last_profile` 落到合并项；新配置不再写这个键。

## 验收标准

- 方案下拉出现 6 项（合并项排在五个单方案之后）；选中第 6 项后可见顶部一行共用文件 A、上下两个区块各 2 个路径输入（共 5 个）、两组导出范围，以及 ② 标题右侧可点击展开的物流常量按钮（C16 之后由 6 个减为 5 个）。
- 展开常量后可见 3 个字段，输入值与「填充物流信息」页的常量视图实时同步（同一变量）。
- 720×620 下合并页出现滚动条且可滚到底，页面区高度不低于 120px；取消/切回其他方案后滚动条消失、页面回到顶部。
- 其他五个方案在 720×620、880×680、1100×800 下的控件位置与改动前一致（C14 之后日志区移入独立窗口，页面区反而更高）。
- 点「开始填充」一次启动两个任务；一个失败不影响另一个；两个都结束后统一汇总。
- 冲突组合（两个输出相同、输出等于另一任务的文件 A）在启动前拒绝，不产生子进程。

---

# 并行执行契约（C12）：自定义SKU 与填充物流信息同时运行（2026-11-26 用户确认）

> **C13 已取代本节的入口形态（复选框）与页面布局（左右双栏）**；以下并行调度边界继续有效，原文保留以便回溯。

**C12 用户裁决**（2026-11-26，三项提问均选定推荐项）：入口放在「自定义SKU」页的复选框；物流的 A 默认跟随自定义SKU 的 A 且允许手改；两个输出均已存在时合并成一个对话框一次确认。状态：实现中（T99）。

## 目标

在「自定义SKU」方案下勾选「同时执行填充物流信息」后，单次点击启动两个互不依赖的填充任务：各自读取源数据、各自复制 B、各自保存到各自的输出文件。原有五个方案单独运行的行为与结果不变。

## 边界（不可越界）

1. **`excel_mapper.ps1` 零改动**：不新增 profile、不新增命令行参数、不改 JSON 摘要字段。两个任务分别复用既有 `-Profile Req02` 与 `-Profile Req05` 调用契约。
2. 每个任务一个独立 `powershell.exe` 子进程与独立 Excel 实例，不共享 COM 对象；沿用既有「复制 B 到 GUID 私有副本 → 写副本 → SaveAs」路径。
3. **必须前置拒绝的输入组合**：
   - 两个输出路径解析后相同——两个副本各自 SaveAs 到同一路径，后完成者会静默覆盖前者；
   - 任一输出等于另一任务的 A——构成串行依赖，必须改用单方案依次执行；
   - 任一输出等于自身或对方的 A/B——沿用既有覆盖禁令。
4. **失败互不影响**：任一任务失败不得终止另一任务；两个任务都结束后统一汇总，失败任务保留自己的阶段与错误信息。
5. 同一 B 被两个实例只读打开**已实测允许**（2026-11-26，Excel 16.0；两个独立 STA 线程各持一份句柄并发读取同一 `.xls` 均成功），不列为阻断条件。
6. 只有「自定义SKU」页提供该开关；「填充物流信息」的单方案入口保留，不因并行而删除或改变语义。

## 验收标准

- 勾选后可见两栏共 6 个路径输入与两组导出范围；未勾选时界面与现状逐控件一致。
- 单次点击后两个任务并发启动，日志分别带 `[自定义SKU]` / `[物流信息]` 前缀；两个任务都结束时才恢复按钮与输入控件。
- 一个成功一个失败时，成功任务的输出存在且可打开，失败任务不产生伪成功产物；汇总同时报告两者。
- 冲突组合在启动前给出中文提示且不启动任何子进程。
- 并行输出与两次单独运行的结果逐单元格一致（同 A/B/常量/导出范围）。
- 现有五方案测试、`verify_mapping.ps1`、各 `verify_req0*.ps1` 全部通过。

## 不改动的部分

映射规则、表头定位、末行探测、写入格式、追加语义、路径记忆结构、五个方案的英文 profile 码与 settings 键名均不变。并行只改变 GUI 的调度与呈现。

---

# 路径记忆扩展：常量随记忆切换（2026-09-18）

**C11（既有裁决补登）**：每套记忆保存自己的路径和常量，切换时一起恢复。裁决人：用户；日期：2026-09-18（依 T84 记录日期，原始会话逐字原文未归档）；状态：已实现，T88 独立复核完成。

- 每套包含五个方案的三条路径，以及 Mainline 的 22 项常量、Req04 的 4 项 Unit 常量、Req05 的 3 项常量。
- 修改在切换、管理、运行或关闭时自动保存；单套保持原有操作方式。方案选择、导出范围和常量/日志视图不随记忆切换。
- 复制记忆复制路径和常量；空白记忆两者均为空；重命名保留内容，删除不删除实际文件。
- 旧路径记忆分别继承升级前的共用常量，之后互相隔离；显式保存的空值必须保留。无记忆的旧单套配置继续兼容。
- 写盘失败时撤回切换及管理操作，保留当前未保存的路径和常量。运行期间禁止切换。
- 验收覆盖三组共 29 项常量独立切换、计数刷新、重启恢复、复制/空白/删除、旧配置迁移、非字符串值保护和保存失败回退。

旧口径原文：“常量列与导出范围不随路径记忆切换”（已被 C11 取代，仅常量部分改变；导出范围仍不随记忆切换）。实现任务 T84；不变更 Excel 映射契约。

## 配置键与兼容行为（T85 文档补登）

| 配置键 | 内容与恢复规则 |
|---|---|
| `path_memories` | 记忆名 → 五个稳定方案键 → `source`/`target`/`output`；Mainline/Req04/Req05 内分别含 `mainline_constants`/`req04_unit_constants`/`req05` 字符串字典 |
| `active_path_memory` | 当前记忆名；无效时选择第一套有效记忆 |
| `profiles`、`last_profile` | 兼容快照、每方案导出范围及最后方案；范围与方案不随记忆切换 |

有有效记忆时保留暂不可访问的路径，运行前仍做文件验证；无有效记忆的旧配置沿用清空不可访问 A/B 的行为。所有路径、常量均校验字符串类型。

需求溯源：HANDOFF 的 T84 记录承载“每套记忆保存自己的路径和常量，切换时一起恢复”的既有用户裁决。初版路径管理及图标/弹窗的原始会话逐字原话未保存在当前材料中，本轮不编造原话或补称新的用户裁决；任务补登仅记录已实现、已复核的事实。

# 项目功能优化 01（主线 01 常量列填充）— 已实施并通过独立复核

> **2026-09-16 最新裁决（C10，覆盖此前 C07-05–08、C08-01–03/07 与 C09-03 的默认态及持久化口径）**：
> 主线 01、支线 04、支线 05 每次启动 App 均进入“处理记录”；手动视图选择只在当前运行期间保留，
> 不再写入 settings。旧 settings 中的 `mainline_detail_mode` / `req04_detail_mode` /
> `req05_detail_mode` 一律忽略；常量值、路径、导出范围与最后使用方案仍正常恢复。

> **状态：C06-01–C06-06 已于 2026-09-16 由用户裁决（原文「按你的建议」）并冻结；C06-07 同日追加裁决 Warranty Text 常量列的数据格使用水平对齐“填充”；实现已由 `T63`/`T76` 交付，并由 `T79`/`T80` 独立复核通过**，交互细节见下方 `C07`/`C08`。
> **`T64` 独立验证已于 2026-09-16 通过（验收标准 1–6 全部满足）**：四支线逐格 0 差异、`B模板01` 字母错位防护成立、追加起点不变。明细见 `HANDOFF.md` 的 T64 记录；
> 本轮同时更正了本节两处笔误（`writeStartRow` 10→13、「12 组映射」→20 条），并记录了 1 处**非阻断**脆弱点（`Measure` 传入的 `Path` 只有叶子名，无判别力，靠列号顺序才落到 `AD`/`AB`）。
> 需求来源为 `文件/优化/项目功能优化01.docx`
> （用户 2026-09-16 10:48 放入，**未跟踪、不入库**——用户同日裁决「保持未跟踪」）。
> 因该 docx 不入库，**本节完整承载需求原文语义**，后续实现与验证以本节为准。
>
> 下方 `# 项目需求文档 05 并行功能…` 及更早各节为**既有冻结契约与回归约束**，
> 本方案**不得改变主线 01 既有映射的写入结果**。
>
> **另见文末的 `# 项目功能优化 02（支线 04 的 Unit 常量列填充）`**（2026-09-16 新登记，C09 契约已裁决）：
> 与优化 01 同交互形态、不同方案、不同列数，界面复用 C07/C08 的切换机制，但**定位口径另立**。

## 目标

主线 01 增加「常量列填充」能力：用户在执行填充**之前**，于「方案主线 01」界面为下列
22 列各填一个值；App 每向 B 模板写入一行 A 模板数据，就把这 22 个值**原样写入该行的这 22 列**。

- 取值口径：**每列一个值，同一批内所有写入行相同**（用户 2026-09-16 裁决）。
- 界面形态：22 个输入框；不做「每列多行值」的表格（该选项已被用户否决）。
- 适用方案：**仅主线 01**。不新增支线，`-Profile` 的 `ValidateSet` 不变。

## 实现范围（用户 2026-09-16 明确确认）

> 用户原话：**「这个只在方案：主线01中实现，请确认功能实现范围」**

### 在范围内（做）

| 项 | 内容 |
| --- | --- |
| 界面 | **「方案主线 01」页**新增 22 个输入框 + 「已填 n/22」计数；**「支线 05」页**复用同一套「常量列 / 处理记录」切换（**C08**，用户 2026-09-16 追加授权） |
| 参数 | 新增常量参数，**仅当 `-Profile Mainline` 时**由 GUI 透传 |
| 写入 | **仅主线 01 路径**（`excel_mapper.ps1:1311-1334` 之后）追加 22 列常量写入 |
| 持久化 | 按方案分组的 settings 中，为 `主线 01` 增加常量值字典 |

### 不在范围内（明确不做）

| 项 | 说明 |
| --- | --- |
| 支线 02 / 03 / 04 | **完全不改**：界面不加输入框、映射器不加参数、写入路径不动、既有逐格结果不变 |
| 支线 05 | **只加视图切换**（**C08**；用户 2026-09-16 追加授权「是我让 Codex 加的」）。**映射器不加参数、写入路径不动、既有逐格结果不变**——边界见 C08-06 |
| `-Profile` 取值 | **不新增**。这不是第六条支线，是主线 01 的扩展；`ValidateSet` 保持 `Mainline/Req02/Req03/Req04/Req05` |
| 其余方案页 | 不共享这 22 个输入框，不做「全局默认值」 |
| 「每列多行值」的表格形态 | 用户已否决，不做 |

**回归判据**：四个支线方案的任何既有验证（Req02/03/04/05 专项、GUI 集成）必须全绿且**输出逐格不变**——
这是「范围只在主线 01」的可执行证明，也是 T64 的必测项。

## 需求原文要点（`文件/优化/项目功能优化01.docx` 全文仅两段）

> 对于方案：主线01：
> 准备运行 APP 开始填充前，对于 B 模板中的 E 列标题 Spec Product Type、F 列标题 Product ID Type、
> I 列标题 Brand Name、L 列标题 Country of Origin - Substantial Transformation、M 列标题 Condition、
> N 列标题 Fulfillment Center ID、O 列标题 Inventory Quantity、X 列标题 Count Per Pack、
> Y 列标题 Multipack Quantity、Z 列标题 Is Prop 65 Warning Required、AB 列标题 Has Written Warranty、
> AC 列标题 Unit、AD 列标题 Measure、AE 列标题 Additional Features (+)、
> AV 列标题 California Prop 65 Warning Text、BS 列标题 Warranty Text、
> BV 列标题 Variant Attribute Names (+)、BW 列标题 Variant Attribute Names 1(+)、
> BY 列标题 Swatch Variant Attribute、CG 列标题 Fulfillment Lag Time、
> CH 列标题 Ships in Original Packaging、CI 列标题 Must ship alone?
> 这些列需要填写的内容由用户先自行在方案主线 01 界面填写数据，运行 app 填充时，
> A 模板每向 B 模板填写一行数据，B 模板上述各列各自填写一行数据。

**（2026-09-21 注：以上引文的 `BW` 一栏已按用户裁决订正，非逐字原文。）** 该 docx 含**两段同构清单**，
对 `BW` 表头名写法**不一致**：**界面字段清单**写 `Variant Attribute Names (+)`，**写入清单**写
`Variant Attribute Names 1(+)`。经用户 2026-09-21 裁决，**正确名为 `1(+)`**，界面清单的 `(+)` 系人为失误
（问答原文见 `HANDOFF.md` 末节）。本块按裁决记 `1(+)`，因此**今后引用原文时须以文件名 + 段别为准**，
不得以本块代替原文；上文「全文仅两段」也只引了其中一段。

## 关键实测：22 个列字母只对 `B模板02` 成立（**先读这一节**）

需求给的是**裸列字母**。实测两个模板的 `Product Content And Site Exp` 工作表第 4 行叶子表头
（`openpyxl`，2026-09-16）：

| 模板 | 需求字母命中 | 结论 |
| --- | --- | --- |
| `文件/01/B模板02.xlsx` | **22 / 22** | 文档 01 主线的目标模板（`docs/REVIEW_REQ02.md` §3、`HANDOFF.md` 第 381 行起已确认：文档 01 的列字母精确对应 `B模板02`） |
| `文件/01/B模板01.xlsx` | **7 / 22** | 同名表头**都在**，但列字母整体前移 |

**因此：22 列必须按三级表头路径定位，不得按裸列字母定位。**
按字母写不会报错——它会把值**静默写进语义完全不同的字段**。例如 `Count Per Pack`
在 `B模板02` 是 `X`，在 `B模板01` 是 `V`，而 `B模板01` 的 `X` 是 `Is Prop 65 Warning Required`。

### 列对照表（实测生成，非手抄）

| 需求列字母 | 叶子表头（第 4 行，精确匹配） | B模板02 实际 | B模板01 实际 | 值类型 | 消歧依据 |
| --- | --- | --- | --- | --- | --- |
| `E` | Spec Product Type | `E` | `E` | 文本 | — |
| `F` | Product ID Type | `F` | `F` | 文本 | — |
| `I` | Brand Name | `I` | `I` | 文本 | — |
| `L` | Country of Origin - Substantial Transformation | `L` | `L` | 文本 | — |
| `M` | Condition | `M` | `M` | 文本 | — |
| `N` | Fulfillment Center ID | `N` | `N` | 文本 | — |
| `O` | Inventory Quantity | `O` | `O` | 数值 | — |
| `X` | Count Per Pack | `X` | `V` | 数值 | — |
| `Y` | Multipack Quantity | `Y` | `W` | 数值 | — |
| `Z` | Is Prop 65 Warning Required | `Z` | `X` | 文本 | — |
| `AB` | Has Written Warranty | `AB` | `Z` | 文本 | — |
| `AC` | Unit | `AC` | `AA` | 文本 | 同名 ×5，取 r3=「Net Content (netContent)」者 |
| `AD` | Measure | `AD` | `AB` | 数值 | 同名 ×5，取 r3 组为空者 |
| `AE` | Additional Features (+) | `AE` | `AC` | 文本 | — |
| `AV` | California Prop 65 Warning Text | `AV` | `AN` | 文本 | — |
| `BS` | Warranty Text | `BS` | `BK` | 文本 | — |
| `BV` | Variant Attribute Names (+) | `BV` | `BN` | 文本 | 同名 ×1（订正前 ×2），需求字母指第 1 个 |
| `BW` | Variant Attribute Names 1(+) | `BW` | 无 | 文本 | 优先匹配修正标题；旧模板兼容第 2 个同名列 |
| `BY` | Swatch Variant Attribute | `BY` | `BP` | 文本 | — |
| `CG` | Fulfillment Lag Time | `CG` | `BX` | 数值 | — |
| `CH` | Ships in Original Packaging | `CH` | `BY` | 文本 | — |
| `CI` | Must ship alone? | `CI` | `BZ` | 文本 | — |

B模板02：需求字母命中 22/22 B模板01：需求字母命中 7/22
（「值类型」列即 C06-04 的已裁决口径。表格由脚本读两个模板的 `Product Content And Site Exp` 第 4 行实测生成，非手抄。）


### 三个重名叶子表头（本项目既有风险，此处同样命中）

| 叶子名 | 出现次数 | 消歧方式 |
| --- | --- | --- |
| `Unit` | ×5 | 取 r3 组为 `Net Content (netContent)` 的那一列（两个模板结构一致） |
| `Measure` | ×5 | 取 r3 组为**空**（独立列）的那一列；另外 4 处在 `Assembled Product *` 组下 |
| `Variant Attribute Names (+)` | `B模板01` ×1、`B模板02` ×1（订正前 ×2） | `B模板01` 只有 1 个 `(+)`；`B模板02` 的 `BW4` 已于 2026-09-21 订正为 `1(+)`，故两列**按表头名即可区分**（`BV4` = `(+)`、`BW4` = `1(+)`，二者仅 r4 叶子名不同，r2 组名 `BU2:BZ2`/r5 机器名/r6 说明仍相同）。**只有旧模板**（两列同为 `(+)`）才需要组内序号：第 1 个 = `BV`，第 2 个 = `BW` |

2026-09-21 标题修正：界面 BV 为 `Variant Attribute Names (+)`，BW 为 `Variant Attribute Names 1(+)`。
BW 优先按修正后的表头名称定位；仅在找不到时兼容旧模板第 2 个 `Variant Attribute Names (+)`。

2026-09-21 用户裁决 + 模板订正：**正确名为 `Variant Attribute Names 1(+)`**，原 `(+)` 系**人为失误**（裁决问答原文
见 `HANDOFF.md` 末节）。同日 `文件/01/B模板02.xlsx` 的 `BW4` 已由 `(+)` 改为 `1(+)`——**全文件仅此 1 格变化**，
`compare_ooxml.py`（部件 4/4 按名对齐、条件格式 sqref 覆盖 56/56、数据验证规则数与覆盖均相等）与逐格比对
（4 张表仅 `BW4` 不同）双重确认**无部件或格式覆盖丢失**。`B模板01` 未改。
⇒ 由此 **`B模板02` 走「按修正标题定位」的主路径**；**旧模板回落路径的覆盖**改由
`tests/verify_mainline_constants.ps1` 合成的**旧表头模板**承担（该脚本已同步反向合成，PASS 标记
`legacy-duplicate-headers`）。

**`B模板01` 只有 1 个 `Variant Attribute Names (+)`**：需求中的 `BW` 在该模板上**没有落点**。
此时必须计入 `skipped` 并给出显式警告后继续（C06-05 已裁决不阻断），**不得按字母回落到 `BW`**。

## 技术约束

1. **常量列不得参与「最后记录行」探测（硬约束）。**
   `Get-LastRecordRowForMappings`（`excel_mapper.ps1:584`）只扫描被映射的目标列来确定追加起点。
   实测（2026-09-16 COM 逐列复测）：`B模板02` **只有 3 行样例数据（第 7–9 行）**，每行 54 列有值，
   22 列常量列在这 3 行上**全部有值**；第 10–19 行仅有 `BS` 列的空样式单元格（无值，`SpecialCells` 不计）。
   而主线 01 的**映射目标列本身就已经到第 9 行**（`D,H,Q,R,S,T,U,V,W,AA,AF–AM,BU,BZ` 实测 last 均为 9），
   故 `existingLastRow` **现在本就是 9**、追加起点**本就是第 10 行**；把 22 列并入 `$resolvedMappings`
   在当前 `B模板02` 上**不会**改变这个结果。
   该硬约束的理由因此是**回归保证**而非当前漂移：常量列一旦参与探测，只要出现「常量列有值、映射列为空」
   的行（换目标模板、或用户先填常量列再跑），追加起点就会静默漂移。
   **常量列必须独立于 `$resolvedMappings`，复用既有逻辑算出的 `writeStart`/`writeEnd`。**
2. **不新增 `-Profile` 取值。** 这是主线 01 的扩展，不是新支线；沿用 `Mainline`。
3. **既有写入路径不动。** `excel_mapper.ps1:1311-1334`（主线/Req02 的列块写入）保持原样，
   常量列在其后追加写入；既有 20 条映射的逐格结果必须与改动前逐字节一致。
   （2026-09-16 T64 实测更正：旧文写「12 组」——那是**合成夹具** `tests/fixtures/A_sample.xls` 的条数
   （`HANDOFF` 第 1883 行），真实 `A模板02.xls` + `B模板02.xlsx` 的主线映射为 **20 条**：
   `D H Q R S T U V W AA AF AG AH AI AJ AK AL AM BU BZ`。）
4. **参数经 GUI 透传**，模式与支线 05 的 `-ShippingTemplateId`/`-FulfillmentCenterId`/`-ActionType`
   一致（`app.py:793-830`）；settings 持久化沿用按方案分组的写法（`app.py:271-300` 的 `req05` 结构）。
5. **写入行数口径不变**：常量列写入行数 = 既有 `rowsWritten`，随 `Visible`/`All` 与隐藏行跳过而变化。
6. 新增常量参数进 JSON 摘要时须**向后兼容**（不改变既有字段含义）。

## 已裁决（C06）— 2026-09-16 用户裁决「按你的建议」，全部采纳 Claude 建议

> 裁决原文：用户 2026-09-16 对 C06-01–C06-06 六项建议回复 **「按你的建议」**。
> 下列即**冻结契约**；`T62` 只需按此细化界面字段名与参数名，**不得改变裁决口径**。

| 编号 | 问题 | **已采纳口径（冻结）** |
| --- | --- | --- |
| C06-01 | 22 列的定位口径 | **按三级表头路径（r3 组名 + r4 叶子名）+ 组内序号定位**。裸列字母**不作为定位依据**，只作为诊断信息写进摘要。理由：实测字母对 `B模板01` 只有 7/22，按字母会静默错位 |
| C06-02 | 用户**未填**的列 | **该列整列不写**（保留模板原值）。**不得**写空串——`B模板02` 样例行 7–9 在这 22 列上全有值，写空串会把样例值清成空白。<br>**（2026-09-16：口径经 `T64` 实测成立；但此处给出的**理由**已被优化 02 节 C09-04 的复核判定不成立，见下方「验证状态」注——**口径不变**，仅理由待统一）** |
| C06-03 | 是否必填 | **22 列都不强制**。界面显示「已填 n/22」计数。**不做**沃尔玛必填项的强校验，也不因缺列阻断 |
| C06-04 | 值类型 | **数值列写数值、其余按文本写入**。数值列 = `Inventory Quantity`(O)、`Count Per Pack`(X)、`Multipack Quantity`(Y)、`Measure`(AD)、`Fulfillment Lag Time`(CG) 共 5 列；其余 17 列文本（含 `Fulfillment Center ID`，形如 `10003242131`，按数值会变科学计数法）。文本列须确保落盘后仍为文本（不得被 `Value2` 再解析） |
| C06-05 | 在 `B模板01` 上运行主线 01 | **缺列计入 `skipped` + 警告后继续**，不整体阻断。但 `BW`（表头名 `Variant Attribute Names 1(+)`；订正前的旧模板为第 2 个 `Variant Attribute Names (+)`）缺失**必须**出现在 JSON 摘要与日志中，**不得静默** |
| C06-06 | 追加到已有输出（`AppendExisting`） | 与 C06-02 同口径：**只写用户填了的列**；写入行区间沿用既有追加起点（不因常量列改变） |
| C06-07 | `Warranty Text` 常量列的水平对齐 | 仅本批实际写入的 `Warranty Text` 数据单元格设置为 Excel“水平对齐：填充”（`xlHAlignFill = 5`）；表头、已有数据、未写入单元格以及其余 21 个常量列的对齐不变 |

**由上述裁决直接导出的实现要点**（`T63` 必须满足）：

1. 定位函数对 3 个重名叶子（`Unit`、`Measure`、`Variant Attribute Names (+)`）必须使用「组名 + 序号」消歧，
   且该逻辑对 `B模板01` 与 `B模板02` 都要成立（两模板的组名结构一致，实测已确认）。
2. 文本列与数值列分两条写入路径；文本列为 17 列，数值列为 5 列。
3. 摘要需能表达「哪些列被跳过、原因是什么」，且包含 `BW` 缺失的显式告警。

**验证状态（2026-09-16，`T64` 独立复跑）**：C06-01–C06-06 六条口径**均已由可执行证据确认**。
其中 C06-02 与 C06-06 **不在验收标准 1–6 的字面范围内**，`T64` 另用「两批追加」单独构造了可证伪场景
——单批跑不出区别，因为写入区外本来就没有值：

1. 第 1 批只填 `BrandName`，`AppendExisting` 到已有输出；
2. 第 2 批只填 `Unit`，再次 `AppendExisting`（`existingLastRow` 318 → `writeStartRow` 322）。

实测：第 1 批列 `I` 的 306 行**仍为原值 `AAA`**、第 1 批区域**0 处改动**；
第 2 批 `AC` 的 306 行**全为 `Inch`**，另外 **20 个未填常量列在新行上全为空**。
→「未填的列整列不写」（C06-02）与「追加不动既有行」（C06-06）**均已由可执行证据确认**。

> **一处措辞矛盾待统一（不影响行为）**：上表 C06-02 给的理由是「写空串会把样例值清成空白」，
> 而本节之后的**优化 02 节 C09-04 的 2026-09-16 复核已判定该理由**「**不成立**」——
> 实测 `existingLastRow = 9`、`writeStartRow = 13`，故追加模式下样例行 7–9 落在写入区**之上**、
> 永不被写到。C06-02 的**行为口径（整列不写）经 `T64` 实测正确**，仅**理由**与 C09-04 冲突。
> 建议后续按 C09-04 的表述统一为「起点随模板而变，一旦落在已有记录之上，写空串就会**覆盖目标行原有的值**」。

## 任务分解

| 编号 | 负责人 | 内容 | 依赖 |
| --- | --- | --- | --- |
| T62 | Codex | 细化优化 01 契约：界面字段名、参数名、settings 键、定位函数与写入/摘要规则 | **已就绪**（裁决已回填） |
| T63 | Codex | 实现：22 个输入框、**常量列/处理记录视图切换（C07 全部 11 项）**、settings 持久化、参数透传、映射器常量列写入与摘要 | T62；**已交付**（`app.py` 14:25:05）；**二轮 15:09:24 已把 3 条既有测试修绿**（实测 `Ran 55 tests ... OK`），并**把视图切换复用到支线 05**（C08 的来源，用户已确认系其要求） |
| T64 | Claude | 独立验证：按下方验收标准逐条复跑，含 `B模板01` 字母错位防护与追加起点对比 | T63 |
| ~~T65~~ | — | **已并入 T63**：C07 的 11 项均在 T63 中实现完毕，不再需要独立实现任务（TASKS.md 同步作废） | — |
| T66 | Claude | 独立验证 **C07 + C08** 交互（验收标准 7、8） | T63、**T67** |
| T67 | Codex | 支线 05 首次默认视图改为「常量列」（**C08-01**，该口径**已被下方 C10 覆盖**），并按 **C08-07** 把支线 05 纳入 `test_controls_fit_at_supported_sizes` 并补可见性断言 | T63；**已完成**（2026-09-16，74 项 Python 全量回归及 Req05 专项通过）。**`T66` 独立复核：自测条数实测为 76（四个模块合计），结论不变**；**`T79` 复跑：C08-07 的体积用例仍全绿，C08-01 的默认态按 C10 重新确认** |

> 编号自 T62 起：**T61 已被 Codex 同日（11:05）的「T59/T60 交付复核」占用**，见 `TASKS.md` 的 Req05 任务表。

明细（含「允许修改模块」）见 `TASKS.md` 的「优化 01 任务」节。

## 验收标准

1. **正确性**：`文件/01/A模板02.xls` + `文件/01/B模板02.xlsx` 跑通后，逐格比对 22 列 = 界面填写值；
   写入行数 = 既有 `rowsWritten`。
2. **不回归**：既有 20 条映射逐格不变（条数更正见技术约束 3）——与改动前实现做整表 A/B 对比（口径同 T59：以
   `git show <改动前提交>:excel_mapper.ps1` 为基线，比对整个已用区域的 `Value2`）。
2b. **范围隔离**：`Req02`/`Req03`/`Req04`/`Req05` 四个方案的既有专项与 GUI 集成回归**全绿且输出逐格不变**；
   不填任何常量值直接跑 `Mainline` 时，输出与改动前**逐字节等价**（= 新功能的关闭态即旧行为）。

> ⚠ **2026-09-17 更正（T79，可执行证据）：「逐字节等价」按字面不可达，本条以「逐格等价」为准。**
> 对照实验：**同一个**映射器、同一组参数连跑 3 次，产出 **3 份不同**的字节流
> （271772 / 271212 / 271135 字节）；基线映射器对自己跑两次同样不同。
> 成因：Excel 会**非确定性地重新序列化整个 OOXML 包**，**任何实现都无法与自身逐字节相等**——
> 故该措辞描述的是一个**不存在于本工具链中的性质**，继续按字面断言会产出**必然假红**的结论。
> **已执行的可测等价物**（两者均由 `T79` 逐方案断言通过）：
> ① 整表 `Value2` **零差异**（`tests/compare_value2.ps1`，五个方案全 0 差异）；
> ② OOXML **部件名集合无增无减**（无丢失）。
> 判据依据见 `docs/VERIFICATION_REPORT.md`（Excel 重序列化整包，非定向补丁）。

> **复跑工具**：标准 2 / 2b 的「整表 `Value2` A/B」用 `tests/compare_value2.ps1`
> （`T64` 新增，可复用）：
> `powershell -NoProfile -ExecutionPolicy Bypass -File tests/compare_value2.ps1 -Left <基线输出> -Right <新版输出> -SheetName <表名>`，
> 打印 `TOTAL DIFF CELLS` 与逐列差异计数。基线用 `git show <改动前提交>:excel_mapper.ps1` 取出（`T59` 口径）。
3. **字母错位防护**：在 `B模板01.xlsx` 上运行时**不得**把值写进「与需求字母相同但语义不同」的列；
   缺失列必须出现在 JSON 摘要或警告中。
4. **追加起点不变**：同一输入下 `existingLastRow` / `writeStartRow` 与改动前一致，
   **在 `B模板02` 样例数据存在时同样成立**。
   实测基线（2026-09-16 T64 独立复跑，基线与新版**各自实测**）：
   `B模板02` 上 `existingLastRow` = **9**、`writeStartRow` = **13**（= 9 + 4，「隔三行」既有口径）；
   `B模板01` 上为 **0** / **7**。改动前后都必须等于该值（该值由**映射列**决定，与 22 列常量列无关）。
   （旧文写 `writeStartRow` = **10**，与实现和基线都不符，已更正——它会让一条**已通过**的标准读起来像失败。）
5. **格式保留**：OOXML 部件无丢失；条件格式 sqref 覆盖不缩小。
   判据是**覆盖范围**，不是规则数（Excel 会合并相邻同规则列，48→43 属正常，见 `docs/VERIFICATION_REPORT.md` 2.2）。
6. **性能**：3000 行规模下总耗时不劣化到 40 秒门槛以上（T55/T58 门槛）。
7. **界面交互（C07 + C08）**：常量列 / 处理记录的视图切换逐条满足下方「界面交互契约（C07）」的
   C07-01–C07-11 与 C07 验收标准 1–12，以及「界面交互契约（C08）」的 C08-01–C08-07 与 C08 验收标准 1–8；
   其中 `720x620` 最小窗口下「处理记录」视图 `log.winfo_height() >= 60` 不得回归，
   主线 01 的 22 个输入框须**全部可见**，支线 05 的三个参数须**默认即可见可填**。
8. **既有测试全绿**：`python -m unittest tests.test_ui_layout tests.test_path_settings` 必须 **0 失败**。
9. **Warranty Text 对齐**：首批与 `AppendExisting` 追加批的 `Warranty Text` 写入数据格均为
   `HorizontalAlignment = 5`；至少一列其他主线常量须与模板对齐一致，证明规则没有扩散。
   **2026-09-16 15:09:24 版已满足**（实测 `Ran 55 tests ... OK`）；
   **C08-07 要求把支线 05 纳入 `test_controls_fit_at_supported_sizes` 后须重新满足**。

## 风险

| 风险 | 说明 | 缓解 |
| --- | --- | --- |
| **列字母错位（最高）** | 22 个字母只对 `B模板02` 成立，按字母实现的错位是**静默**的 | 硬性按表头路径定位；验收标准 3 专项拦截 |
| **重名表头误配** | `Unit`/`Measure` 各 5 处；`B模板02` 的 `BV`/`BW` 连三级路径都相同 | 三级路径 + 组内序号；摘要中记录 `targetMethod` |
| **追加起点漂移（潜在）** | 常量列若参与末行探测会污染 `existingLastRow`。**当前 `B模板02` 上不触发**（映射列本身就到第 9 行），但换模板/先填常量列时是静默漂移 | 常量列独立于 `$resolvedMappings`；验收标准 4 专项拦截 |
| **值被 Excel 再解析** | `Value2` 写字符串会被重解析（`1,234`→`1234`、`12%`→`0.12` 且改写格式），ID 类列失真 | C06-04；ID 类列按文本写入 |
| **界面可读性** | 22 个输入框挤在一页，展开约占 330px 高；最小窗口 `720x620` 下会把日志区压穿既有断言 | **已由 C07 解决**：默认收起 + 按需展开，见下节 |

## 界面交互契约（C07）— 常量列面板折叠（2026-09-16 用户裁决）

> **C14 已取代本节「视图互斥切换」的形态**：常量列不再霸占工作区，改为独立浮窗；运行也不再自动切回处理记录。C07-06（视图状态不写盘）与「已有常量时按钮提示色」的语义继续有效。以下原文保留以便回溯。

> 需求原文：用户 2026-09-16 提出 **「对于方案：主线01界面的主线01的常量列，能否做个隐藏按钮，
> 需要填写的展开，填写完毕则隐藏」**。
> 两处语义点由用户在 2026-09-16 的问答中裁决：
> **①「填写完毕」= 点「开始填充」的时刻；② 默认态已由 C10 更新为每次启动显示“处理记录”，仅当前会话记住上次选择。**
> 本节为该交互的**冻结契约**；实现已由 `T63` 交付（首轮 14:25:05、二轮 15:09:24），
> 原计划承接的 `T65` 已作废并入 `T63`；支线 05 的同类问题见 **C08**（由 `T67` 落实）。

### 实现现状（`app.py` 2026-09-16 **15:09:24** 版，T63 二轮交付）

> 本节以 **Codex 的实现为准**（用户 2026-09-16 裁决「以 CODEX 设计的为主」）。
> 原稿（同日 13:04 版）与复核稿（13:15:29 版）的错处保留在下面「复核更正」一节，作为过程记录。

| 项 | 位置 | 实现 |
| --- | --- | --- |
| 面板 | `app.py:507` 起 | `mainline_constants_panel = ttk.LabelFrame(...)`，内含 Canvas + 垂直滚动条 |
| 输入框 | `app.py:540-556` | 22 个 `ttk.Entry`，网格 **11 行 × 2 列** |
| **计数** | `app.py:586-588` | `mainline_constants_count_label` 挂在 **`log_toolbar`**（即滚动区**外**），随视图常驻 |
| **视图切换** | `app.py:580-585`、`694-698` | `mainline_constants_view_button`（"常量列"）/ `mainline_log_view_button`（"处理记录"）两个互斥按钮；命令经 `_show_active_detail` **按当前方案分派**（主线 01 → `_show_mainline_detail`，支线 05 → `_show_req05_detail`，见 C08） |
| **独占布局** | `app.py:636-656` | `_set_mainline_detail_layout(True)` 时把 `pages`、`row_mode_heading`、`row_mode_options`、`bottom_bar`、`progress`、`summary_label` **全部 `pack_forget()`**；面板以 `place(in_=self.log_frame, relwidth=1, relheight=1)` 占据整片空间。**两个方案共用这一个函数** |
| 默认视图 | `app.py:198-199`、`206` | `_mainline_detail_mode_pref = _mainline_detail_mode = "log"` → **主线 01 首次为「处理记录」**；支线 05 见 **C08-01** |
| 运行时 | `app.py:1047` | `run_mapping` 内 `self._show_active_detail("log", persist=False)` → **运行即切回日志、且不写盘** |
| 视图状态 | C10 | 不再写入或读取 `mainline_detail_mode`；旧键忽略，常量值本身仍恢复 |
| 强调色 | `app.py:330-332`、`436` | `Style().configure("MainlineAttention.TButton", foreground="#b45309")`，有值时切换样式 |
| 运行中禁用 | `app.py:1019`、`1123` | 一并禁用/恢复**两个切换按钮** |
| 窗口 | `app.py:164` | `geometry("900x760")`、`minsize(720, 620)` |

### 空间实测（900×760，默认窗口）

| 量 | 值 |
| --- | --- |
| 22 个输入框内容高度 `inner.reqheight` | **407 px** |
| 「处理记录」视图下 Canvas 视口 | 1 px（面板未上屏） |
| **「常量列」视图下 Canvas 视口** | **569 px** |
| **可见行数** | **11 / 11 全部可见，无需滚动** |

∴ 独占布局把可读性问题**解决干净**：22 个输入框一次全部可见（569 ≥ 407）。

### ⚠ 独占布局的用户可见后果（README 未载，须补）

实测（同上探针）：

| 部件 | 「常量列」视图下 `winfo_viewable()` |
| --- | --- |
| `run_button`（**开始填充**） | **0（隐藏）** |
| `pages`（文件 A/B/输出 三行） | **0（隐藏）** |
| `log` | 1（存在，被面板 `place` 盖住） |

**即：在「常量列」视图下看不到文件路径、也点不到「开始填充」；必须先切回「处理记录」才能运行。**
这是独占布局换空间的直接代价，与 C07-03（运行时自动切回日志）在流程上自洽，
但**属于用户可见行为，`README.md` 目前未提及**，须补写。

### 复核更正（2026-09-16，对本文档原稿）

| 原稿写的 | 复核结果 |
| --- | --- |
| 「默认展开会击穿 `tests/test_ui_layout.py:40` 的 `log.winfo_height() >= 60`」 | **证伪**。实测 720×620 下 `log_h = 66`（≥60）；`py -m unittest ...test_controls_fit_at_supported_sizes ...test_mainline_constants_are_scoped_counted_and_passed_as_json` **两条均 OK**。原稿把未经核验的算术当硬约束论据 |
| 「展开约占 330px」 | **数值错误**。`inner.reqheight` 实测 **550px**；330px 是按「11 行 × 29px」外推的，与实际不符 |
| 「须在 `self.running = True` **之前**、读取 `mainline_constant_vars` **之后**」 | **自相矛盾、无法执行**：`self.running = True` 在 **904** 行，常量读取在 **934-937** 行，904 < 934。正确约束见 C07-03 |
| `ttk.Button(..., anchor="w")` | **无此选项**。实测 `TclError: unknown option "-anchor"` |
| `header.configure(foreground="#b45309")` | **无此选项**。实测 `TclError: unknown option "-foreground"`；须走 `Style().configure(...)`（实测可行） |
| 「现状」表行号与 `880x680` | **全部过期**。Codex 于 13:15:29 重写面板为 Canvas + 滚动条，默认窗口改为 900×760 |

### C07 契约

| 编号 | 问题 | **已裁决口径（冻结）** | T63 交付结果（行号按二轮 `app.py` 15:09:24） |
| --- | --- | --- | --- |
| C07-01 | 折叠形态 | **视图互斥切换**（**不是**原稿的「header + 可折叠 body」，该写法已作废：`ttk.Button` 实测无 `anchor` 选项）。在主线 01 页提供「常量列 / 处理记录」两个互斥视图，同一时刻只显示一个 | ✅ 已实现（`app.py:580-585`、`658-674`） |
| C07-02 | 「已填 n/22」的位置 | **必须移出滚动区**，常驻在切换控件旁。现位于 `mainline_constants_inner` 第 11 行，一滚动就看不见，「填了值→切走→忘了」无从察觉。`mainline_constants_count_var` 变量名与取值口径**不变** | ✅ 已实现：计数挂在 `log_toolbar`（`app.py:586-588`），位于滚动区**外** |
| C07-03 | 自动切到日志的时机 | **点「开始填充」时自动切到日志视图**。调用点：`worker_kwargs` 组装完成、`threading.Thread(...)` 启动**之前**（即 `app.py:1048` 之前）。**运行结束不自动切回常量列**。原稿「须在 `running=True` 之前」自相矛盾，已作废 | ✅ 已实现（`app.py:1047`，`persist=False`） |
| C07-04 | **不做**的自动行为 | **不做**「22 列填满自动收起」——`C06-03` 已裁决 22 列都不强制，用户常只填 3–5 列即认为填毕，该条件基本不触发；且填满后常需回改，自动收起碍事。**不做**「填满自动展开」 | — |
| C07-05 | 启动默认态 | **每次启动均为「处理记录」视图**（即常量列收起）；当前会话内切换方案再返回时可恢复本次手动选择 | ✅ C10 更新 |
| C07-06 | 视图不持久化 | 不再写入或读取 `settings.profiles.Mainline.mainline_detail_mode`；旧键存在时忽略 | ✅ C10 更新 |
| C07-07 | 老 settings 行为 | 即使已有非空常量或旧 `mainline_detail_mode="constants"`，启动仍显示“处理记录”；已填计数和按钮强调色提示用户存在常量 | ✅ C10 更新 |
| C07-08 | 会话选择与当前显示态 | `_mainline_detail_mode_pref` 仅保存当前会话的手动选择，`_mainline_detail_mode` 表示当前显示态；运行时自动切日志只改后者。两者均不写盘，重启统一回到 `log` | ✅ C10 更新 |
| C07-09 | 有数据的提示 | 未显示常量列视图且 `n > 0` 时，「常量列」按钮须以强调色标识。**注意 `ttk.Button` 无 `foreground` 选项**（实测 `TclError`），必须用 `style.configure("...TButton", foreground="#b45309")` 另配样式并切换 | ✅ 已实现：`MainlineAttention.TButton`（`app.py:330-332`、`436`） |
| C07-10 | 运行中的按钮 | `self.running` 为真时**两个切换按钮**一并 `state="disabled"`，`_finish()` 恢复 `normal`。**运行中不强制切换** | ✅ 已实现（`app.py:1019`、`1123`，一并禁用/恢复两个切换按钮） |
| C07-11 | 展开态的空间 | **面板占满可用空间，日志区让位**（用户 2026-09-16 裁决）。现实现为 `place(in_=self.log_frame, relheight=1)`，面板高度 = 日志区高度 ≈ **126–206px**，**并未占满可用空间**：相对 550px 内容仍只显示约 4 行。实现方须让常量列视图拿到足够高度（至少显示多数行），必要时压缩 `summary_var`/`progress` 等非必要区域 | ✅ 已实现且**超出要求**：独占布局（`app.py:636-656`）使 22 个框全部可见（视口 569 ≥ 内容 407） |

### 三个必须分开的状态（实现时不要混成一个字段）

| 状态 | 取值 | 作用域 | 持久化 |
| --- | --- | --- | --- |
| 切换控件的可见性 | 显示 / 隐藏 | 按方案页（仅主线 01 显示两个按钮） | 否（既有逻辑，`app.py:620-626`） |
| **当前显示态** | `constants` / `log` | 全局 | **否**（运行时自动切换只改这个） |
| **会话内手动选择** | `constants` / `log` | 当前 App 进程 | **否**（重启统一为 `log`） |

现实现只有「当前显示态」一个字段（`app.py:197` / `592`），既当偏好又当瞬时态 ——
这正是 C07-08 要拆开的原因。

### 既有测试的同步（**已落实**，2026-09-16 15:09:24）

`tests/test_ui_layout.py:539-583`（`test_mainline_constants_are_scoped_counted_and_passed_as_json`）已按
C07-05/08/09/10 改写并扩充：`:544` 断言默认**不**上屏；`:545-547` 断言按钮与计数可见、且按钮为强调色；
`:548-551` 断言点「常量列」后上屏且样式回落 `TButton`；`:563-568` 断言运行中两个按钮一并 `disabled`；
`:571-574` 断言 `_pref="constants"` 而 `_mode="log"`、且**落盘的只有 `_pref`**；
`:580-583` 断言支线 02 上两个按钮均不可见。

新增 `:585-593`（`test_mainline_constants_view_uses_most_of_the_minimum_window`）覆盖 C07-11。

`tests/test_path_settings.py` 亦已同步：`:71`、`:87` 补 `mainline_detail_mode` 期望值；
`:275-296`（Req05）与 `:318-337`（Mainline）各补「往返 / 老配置回退 / 非法值回退」三组断言。

### C07 验收标准（`T63` 自测、`T66` 独立复跑）

1. 首次启动（无 settings）→ **「处理记录」视图**（常量列不显示）；主线 01 页上两个切换按钮均可见。
2. 点「常量列」→ 22 个输入框可见；点「处理记录」→ 切回日志。**两者互斥**，同一时刻只显示一个。
3. 切到支线 02 / 03 → **两个切换按钮都不可见**；支线 05 按 **C08**、支线 04 按后续 **C09** 显示各自的常量列视图。三个方案的变量、计数和偏好不得串用。
4. 切回主线 01 → 恢复**用户上次手动选择**的视图（不是 AD 之前那个瞬时态）。
5. 点「开始填充」→ 自动切到「处理记录」；**运行结束后不自动切回常量列**。
6. 手动选择与 C07-03 的自动切换都**不写 settings**；关闭并重启 App 后统一显示“处理记录”。
7. 填 2 个值后切到「处理记录」→ 计数**仍可见**并显示 `已填 2/22`（已移出滚动区），
   且「常量列」按钮为 `#b45309`；清空后回落默认色。
8. **空间（C07-11）**：常量列视图可见高度须能显示 11 行中的**多数（≥8 行）**；
   `minsize` 720×620 下不劣于 13:15:29 版现实现。
9. `720x620` 下「处理记录」视图 `log.winfo_height() >= 60`（既有断言不回归）。
10. 运行中两个切换按钮 `disabled`，`_finish()` 后 `normal`。
11. `test_mainline_constants_are_scoped_counted_and_passed_as_json`（按上节更新后）通过，
    `mainline_constants_count_var` 的取值口径不变。
12. **范围隔离**：主线 01 的 22 项值、计数和偏好不得出现在其他方案；支线 04/05 仅复用视图机制，各自字段按 C09/C08 隔离；支线 02/03 无切换按钮。既有 UI 回归须全绿。

**验证状态（2026-09-16，`T66` 独立复跑）**：标准 1–12 已由**独立 UI 探针**确认——我自己写、未沿用
`tests/test_ui_layout.py` 的任何断言，驱动真实窗口用 `winfo_viewable()` 判可见性，**65 项断言全过**；
含 `720x620` 下 `log.winfo_height() >= 60`、支线 02/03 上两个切换按钮均不可见、
点「开始填充」自动切 `log` **但 pref 不变**、运行中 `disabled` 且 `_finish` 后恢复、
三个方案的偏好与字段互不串用、老 `settings.json` 回退与非法枚举回落。
**未覆盖**：总验收标准 1–8 的复跑（`excel_mapper.ps1` 自 `T64` 之后又 **+211 行**，严格说需要复跑）——
见 `HANDOFF.md` 末节。

### 与既有 C06 的关系

本节**不改变** C06-01–C06-06 的任何口径：C07 只约束「22 个输入框怎么显示、何时收起」，
不碰**取值、定位、写入与摘要**。`C06-03`（22 列都不强制）是 C07-04 的直接依据。

### 遗留问题（**已解决**，2026-09-16 15:09:24）

> 下面是 T63 首轮（`app.py` 14:25:05）的失败记录，**作为过程保留**。
> **当前实况：`py -m unittest tests.test_ui_layout tests.test_path_settings` → `Ran 55 tests ... OK`（全绿）。**

实测（2026-09-16，`py -m unittest tests.test_ui_layout tests.test_path_settings`）：

```
FAIL: test_changes_and_clearing_are_saved
FAIL: test_moved_input_is_cleared_without_changing_other_paths (key='source')
FAIL: test_moved_input_is_cleared_without_changing_other_paths (key='target')
Ran 54 tests ... FAILED (failures=3)
```

**`tests/test_ui_layout.py` 全绿**；3 条失败**全部**在 `tests/test_path_settings.py`。

**根因**：`_save_paths` 对 Mainline 组**无条件**写入 `mainline_detail_mode`（`app.py:358-359`），
而 `mainline_constants` 是条件写入（仅当存在非空值）。这两条测试断言的是保存后的**完整字典**，
多出的键即不相等：

```
{'source': ..., 'row_mode': 'Visible', 'mainline_detail_mode': 'log'}
≠ {'source': ..., 'row_mode': 'Visible'}
```

**性质**：这是**契约变更**（settings 新增一个键）带来的**测试未同步**，**不是产品逻辑错误**——
`mainline_detail_mode` 确实**应当**持久化（C07-06）。但按本仓库规矩，契约变更必须**同时更新**
受影响的既有断言；T63 更新了 `tests/test_ui_layout.py`，**漏改了 `tests/test_path_settings.py` 的两条期望**。

**处置与结果**：属 `T63` 的未完成项，Codex 已于 **2026-09-16 15:09:24** 补齐（`tests/test_path_settings.py:71`、`:87` 补上新键期望值，另增四组断言）。
**2026-09-16 15:24 复核：`Ran 55 tests ... OK`，本条关闭。**


## 界面交互契约（C08）— 支线 05 复用视图切换（2026-09-16 用户裁决）

> **C14 已取代 C08-05（独占布局）**：支线 05 的常量列现在同样走独立浮窗，停在常量列也能直接运行。其余条款继续有效。

> 用户 2026-09-16 问答原文：
> **① 「是我让 Codex 加的」** —— 确认支线 05 的「常量列 / 处理记录」切换**是用户授权**，
> 不是 Codex 越界；`PROJECT.md` 顶部「这个只在方案：主线01中实现」（当日早先的说法）自本条起**被明确扩展**。
> **② 历史裁决「默认展开常量列」已被 C10 取代** —— 支线 05 现在每次启动进入“处理记录”。

### 背景：为什么需要 C08

Codex 在 T63 二轮（`app.py` 2026-09-16 **15:09:24**）把 C07 的视图切换**复用到支线 05**：
`req05_panel` 由 `ttk.Frame` + 常驻 `pack`（`HEAD:app.py:389`、`483`）改为 `ttk.LabelFrame` + 独占 `place`
（`app.py:491`、`688-691`），并新增 `_req05_detail_mode`、`_show_req05_detail`、`_show_active_detail` 分派。

由此产生一个**可用性回归**（实测，探针见 `HANDOFF.md`）：

| 实测项（支线 05 默认态） | 值 |
| --- | --- |
| `req05_controls[0..2].winfo_viewable()` | **0 / 0 / 0** —— 三个常量参数默认不可见 |
| `run_button` / `pages`（文件三行） | 1 / 1（可见） |
| 状态栏文案 | 「请选择文件 A、文件 B 和输出位置」——**指向错误原因**（文件已选，缺的是参数） |

即：用户切到支线 05，只看到文件三行和「开始填充」，参数框一个没有；要填必须点「常量列」，
而一点下去文件三行与「开始填充」又被隐藏，来回切换。**C08-01 修掉这个回归。**

### C08 契约

| 编号 | 条款 | 要求 |
| --- | --- | --- |
| C08-01 | 支线 05 启动默认视图 | `_req05_detail_mode_pref` 与 `_req05_detail_mode` 的初值均为 `"log"`；每次启动进入“处理记录” | **C10 覆盖原默认常量列口径** |
| C08-02 | 视图不持久化 | 不再读写 `settings.profiles.Req05.req05_detail_mode`；当前会话内仍记住手动选择 | **C10 更新** |
| C08-03 | 老 settings 行为 | 旧 `req05_detail_mode` 无论取值是否合法均忽略；三个参数值本身继续恢复 | **C10 更新** |
| C08-04 | 计数 | 「已填 n/3」继续挂在切换控件旁；启动处于处理记录且已有参数时，“常量列”按钮使用强调色提示 |
| C08-05 | 独占布局的用户可见后果 | 与 C07 相同：支线 05 停在「常量列」时 `run_button` 与 `pages` **不可见**，**须先切回「处理记录」才能运行**。`README.md` 必须写明 |
| C08-06 | 范围硬边界 | **T67 只改支线 05 的视图。** 支线 05 的映射规则、`Precise Delivery` 写入路径、参数透传与逐格结果**一律不动**；支线 02/03 不改。支线 04 后续由独立需求 **C09** 扩展，不属于 C08 |
| C08-07 | 测试必须覆盖 | 启动进入支线 05 时常量面板不显示、处理记录显示；点击“常量列”后三个参数可见。退出前停在常量列，重启仍回处理记录且参数值保留 |

### C08 验收标准（`T67` 自测；`T66` 与 C07 一并独立复跑）

1. 每次启动切到支线 05 → **停在「处理记录」**；点击“常量列”后三个参数框全部可见可填。
2. 支线 05 退出前停在“常量列”→ 关窗重启 → **回到“处理记录”**，参数值仍保留。
3. 老 settings 中无论是否存在 `req05_detail_mode`、取值是否合法，都不影响启动默认“处理记录”。
4. 支线 05 点「开始填充」→ 自动切回「处理记录」且**不写盘**；运行结束不自动切回。
5. 运行中两个切换按钮 `disabled`，`_finish()` 后恢复 `normal`。
6. 支线 02 / 03 → 两个切换按钮**仍不可见**；支线 04 按后续 C09 显示自己的四项常量，且不得显示或读写 Req05 参数。
7. `test_controls_fit_at_supported_sizes` 纳入支线 05 后仍全绿；C08-07 的新增可见性断言通过。
8. 支线 05 的输出**逐格不变**（C08-06）：同一输入下整表 `Value2` 与改动前一致。

**验证状态（2026-09-16，`T66` 独立复跑）**：标准 1–7 已由**独立 UI 探针**确认（65 项断言全过）——
以下为 C10 之前的历史验证：曾覆盖支线 05 默认 `constants`、手动选择持久化等旧口径；这些默认态与持久化
断言已由 C10 取代。点“开始填充”自动切 `log`、运行中 `disabled`/`_finish` 后恢复、
支线 02/03 上两按钮仍不可见、老 settings 回退与非法枚举回落。
标准 7 的两条 Codex 自测已核对属实：`test_controls_fit_at_supported_sizes`（`tests/test_ui_layout.py:23`）
现**遍历全部五个方案**并对支线 04/05 先切到日志视图；另新增
`test_req04_and_req05_constant_grids_fit_minimum_window`（`:87`）在 `720x620` 下断言逐一无裁切。
**2026-09-17 补跑（`T79`）**：标准 8（支线 05 输出逐格不变）**已确认**——
`tests/probe_profile_equivalence.py` 的支线 05 用例整表 `Value2` **0 差异**，且 OOXML 部件名集合与
改动前基线**完全相等**；`tests/probe_req05_sheet_fallback.py` 15/15 另行确认源表选择行为。
C10/T77 取代的默认态与持久化条款由 `tests/probe_c10_startup_view.py` **16/16** 重新确认。
**未发现产品缺陷。**

---

# 项目功能优化 02（支线 04 的 Unit 常量列填充）— 已实施并通过独立复核

> **状态：C09-01–C09-03 已于 2026-09-16 由用户裁决（问答原文见下；C09-01 于同日复核后改判）；
> 其余各条由既有冻结口径直接导出。`T68`/`T69` 已于 2026-09-16 完成，`T70`/`T71`/`T79`/`T80` 独立复核均已通过。**
>
> **2026-09-16 复核（Claude，可执行证据）**：以 Excel COM 只读复刻 `Get-CellText` 语义重测 B 模板表头，
> 并以 `A模板.xls` + `B模板.xlsx` 实跑 `-Profile Req04 -RowMode All`（`success: true`，7 条映射）。
> 结果**更正了 3 处事实**（4 个 `Unit` 列的 `Path` 其实各不相同；C09-04 的理由不成立；
> C09-06 的真实机制是 `$resolvedMappings` 三处共用），**新增 2 类错位风险**（`AE`、
> 表头读取方法本身），并因前提被推翻而**就 `C09-01` 请用户复核，用户改判为「用既有 `Find-TargetColumn`」**。
> 逐条更正已就地写入下方各行，标记为「复核更正 / 复核补充 / 复核新增」。
> 需求来源为 `文件/优化/项目功能优化02.docx`
> （用户 2026-09-16 12:52 放入，**未跟踪、不入库**——沿用优化 01 的用户裁决「保持未跟踪」）。
> 因该 docx 不入库，**本节完整承载需求原文语义**，后续实现与验证以本节为准。
>
> 与优化 01 的关系：**同一交互形态、不同方案、不同列数**。界面部分直接复用 C07/C08 已交付的
> 「常量列 / 处理记录」切换机制；**定位口径本来也可以沿用优化 01 的「路径 + 叶子」办法**
> （见「关键实测」——四个 `Unit` 列的 `Leaf` 同名，但 `Path` 各不相同）。
>
> ⚠ **2026-09-16 复核更正**：本节初版断言「四个 `Unit` 列在表头路径上完全同名，
> 优化 01 的『组名 + 序号』办法在这里不成立」。**该结论已被实测推翻**：四个 `Unit` 列的 `Path`
> 各不相同，判别段就是各自父级的 `assembledProductLength` / `Height` / `Weight` / `Width`。
> 错误成因——初版探针用裸 `.Text` 与 openpyxl 读表头，**二者都不传播合并单元格的值**，
> 把第 2 行那个跨 `AE:BT` 的组名整段丢掉了，于是「三段路径」被误读成「一段」。
> ⇒ **C09-01 的裁决原建立在这个错误前提上，已请用户复核；用户改判为「用既有 `Find-TargetColumn`」**，
> 即**回到优化 01 那条路**（见「已裁决」表 C09-01）。
> 其余各条不受影响：它们的依据是用户直接裁决或既有冻结口径，与路径同名与否无关。

## 目标

支线 04 增加「Unit 常量列填充」能力：用户在执行填充**之前**，于「方案支线 04」界面为
`AO` / `AQ` / `AS` / `AU` 四列各填一个值；App 每向 B 模板写入一行 A 模板数据，
就把这四个值**原样写入该行的这四列**。

- 取值口径：**每列一个值，同一批内所有写入行相同**（与优化 01 一致）。
- 界面形态：4 个输入框，复用「常量列 / 处理记录」切换视图（**C09-03**）。
- 适用方案：**仅支线 04**。不新增 profile，`-Profile` 的 `ValidateSet` 不变。

## 实现范围（C09-01–C09-03 用户已裁决）

### 在范围内（做）

| 项 | 内容 |
| --- | --- |
| 界面 | **仅「支线 04」页**新增 4 个输入框 + 「已填 n/4」计数 + 复用视图切换 |
| 参数 | 新增常量参数，**仅当 `-Profile Req04` 时**由 GUI 透传 |
| 写入 | **仅支线 04 路径**，向 `Product Content And Site Exp` 的 `AO`/`AQ`/`AS`/`AU` 四列写入 |
| 持久化 | settings 的 `Req04` 组新增常量值字典（与既有 `req05_*`、`mainline_constants` 同构） |

### 不在范围内（明确不做）

| 项 | 说明 |
| --- | --- |
| 主线 01 / 支线 02 / 支线 03 / 支线 05 | **完全不改**：界面、参数、写入路径、既有逐格结果一律不动 |
| **`AC` 列（`Net Content (netContent) > Unit`）** | **绝对不写。** 它是 B 模板中的**第五个 `Unit` 列**，带有自己的数据验证（`AC7:AC9`），但**不在本需求内**。相邻列推导若实现成「找所有叶子名 = Unit 的列」，会误伤它——这是本任务的**头号错位风险**，等同优化 01 的「`B模板01` 字母错位防护」 |
| 既有 7 条映射 | `K`/`J`/`AN`/`AP`/`AR`/`AT`/`CR` 的写入结果**逐格不变**（验收标准 2） |
| `-Profile` 取值 | **不新增** |

## 需求原文要点（`文件/优化/项目功能优化02.docx` 全文仅一段）

> 对于方案：支线04：准备运行APP开始填充前，对于B模板中的AO列标题Unit(字段标题名)、
> AQ列标题Unit(字段标题名)、AS列标题Unit(字段标题名)、AU列标题Unit(字段标题名)四列
> 需要填写的内容用用户先自行在方案：支线04的界面填写，运行app时A模板每向B模板填写一行数据，
> B模板中的AO列标题Unit(字段标题名)、AQ列标题Unit(字段标题名)、AS列标题Unit(字段标题名)、
> AU列标题Unit(字段标题名)四列各自填写一行对应的数据。

## 关键实测（2026-09-16，`文件/04/B模板.xlsx`，只读）

目标工作表：**`Product Content And Site Exp`**（由 `K4 = Shipping Weight (lbs)` 反查命中，
与既有 Req04 契约一致；工作簿共 4 个工作表，只有本表命中，另一张 `Hidden_product_content_and_sit`
的 `K4 = stateRestrictions`）。`UsedRange = A1:CY19`。

行结构（**2026-09-16 对照补全**）：表头 **1–4 行** → **第 5 行是机读字段名**
（`productNetContentUnit` / `productNetContentMeasure` / `features` / `productSecondaryImageURL` ×8 …
目标八列则是 `measure`/`unit` 交替）→ 第 **6 行**是描述 → 数据起始 **第 7 行**。
⚠ `excel_mapper.ps1` 的 Req04 分支**只读 1–4 行**，故第 5 行**不进入 `Path`**；
但它是**表内第二处 `unit`/`measure` 文本**（共享字符串：`AO5 = AQ5 = AS5 = AU5`，`AN5 = AP5 = AR5 = AT5`），
四个目标列在**第 5 行同样同名**——「扫全表找 `unit`」的写法连这一行也会命中。

实测方式：Excel COM **只读**打开 B 模板，按 `excel_mapper.ps1:64-70` 的 `Get-CellText`
（`MergeCells` 为真时取 `MergeArea` 左上角格的文本）复刻其读取语义，逐列拼接 1–4 行得到 `Path`。
下表的 `Path` 为**规范化后**（小写、空白折叠）的形式，即 `Find-TargetColumn` 实际比对的值。

| 列 | `Leaf` | `Path`（1–4 行） | 样例值（行 7–9） |
| --- | --- | --- | --- |
| **AO** | `unit` | `recommended to improve search and browse on walmart website > assembled product depth (assembledproductlength) > unit` | `in` / `in` / `in` |
| **AQ** | `unit` | `recommended to improve search and browse on walmart website > assembled product height (assembledproductheight) > unit` | `in` / `in` / `in` |
| **AS** | `unit` | `recommended to improve search and browse on walmart website > assembled product weight (assembledproductweight) > unit` | `lb` / `lb` / `lb` |
| **AU** | `unit` | `recommended to improve search and browse on walmart website > assembled product width (assembledproductwidth) > unit` | `in` / `in` / `in` |
| （对照）`AC` | `unit` | `required for the item to be visible on walmart website > net content (netcontent) > unit` | `Inch`（**不在需求内**） |

对应的四个 `Measure` 列（既有映射的目标）路径同构，仅末段为 `measure`。

**需求文档的列字母 4/4 正确**（对照优化 01：文档 01 的字母对 `B模板01` 只有 7/22）。
但**不能据此按字母硬写**——模板换版即失效，且本表已证明「字母对」纯属当前版本巧合。

### ⚠ 真正的技术难点：`Leaf` 五列同名，`Path` 才是判别依据

`excel_mapper.ps1` 的 Req04 分支把 **1–4 行**读成 `Path`/`Leaf`（`Get-CellText` 合并区取锚点），因此：

- 全表 `Leaf == unit` 的列共 **5 个**：`AC`、`AO`、`AQ`、`AS`、`AU`；
- 但这 5 个的 `Path` **两两不同**——四个目标列各含自己的 `assembledproduct*` 段，
  `AC` 含的是 `net content (netcontent)`。

⇒ **优化 01 的 C06-01 定位口径（「叶子名 + 路径提示」）在这里原样成立**，
且既有 `Find-TargetColumn`（`excel_mapper.ps1:527-556`）已内建该语义：
`Targets = @('Unit')` + `Hints = @('assembledProductLength')` 等，在 5 个候选里按 `Path` 收窄到 1；
**若收窄后仍多于 1 个，它直接 `throw`（527-556 行 541-543 行），不会静默挑一个**——天然 fail-closed。

> 初版本节在此处写的是「四个 `Unit` 的 `Path` 也都只有 `Unit`、必须另立口径」，
> **已被本表推翻**（成因见节首「复核更正」）。

### 已实测的可用判别依据

1. **四个 `Measure` 列可唯一定位**：既有 Req04 契约已用 `Hints = assembledProductLength /
   assembledProductHeight / assembledProductWeight / assembledProductWidth` 分别命中 `AN/AP/AR/AT`。
2. **每个 `Unit` 就是对应 `Measure` 的右邻列**（偏移 `+1`）——四组目标全部成立。
   但这**只是配对关系的佐证，不是定位手段**（定位已按 C09-01 定稿为 `Find-TargetColumn`）。
   ⚠ **且它不是全表规律**：`AC`/`AD`（Net Content）恰好**反过来**——`AC` 是 `unit`、`AD` 是 `measure`，
   `Unit` 在 `Measure` 的**左侧**。∴ 绝不可实现成「扫全表 `measure` 再取 +1」：那会把 `AD` 也算成目标，
   `AD + 1 = AE`（`Additional Features (+)`，连 `Unit` 都不是）会被写入——比误写 `AC` 更隐蔽。
   已列为验收标准 3 的**负向夹具 B**。
3. **四条独立的数据验证佐证（2026-09-16 对照补全为实测原文）**：目标工作表共 **30 条** `type=list`
   （Closed List）规则；其中**各命中一个目标列的独立规则**为——

   | 列 | 规则 `sqref`（原文） |
   | --- | --- |
   | `AO` | `AO7:AO9 AO10:AO9697` |
   | `AQ` | `AQ7:AQ9 AQ10:AQ9697` |
   | `AS` | `AS7:AS9 AS10:AS9697` |
   | `AU` | `AU7:AU9 AU10:AU9697` |
   | （对照）`AC` | `AC7:AC9 AC10:AC9697` |

   四条 `allowBlank` 均为 `1`，均无跨列合并（本表确有跨列规则，如 `BV7:BW9 BV10:BW9697`，
   故「各自独立」是**有意义的**陈述，证明四个 `Unit` 是四个独立字段而非重复表头）。
   ⇒ 这同时给出**写入后的格式保留判据**：四条规则的 `sqref` 覆盖范围**不得缩小**（C09-10）。
4. 模板样例行 **7–9** 在这四列上已有值（`in`/`in`/`lb`/`in`），第 10 行起为空；
   实测 `existingLastRow = 9`、`writeStartRow = 13`（`= 9 + 4`，合既有 Req04 口径）。
5. **配对关系的结构依据**：第 3 行的字段名两两**合并**（`AN3:AO3`、`AP3:AQ3`、`AR3:AS3`、`AT3:AU3`），
   即 `Measure` 与 `Unit` 共用同一条父表头——这才是「`Unit` 是 `Measure` 右邻」的**真正原因**，
   而不是碰巧成立。`AC3:AD3` 同理（但左右颠倒）。⇒ 同一合并区内的两列被同一条表头绑定，
   若模板换版把这个配对拆开，邻接口径与路径口径会**同时**失效，而 `Find-TargetColumn` 会 `throw`。

## 已裁决（C09）— 2026-09-16 用户裁决

> 裁决原文：用户 2026-09-16 就下列三项分别选择
> **「邻接推导 + 校验 + 字母兜底（推荐）」**、**「四项都不强制（推荐）」**、**「复用切换，默认「常量列」（推荐）」**。

| 编号 | 问题 | **已采纳口径（冻结）** | 来源 |
| --- | --- | --- | --- |
| C09-01 | 四个 `Unit` 列怎么定位 | **用既有 `Find-TargetColumn`（用户 2026-09-16 复核后改判）**：`Targets = @('Unit')`，`Hints = @('Assembled Product Depth', 'assembledProductLength')`，其余三列同构换 `Height` / `Weight` / `Width`；`Fallback` = 文档字母 `AO` / `AQ` / `AS` / `AU`。<br>语义：5 个 `Leaf == unit` 的候选（`AC`/`AO`/`AQ`/`AS`/`AU`）先按 `Path` 收窄到 1；**收窄后仍多于 1 个即 `throw`（fail-closed），绝不静默挑一个**；全部不匹配则退回 `Fallback` 字母，并以 `Method = 'fallback-column'` 在摘要中显式可见。<br>**不得**扫描 `Leaf == Unit`（5 个候选，必命中 `AC`）；**不得**用「扫 `measure` 取 +1」（见「已实测的可用判别依据」第 2 条）。<br>**改判背景**：原裁决为「邻接推导 + 校验 + 字母兜底」，其前提是「四个 `Unit` 的 `Path` 完全同名、优化 01 的办法在这里不成立」——该前提**已被实测推翻**（见节首「复核更正」），故用户改判为**直接用优化 01 那条路**。用户要的三件事（推导 + 校验 + 兜底）在新口径下由 `Find-TargetColumn` 的既有行为一一对应 | **用户裁决（2026-09-16，复核后改判）** |
| C09-02 | 是否强制填写 | **四项都不强制**。界面显示「已填 n/4」计数；缺项**不阻断**运行，**不**做必填校验 | 用户裁决 |
| C09-03 | 界面形态 | **复用「常量列 / 处理记录」切换**；按 C10，每次启动默认“处理记录”，当前会话内记住上次选择，关闭后不持久化 | 用户最新裁决覆盖原默认常量列口径 |
| C09-04 | 用户**未填**的列 | **该列整列不写**（保持目标区域原状）。**不得**写空串——「未填」是「不管这一列」，写空串是「明确要求清空」，二者语义不同（同 C06-02）。<br>**复核更正**：初版给的理由是「写空串会把样例行 7–9 清成空白」，该理由**不成立**——实测 `existingLastRow = 9`、`writeStartRow = 13`，且 Req04 的 `OutputMode` 只决定基准工作簿、**从不清空模板既有记录**（`excel_mapper.ps1:1241-1243`），故追加模式下样例行 7–9 永不被写到。**真正的理由**：起点随模板而变，一旦落在已有记录之上，写空串就会**覆盖目标行原有的单位值**——一次用户并未要求的破坏性写入 | 由 C06-02 导出；**2026-09-16 复核更正理由** |
| C09-05 | 值类型 | **按文本写入**。这四列是 Excel Closed List（`type=list`），模板样例值是 `in` / `lb` 一类的短文本；且须确保落盘后**仍为文本**（不得被 `Value2` 再解析）。**不做**闭集校验（C09-02 已裁决不强制）。<br>**复核补上了具体理由**：这四条的 `formula1` 是 `INDIRECT(IF($E7<>"",SUBSTITUTE(…)))`——候选集**取决于同行 `E` 列（spec product type）的值**，是数据驱动的，应用侧根本无法复现；故「不校验」不是偷懒，而是**唯一可行**的选择。代价是用户填的值若不在该 product type 的列表内，Excel 会给出验证提示——**这是模板行为，不是 App 的缺陷**，`README.md` 如有必要可一句说明 | 由 C06-04 导出；**2026-09-16 对照补充** |
| C09-06 | 末行探测 | **这四个 `Unit` 列不得参与 `existingLastRow` / `writeStartRow` 探测**，探测只扫**既有 7 条映射**的目标列（同优化 01 技术约束 1）。<br>**复核补充了机制与真实风险**：`Get-LastRecordRowForMappings`（`excel_mapper.ps1:610-648`）**只遍历调用方传入的 `$Mappings`**；而 Req04 的 `$resolvedMappings` 被**三处**消费——`:1240` 末行探测、`:1246` `Assert-WriteRegion`（写入区保护）、`:1249` 写入循环（靠 `$mapping.Definition.SourceKey` 取源值）。∴ **把四个常量列直接 `Add` 进 `$resolvedMappings` 会同时**：(a) 让它们**自动参与末行探测**（违反本条）；(b) 让写入循环去取并不存在的 `SourceKey`（`$null` → `Convert-Req04Value`）；(c) 让写入区保护多查四列——**(c) 恰恰是想要的**。<br>**∴ 常量列必须走独立列表，并显式区分**：喂 `Assert-WriteRegion`（要保护），**不**喂 `Get-LastRecordRowForMappings`（不探测）。<br>实测 `existingLastRow = 9` 与四个 `Unit` 列的末值行相同，故**在当前模板上不表现**；风险是**潜伏的**——本模板 `UsedRange` 到第 19 行而探测只到 9，可见两者本就不同源，任何 B 模板只要这四列在更靠下的行有值，追加起点就会被推后 | 由既有 Req04 契约 + 优化 01 技术约束 1 导出；**2026-09-16 复核补机制** |
| C09-07 | 空行准入 | 这四个常量**不参与**「任一映射业务字段非空」的行准入判定——它们是常量，不是源业务字段。源侧准入规则一字不改 | 由 C06 + 既有 Req04 契约导出 |
| C09-08 | 持久化键 | `settings.profiles.Req04.req04_unit_constants`（对象，键为四个稳定标识，值为字符串）。**仅当存在非空值时才写该键**（同 `mainline_constants` 的条件写入）；读取时缺键、类型不符或键非法一律回落默认 | 由 C07-06/07 导出 |
| C09-09 | JSON 摘要 | `mappings[]` 由 **7 条增至 11 条**（新增四条常量列）。四条须能区分定位来源，既有字段保持兼容。<br>**复核补充**：(1) 摘要的 `$result.mappings` 与探测/写入用的 `$resolvedMappings` **是两个不同的结构**，见 C09-06——「增至 11 条」只说**摘要**，绝不可因此去扩 `$resolvedMappings`。(2) 既有 `targetMethod` 的**实测取值只有两个**：`header`（7 条全是）与 `fallback-column`（`Find-TargetColumn` 的退化出口，`:545-553`）。C09-01 已定稿为「既有 `Find-TargetColumn`」，故**无需引入新词表**，四条常量直接用既有的 `header` / `fallback-column` | 由既有 Req04 摘要契约导出；**2026-09-16 复核补充** |
| C09-10 | 格式保留 | 既有 Req04 格式契约一字不改；**新增判据**：`AO`/`AQ`/`AS`/`AU` 四条数据验证规则的 `sqref` 覆盖范围**不得缩小**。<br>**「不缩小」的精确含义（2026-09-16 对照实测）**：改动后四条规则的 `sqref` 必须**仍同时覆盖** `7:9` 与 `10:9697` 两段（原文见「已实测的可用判别依据」第 3 条），且 `type=list` / `allowBlank=1` / `formula1` 三者也须逐字不变。工作簿 30 条规则的总数不得减少 | 由本次实测导出 |

## T68 实施接口细化（Codex，2026-09-16）

以下仅把已冻结的 C09 转成可执行接口，不改变任何裁决：

| 稳定键 | 界面中文标签 | `Targets` | `Hints` | `Fallback` |
| --- | --- | --- | --- | --- |
| `AssembledProductDepthUnit` | 组装后深度单位 | `@('Unit')` | `@('Assembled Product Depth', 'assembledProductLength')` | `AO` |
| `AssembledProductHeightUnit` | 组装后高度单位 | `@('Unit')` | `@('Assembled Product Height', 'assembledProductHeight')` | `AQ` |
| `AssembledProductWeightUnit` | 组装后重量单位 | `@('Unit')` | `@('Assembled Product Weight', 'assembledProductWeight')` | `AS` |
| `AssembledProductWidthUnit` | 组装后宽度单位 | `@('Unit')` | `@('Assembled Product Width', 'assembledProductWidth')` | `AU` |

- GUI 与映射器之间采用单参数 `-Req04UnitConstantsBase64`：内容是 UTF-8 JSON 经 Base64 编码后的对象，键为上表稳定键，值为字符串。选择单 JSON 参数而非四个独立参数，是为了复用主线 01 已验证的中文/空格/引号安全传参路径，并让后续字段增减只改结构化契约。
- settings 使用 `profiles.Req04.req04_unit_constants` 保存同一组稳定键，仅存在非空值时写入；不再保存 `req04_detail_mode`，旧键会被忽略。
- 四个常量建立独立的 `$req04UnitMappings`，只传给 `Assert-WriteRegion` 和常量写入循环；`Get-LastRecordRowForMappings` 与既有数值写入循环继续只接收 7 条 `$resolvedMappings`。
- `mappings[]` 对每个已填写常量追加一项：`source = "GUI 支线 04 常量.<中文标签>"`、`sourceColumn = ''`、`sourceMethod = 'parameter'`，并沿用 `targetColumn` / `targetField` / `targetPath` / `targetMethod`。`targetMethod` 只取 `header` 或 `fallback-column`。
- 表头路径未命中而使用 `Fallback` 时，在 `warnings[]` 追加“未按表头路径定位，已退回列 X”；解析到 `AC` / `AD` / `AE`、四项解析到重复列或仍有歧义时直接 `throw`，不保存输出。

## 界面交互契约（C09-03 的落地）

**直接复用 C07/C08 已交付的机制，不新建一套。** 具体为：

| 项 | 要求 |
| --- | --- |
| 切换按钮 | 支线 04 页显示「常量列 / 处理记录」两个互斥按钮 + 「已填 n/4」计数（挂在 `log_toolbar`，**滚动区外**） |
| 默认视图 | 每次启动均为 **`"log"`（处理记录）**；点击“常量列”后仅在当前会话保留该选择 |
| 独占布局 | 沿用 `_set_mainline_detail_layout(show_constants=True)`：常量列视图下 `pages`（文件三行）、`row_mode_*`、`bottom_bar`（含「开始填充」）、`progress`、`summary_label` 一并隐藏 |
| ⚠ 用户可见后果 | **支线 04 停在「常量列」时看不到文件三行、也点不到「开始填充」，须先切回「处理记录」才能运行。** `README.md` 必须写明（同 C08-05） |
| 运行中 | 点「开始填充」→ 自动切回「处理记录」且 **`persist=False`（不写盘）**；运行中两个切换按钮一并 `disabled`，`_finish()` 恢复 |
| 老 settings 回退 | 旧 `req04_detail_mode` 无论取值如何均忽略；四个常量值本身继续恢复 |
| 范围隔离 | 切到主线 01 / 支线 02 / 支线 03 / 支线 05 → 支线 04 的这四个框**都不可见**；各方案的视图偏好**各自独立**，互不覆盖 |

> 三个方案的会话内显示状态仍须各自独立，避免切换方案时互相覆盖；但按 C10，三者启动默认值统一为 `"log"`，且均不写入 settings。

## 技术约束

- **定位 = 既有 `Find-TargetColumn`（C09-01）**：`Targets = @('Unit')` + 对应 `Hints`（`assembledProduct*`）
  + 文档字母 `Fallback`。`'Unit'` 这个 `Leaf` 天然歧义（实测 **5 个**候选：`AC`/`AO`/`AQ`/`AS`/`AU`），
  **`AC` 靠 `Path` 在解析阶段被排除**，不得靠写入后比对；**收窄失败必须 `throw`**，不得任选其一。
  ⚠ **不得**退化成扫描：既不得「扫全表 `Leaf == unit`」（必命中 `AC`），也不得「扫全表 `measure` 再取 +1」
  （`measure` 也有 **5 个**候选 `AD`/`AN`/`AP`/`AR`/`AT`，其中 `AD` 的 +1 是 `AE`）——见「已实测的可用判别依据」第 2 条。
- **`$resolvedMappings` 不得被常量列污染**（见 C09-06）：它同时喂末行探测、写入区保护与写入循环。
  常量列用**独立列表**，且**只喂 `Assert-WriteRegion`**。
- **不能只依赖列字母**：`Fallback` 只能是**退化路径**，且退化必须在摘要里可见（C09-01）。
- 不得修改 `excel_mapper.ps1` 的 `$columns = @{}` 结构（改成 `[ordered]` 会炸，见 `AGENTS.md` 约束 5）。
- 写入沿用 Req04 既有的**文本/数值分路径**中的文本路径；`Set-CellValue` 若会改写对齐/格式，不得复用。
- 常量写入**不得**改变本批的 `writeStartRow`、行数、间隔行处理与既有 7 列的写法。
- **`AC` 列在整条路径上都必须保持零改动**（写入、格式、数据验证、末行探测）。
- **读表头必须用 COM**：`openpyxl` 与 Excel 的 `.Text` 属性**都不传播合并单元格的值**
  （`AE2:BT2` 的组名只在 `AE2`），据此读 `Path` 会漏掉第 2 行整段。任何复核脚本必须复刻
  `Get-CellText`（`excel_mapper.ps1:64-70`）的 `MergeArea` 锚点语义，否则会得出相反结论。
- 新增 `.ps1` 必须 UTF-8 BOM；PowerShell 二维数组下标减法必须加括号；不得用 `$null` 清空单元格。
- 失败路径沿用既有 Req04 口径：目标公式/合并单元格/保护区域冲突时**停止且不保存输出**。

### 范围声明：前端页面优化（`T73`/`T74`，2026-09-16 用户裁决）

用户 2026-09-16 指示「根据项目及其 app 的功能，进行前端的页面优化」，并作出裁决：
**只做不碰契约的美化**——不改布局结构、不改控件可见性、不改本文件 C07/C08/C09-03
以及 `tests/test_ui_layout.py` 既有 42 条断言所依赖的任何值；保持 Tkinter/ttk 不换框架；
**高 DPI 另开一项，本轮不做**。

> ⚠ **本声明不是对 C07/C08/C09 的任何修订。** 上列条款（含 C07-03「点开始填充自动切回日志视图」、
> C07-09 的 `#b45309`、C07-11 / C08-05 / C09 的「常量列面板占满可用空间、日志区让位」，
> 以及本文档明令**不得合并三个 `*_detail_mode` 字段**）**全部原样有效**。

随之而来的两条已知约束，**本轮不解除**，改动时不得违反：

1. **常量列视图下 `bottom_bar`（含「开始填充」）被 `pack_forget`**，用户在那里点不到运行按钮，
   须先切回「处理记录」——这是 C07-11「面板占满可用空间」的直接后果，属**冻结裁决**，本轮不改。
   `T73` 的 A5 用根级 `<Control-Return>` 调既有 `run_mapping()` 作为**不改契约的等价替代**。
2. **几何预算**：`720x620` 下**处理记录视图**的 `log` 仅 **66 px**，断言要求 `>= 60`，**余量仅 6 px**。
   任何垂直方向的加高都必须附前后对照实测（脚本由 `T74` 提供）。
   注意同一 widget 在**常量列视图**下是 456 px（该视图把固定栈全部 `pack_forget()`），**两者差 7 倍，不可混用**。

## 任务分解

| 编号 | 负责人 | 内容 | 依赖 |
| --- | --- | --- | --- |
| T68 | Codex | **审查本契约并细化**：界面字段名、四个常量的稳定标识与中文标签、参数名、settings 键结构、**四个 `Unit` 列的 `Find-TargetColumn` 三件套（`Targets` / `Hints` / `Fallback`）**、`mappings[]` 与 `warnings[]` 的字段名 | **已完成**；接口见上方「T68 实施接口细化」 |
| T69 | Codex | **实现**：界面（复用切换 + 默认「常量列」）、settings 持久化、参数透传、映射器四列写入与摘要、测试与 `README.md` | **已完成**（2026-09-16）；专项真实映射与 74 项 Python 回归通过，待 T70/T71 独立复核。**`T70`/`T71` 复核：条数实测为 76；映射/格式侧已确认，界面侧 65 项探针全过** |
| T70 | Claude | **独立验证（映射与格式）**：验收标准 1–6、8–9 逐条复跑，含 `AC` 错位防护的**负向夹具** | T69 |
| T71 | Claude | **独立验证（界面交互）**：验收标准 7 逐条复跑 | T69 |

## 验收标准

1. **正确性**：`文件/04/A模板.xls` + `文件/04/B模板.xlsx` 跑通后，逐格比对
   `AO`/`AQ`/`AS`/`AU` 四列 = 界面填写值；写入行数 = 既有 `rowsWritten`。
2. **不回归**：既有 7 条映射（`K`/`J`/`AN`/`AP`/`AR`/`AT`/`CR`）与改动前**逐格不变**——
   口径同 T59：以 `git show <改动前提交>:excel_mapper.ps1` 为基线，比对整个已用区域的 `Value2`。
3. **错位防护（本任务头号风险）**：
   - `AC`（`required… > net content (netcontent) > unit`，样例值 `Inch`）**在任何输入下都不被写入**，
     其值、格式、数据验证全不变；
   - **负向夹具 A（叶子同名错位）**：把 B 复制一份，**交换 `AO` 与 `AC` 的表头文字**后运行——
     必须**报错，或在 `warnings[]` 中显式记录退化到字母兜底**，**不得静默把值写进 `AC`**；
   - **负向夹具 B（邻接反例，复核新增）**：`AD`（`net content (netcontent) > measure`，样例值 `1`）
     与 `AE`（`Additional Features (+)`）**都必须零改动**。这条专门钉死「扫 `measure` 取 +1」的错实现——
     它会误算 `AD` 并把值写进 `AE`；
   - **歧义必须 fail-closed**：构造一个两个候选匹配同一 `Hints` 的夹具，必须**抛错**，不得任选其一；
   - 四个 `Unit` 的定位来源必须逐条出现在 `mappings[]` 中，取值沿用既有的 `header` / `fallback-column`
     （C09-01 改判后**不引入新词表**）。
4. **未填的列整列不写**（C09-04）：只填 2 项时，另外 2 列**在写入区（第 13 行起）保持为空**，
   且样例行 7–9 逐格不变。⚠ **判据必须落在写入区**——样例行在起点**之上**，拿它们当判据是无效断言
   （见 C09-04 的复核更正）。
5. **追加起点不变**（C09-06）：同一输入下 `existingLastRow` / `writeStartRow` 与改动前一致。
   实测基线（2026-09-16，`A模板.xls` + `B模板.xlsx`，`-RowMode All`）：`existingLastRow = 9`、
   `writeStartRow = 13`、`rowsRead = rowsWritten = 306`、`mappings = 7 条`，须逐值相等。
   **加强夹具（复核新增）**：复制一份 B，**只在 `AO`/`AQ`/`AS`/`AU` 四列上、于比其余映射列更靠下的行**填值，
   再运行——追加起点**必须不动**。这是 C09-06 唯一能真正证伪的场景（当前模板上该缺陷不显形）。
6. **格式保留**（C09-10）：OOXML 部件无丢失；条件格式 `sqref` 覆盖不缩小
   （本表实测为 `Q7:Q9697` … `BT7:BT9697` **共 56 段**，其中含 `AC7:AC9697` 与
   `AN7:AN9697` … `AU7:AU9697`）；
   **`AO`/`AQ`/`AS`/`AU` 四条数据验证须同时仍覆盖 `7:9` 与 `10:9697` 两段**，
   且 `type=list` / `allowBlank=1` / `formula1` 三者逐字不变，**工作簿 30 条规则总数不减**。
7. **界面交互**：逐一满足上方「界面交互契约」表——含启动默认“处理记录”、视图选择不持久化、
   旧配置视图键忽略、运行中禁用、范围隔离，以及“常量列”视图下看不到文件三行与“开始填充”。
8. **既有测试全绿**：`python -m unittest tests.test_ui_layout tests.test_path_settings` 必须 **0 失败**；
   并须**新增**覆盖支线 04 常量列的断言（**不得沿用只遍历四个方案的旧循环**——
   `test_controls_fit_at_supported_sizes` 目前不含支线 04 的常量列视图）。
9. **性能**：3000 行规模下总耗时不劣化到 40 秒门槛以上（T55/T58 门槛）。
10. **范围隔离**：主线 01、支线 02、支线 03、支线 05 的既有专项与 GUI 集成回归**全绿且输出逐格不变**；
    不填任何常量值直接跑 `Req04` 时，输出与改动前**逐字节等价**（= 新功能的关闭态即旧行为）。

> ⚠ **2026-09-17 更正（T79，可执行证据）：「逐字节等价」按字面不可达，本条以「逐格等价」为准。**
> 见上方优化 01 标准 2b 的同名更正注记（同一对照实验：同一映射器同参数连跑 3 次产出 3 份不同字节流，
> Excel 非确定性重序列化 OOXML 包）。**已执行的可测等价物**：整表 `Value2` 零差异（五个方案）+
> OOXML 部件名集合无增无减；两者均由 `T79` 断言通过。

**验证状态（2026-09-16，`T70`/`T71` 独立复跑）**：标准 1–6、8、10（逐格等价部分）均已由可执行证据确认——
整表 `Value2` A/B 差异恰为 **1224 = 4×306** 且只落在 `AO/AQ/AS/AU`、既有 7 条映射 **0 差异**；
交换夹具与歧义夹具均 **EXIT=1 且不留输出**（`errorLine 1234` = `AC` 守卫 / `544` = 歧义抛错）；
四个 `Unit` 的 `mappings[].targetMethod` **全为 `header`**（未退化到 `fallback-column`）；
未填列以 `SENT-*` 哨兵落在**写入区**内证明「没写」而非「写成了空」；
加强夹具下追加起点 `existingLastRow=9` / `writeStartRow=13` 不动；
OOXML 59/59 部件无丢失、数据验证 30→30 且 `formula1` 逐字节不变。
标准 7（界面）由**独立 UI 探针 65/65** 确认。
`python -m unittest tests.test_ui_layout tests.test_path_settings tests.verify_path_settings tests.verify_ui_integration` → `Ran 76 tests … OK`。
**2026-09-17 补跑（`T79` 独立复核）**：上述「未覆盖」三项**已全部清除**——
标准 9 性能：3000 行 **支线 04 15.94s** < 40s 门槛（同批 主线 01 28.39s、支线 05 10.19s）；
标准 10 逐格不变：主线 01 / 支线 02 / 支线 03 / 支线 05 **逐格 0 差异**（`tests/probe_profile_equivalence.py` 27/27）；
标准 6 格式保留：`tests/compare_ooxml.py` **EXIT=0**（部件 59/59、数据验证 sqref 覆盖不缩小、公式无增删改）。
「逐字节等价」按字面不可达的更正见上方注记。**未发现产品缺陷。**

> **条数提醒**：本节与相邻各处出现的「74/74」**实测为 76**
> （`test_ui_layout` 42 + `test_path_settings` 17 + `verify_path_settings` 9 + `verify_ui_integration` 8）。
> 建议后续只写「跑哪四个模块」，不写死条数。

## 风险

| 风险 | 说明 | 对策 |
| --- | --- | --- |
| **误写 `AC`** | `Leaf == unit` 共 5 列，只有 4 个是目标；扫描式定位必然命中 `AC` | 定位走 `Path`/Hints（C09-01）；验收标准 3 负向夹具 A |
| **误写 `AE`（复核新增）** | 「扫 `measure` 取 +1」会把 `AD` 也算成目标，`AD + 1 = AE` | 技术约束第 1 条的显式禁令；验收标准 3 负向夹具 B |
| **`$resolvedMappings` 被污染（复核新增，最隐蔽）** | 摘要要求 11 条，若照此扩 `$resolvedMappings`，常量列会**静默加入末行探测**，并让写入循环去取空的 `SourceKey` | C09-06 的机制说明；技术约束「独立列表」；验收标准 5 加强夹具 |
| ~~路径消歧不成立~~ | **已推翻**：四个 `Unit` 的 `Path` 各不相同，「路径 + 叶子」原样可用 | 见节首「复核更正」；C09-01 已经用户复核改判为「用既有 `Find-TargetColumn`」 |
| **末行探测被带偏** | 若这四列在更靠下的行有值（当前模板上不显形） | C09-06；验收标准 5 |
| **写空串覆盖目标行原值** | 用户只填 2 项、且起点落在已有记录之上时 | C09-04；验收标准 4 |
| **读表头的方法本身出错（复核新增）** | 用 `openpyxl` 或裸 `.Text` 会漏掉合并区组名，从而得出「路径同名」的**相反**结论——本节初版即栽在这里 | 技术约束「读表头必须用 COM」 |
| **三个常量方案的会话视图串味** | 三套会话状态必须独立；启动默认统一为 `log` | C10 + 界面契约表末尾的显式禁令 |

---

# 项目需求文档 05 并行功能（边界修复与复验阶段）

> 当前集成分支：`main`（T60 已发布基线 `b66f12e`，2026-09-16）；实现分支
> `feature/req05-parallel` 已合并并推送。以下契约对应已发布的 Req05 状态。
> 本文件下方保留 Req04、Req03 及更早阶段记录，作为既有行为与回归约束；本节描述当前冻结的 Req05 契约。

> 2026-09-16 性能复核：T58 已完成批量 COM 读写与可见行查询优化；五个 profile 的 3000 行逐格对比及既有回归均通过，详见 `HANDOFF.md`。

## 目标

在不改变主线 01、支线 02、支线 03、支线 04 既有行为的前提下，新增支线 05：使用 Excel COM 将文件 A 的 SKU 数据写入文件 B 的 Precise Delivery 工作表副本，并为每个写入行填充用户在界面提供的 Shipping Template ID、Fulfillment Center ID、Action Type。

输出必须是 B 的副本；原始 A/B 不得被覆盖；B 的公式、条件格式、数据验证和非目标工作表必须保留。A.D 为公式列时读取其计算值（`Value2`），不得把公式复制到 B；Req05 数据始终只写值。每批新写入行的 D:G 格式与行高以原始 B 的第一个完整数据行为基准统一应用，用于修复模板中的孤立坏行并延伸有限预格式区；不改变旧数据、间隔行、其他列的单元格值与样式。

## 需求来源与素材基线

- 需求来源：`文件/05/项目需求文档05.docx`。用户于 2026-09-15 更新了该文档；更新正文已删除旧版“导入 单位转换”工作表描述。Claude 只读复核记录 MD5 为 `08DA5C104B0C6F09CE46DE4F126460F7`；文件若被 Word 占用，哈希复核使用共享读取方式。
- 源候选：`文件/05/模板A.xls`，工作表 `Sheet0`，D1 实测为 `自定义`（不是文档字面“自定义SKU”）；D2:D373 共 372 行，实测 66 行隐藏。
- 目标候选：`文件/05/模板B.xlsx`，目标工作表实测为 `Precise Delivery`；另有隐藏说明表 `Hidden_precise_delivery`。目标字段为 D=`SKU`、E=`Shipping Template ID`、F=`Fulfillment Center ID`、G=`Action Type`，分级表头位于第 2、4、5 行，数据起始行为第 7 行。
- 参考产物：`文件/05/物流模板填充结果.xlsx`（306 行，目标数据区第 7–312 行）、`物流模板填充结果01.xlsx`（2296 行）、`物流模板填充结果02.xlsx`（1650 行）。三份均显示 D=SKU、E=`202609999003334741`、F=`10003242131`、G=`Add` 的逐行填充；这些是参考证据，不替代用户对最终口径的裁决。
- 视频：`文件/05/QQ20260914-194326.mp4` 已由 Claude 按 1 fps 抽取 26 帧核验，画面显示选择 A.D 的 306 个可见单元格、在 B.D7 粘贴“值(V)”，并从 E7:G7 向下填充；音轨静音。视频是语义证据，字段正确性仍以需求、模板和逐格比对共同判定。

## 已冻结的 Req05 约束

1. A 的 SKU 源字段按名称优先查找，精确接受 `自定义SKU` 与 `自定义`；列字母 D 只作经过同名表头校验的兜底。
2. B 的目标表按精确工作表名优先；目标叶子表头按字段名/多级表头路径定位，不能用文件名、工作表序号或单一重复叶子名猜测。
3. B 已有数据时，从目标映射列的最后一条记录**紧贴**下一行继续写入，写入起点为末行 + 1（2026-11-27 起取消「隔三行」）；空目标从数据起始行写入；不插入整行、不覆盖旧数据。
4. 每个准入 SKU 写入 D/E/F/G 四列；E/F/G 来自 GUI，去首尾空白、三项均为可选、按 Req05 独立持久化并一律以字符串逐行重复写入；未填写的项在本批对应列写为空文本，不阻止运行；Action Type 不设硬编码白名单。
5. 源行按“SKU 非空”准入；支持 Visible/All，默认 Visible，隐藏且含 SKU 的行计入 `rowsHiddenSkipped`。
6. 映射器必须继续使用 Excel COM；禁止 openpyxl/ExcelJS 保存 B。不得使用 `$null` 清空单元格；PowerShell 二维数组下标减法必须加括号；新增 `.ps1` 必须 UTF-8 BOM。
7. 主线及既有方案的 `-Profile` 默认值、JSON 摘要字段、路径设置注入和原有回归命令保持兼容。
8. 原始 B 的 D:G 通过列/单元格继承样式均为文本格式 `@`；预格式化区实测截止第 584 行，第 585 行起 E/F 字体和行高回落为默认值，预格式区内第 240–242 行也存在相同的孤立异常。Req05 必须以原始 B 的第一个完整数据行（当前模板第 7 行）作为每列格式与行高基准，统一应用到本批全部新写入行；不能以同坐标坏行或现有输出为基准。

## 已关闭的裁决与协调事项

- **C05-01 已修订并关闭**：更新后的需求正文已删除“导入 单位转换”；真实 B 与参考产物均使用 `Precise Delivery`。A 优先精确使用 `Sheet0`；若不存在，则仅按 `自定义SKU` / `自定义` 表头选择唯一候选工作表。零候选或多候选必须列出实际名称并失败，不按序号或任意第一张表猜测。2026-09-16 用户实际文件 `0915选品.xlsx` 已验证唯一候选为 `Sheet1`。
- **C05-02 已关闭**：源表头接受 `自定义SKU` 与 `自定义`，表头优先，核实的 D 列兜底。
- **C05-03 已关闭**：沿用 Visible/All 开关，默认 Visible；真实模板分别为 306/372 行。
- **C05-04 已关闭（已被 C05-09 覆盖）**：原裁决为 E/F/G 在 Req05 settings 中独立持久化、去首尾空白、三项必填并以字符串写入；其中“必填”要求不再生效。
- **C05-05 已关闭**：文件 B 与输出只允许 `.xlsx`，GUI 与映射器双重拒绝其他扩展名。
- **C05-06 已关闭**：用户实际运行方案五后发现第 585 行起显示样式突变。COM 取证确认是第二批 `316:621` 越过模板第 584 行预格式化边界；两份人工长批参考结果在 585 行以后继续保持模板数据行样式。按“只写值且格式不能失效”的原始要求，冻结为上述有限格式延伸例外。
- **C05-07 已关闭**：用户修复后再次报告个别行样式异常。COM 全区扫描确认原始 B 仅第 240–242 行的 E/F 字体和行高异常，而三份人工结果均已统一为标准数据行样式；因此 C05-06 的“只处理溢出行”扩大为“只规范本批新写入行”，仍不回写旧数据或改动间隔行和其他列。
- **C05-08 已关闭**：D:G 按文本格式 `@` 写入。Excel COM 直接读取原始 B 的 D7:G7 均为 `@`；OOXML 显示 D:G 的列样式为 style 2 / numFmtId 49（文本），D/G 空白格没有独立节点。不得依据 openpyxl 对空单元格的 `General` 读值覆盖 Excel 的继承样式结果。
- **C05-09 已关闭**：用户于 2026-09-16 裁决所有常量列均非必填。Req05 的 Shipping Template ID、Fulfillment Center ID、Action Type 去首尾空白后允许为空；App 与映射器都不得因空值阻断，空项在本批对应的 E/F/G 列写为空文本，并继续保持文本格式 `@`。

## 技术方案（已由 Claude 独立审查）

- 新增显式 profile `Req05`，不复用 Req03 的目标工作表选择逻辑。
- `app.py` 新增支线 05 页面：A/B/输出路径、Visible/All 导出范围、Shipping Template ID、Fulfillment Center ID、Action Type；路径和三项输入隔离保存。
- `_run_worker` 通过命令行参数传递三项用户值；`excel_mapper.ps1` 的 Req05 分支负责表头/多级表头定位、末行检测、写入和 JSON 摘要。
- Req05 专项夹具必须来自 `文件/05/` 的副本或固定快照，验证 A.D 公式只取 `Value2`、D/E/F/G、N+4、隐藏行语义、第 240–242 行孤立缺陷被修复、本批所有新写入行按模板第 7 行逐列统一格式与行高、旧数据和间隔行不变、公式保留、原始哈希与失败不留输出；不得用 openpyxl 保存结果。

## 分工

- Codex（主负责人）：实现 Req05 profile、GUI 页面和参数接口；维护 `excel_mapper.ps1`、`app.py`、专项测试、README；修复审查问题，运行主线与支线回归，整合并提交。
- Claude（独立审查）：先阅读本节及 `TASKS.md`、`HANDOFF.md`，核对更新后的需求 DOCX、A/B/参考结果和视频语义；提出验收标准与方案遗漏，审查接口冲突、边界、回归和文档流程；未经协调不修改实现文件。
- C05-01 至 C05-07 已关闭；后续接口变化先写入 `HANDOFF.md` 协调。

## 验收标准

- 在用户确认的 A/B 上，SKU 逐格写入目标 D，E/F/G 对每个写入行等于去首尾空白后的用户输入；未填写时对应列为空，字段不串列、顺序可追踪。
- 空目标从第 7 行（或目标表头扫描得到的数据起始行）开始；已有记录从末行 + 1 紧贴继续（2026-11-27 起取消三行间隔）。
- 源/目标原始文件哈希不变；B 的公式、条件格式、数据验证、非目标工作表与未写入区域保持不变。
- 首批第 7–312 行和第二批第 313–618 行的 D:G 字体、对齐、填充和边框与原始 B 第 7 行对应列一致，数字格式统一为文本 `@`，行高一致；模板内第 240–242 行的孤立异常被修复。
- 源工作表零候选或多候选、表头缺失、目标歧义、非法输入、受保护/合并/公式写入冲突、输出扩展名不符时给出可读失败且不生成伪成功产物。
- Req05 专项与主线 01、支线 02、03、04 既有验证全绿；实际命令、退出码、未覆盖项记录在 `HANDOFF.md`。

---

# 项目需求文档 04 并行功能（历史阶段）

> 本文件顶部描述当前 Req04 分支；下方保留 Req03 阶段记录，作为既有行为与回归约束。

## 目标

在不改变主线 01、支线 02、支线 03 既有行为的前提下，新增支线 04：使用 Excel COM
读取文件 A 的指定工作表和字段，将数据按 B 的字段标题/多级表头定位后写入 B 的副本。
输出必须保留 B 的原生格式、公式、条件格式及其他非目标内容；原始 A/B 文件不得被覆盖。

## 需求文档与素材

- 需求来源：`文件/04/项目需求文档04.docx`（当前 MD5 `A52D5B111165F315B1B75536A0C7349A`）。
- 当前素材：`文件/04/QQ20260914-113414.mp4`（80,571,247 字节，MD5 `C884982987DDD2EB02340BED6E185B26`）与 `文件/04/QQ20260914-130136.mp4`（61,539,852 字节，MD5 `CA88DDA8357F7D2891BF6AC27932807C`）。第二个视频已补充并完成抽帧对照。
- Req04 输入已提供并完成只读身份核对：A=`文件/04/A模板.xls`（MD5 `5082C3928C1FAF6E218F5188E34C0772`），B=`文件/04/B模板.xlsx`（MD5 `B618A89BED1A3C024CD459802A19FC6D`）。A 含 `导入 单位转换`、`价格`、`运费表（公式数据，不动）`；B 含 `Product Content And Site Exp`、说明页、数据定义页和隐藏商品页。
- `文件/04/输出结果.xlsx` 已存在（当前 MD5 `67E5A2A65066813C864938684FC467C6`），仅视为用户现有产物，不作为原始 B，也不在初始化阶段覆盖。

### 新视频对照结论（2026-09-14）

- `QQ20260914-130136.mp4` 时长约 3:07.47，显示目标 B 的 `Product Content And Site Exp`，旧数据到第 9 行，第 10–12 行空缺，新批次从第 13 行写到第 318 行，共 306 个可见源行；这确认了视频中的 `N+4` 追加与可见行数量。
- 对用户现有 `输出结果.xlsx` 的 COM 逐格对照显示：`J`、`K`、`AR` 各 306/306 行与价格 I、单位转换 E 完全一致。
- 输出的尺寸值来自 A 表英寸换算列：`AN` 对应 `长in`、`AP` 对应 `高in`，与需求文档字面列 H/J（厘米原值）不同；实现不能在未裁决前擅自把“原值”改成“换算值”。
- 输出的 `AT` 新批次 306/306 行实际等于 `高in`，而不是 `宽in`；仅 71/306 行与 `宽in` 碰巧相等，属于视频示范中的手工误贴，不得作为标准映射。
- 输出的 `CR` 新批次为 `=CH行+15` 公式，306/306 行均不等于价格表 Q 的源值；这也不是 Req04 的“粘贴为数值”标准。新批次 D 列 SKU 为空，视频未展示 SKU 写入目标 B。
- 上述视频产物差异只登记为审查发现，不覆盖更新后的需求文档；正式实现应按用户确认的契约处理，并对错误示范增加专项回归/拒绝条件。

## Req04 已确认映射

源 A 的工作表按名称区分为 `导入 单位转换` 与 `价格`；目标 B 的工作表和字段按表头名/多级表头定位，列字母仅作经确认的兜底。

| 源工作表 | 源字段 | 目标字段/列 | 状态 |
|---|---|---|---|
| 导入 单位转换 | `重量(lb)两位小数`（E） | `Shipping Weight (lbs)`（K） | 已确认 |
| 导入 单位转换 | `长in`（K） | `Measure`（AN） | R04-01 已确认 |
| 导入 单位转换 | `高in`（M） | `Measure`（AP） | R04-01 已确认 |
| 导入 单位转换 | `重量(lb)两位小数`（E） | `Measure`（AR） | 已确认 |
| 导入 单位转换 | `宽in`（L） | `Measure`（AT） | R04-01 已确认 |
| 价格 | `上架表价格`（I） | `Selling Price`（J） | R04-02 已确认 |
| 价格 | `厂商价MSRP（公式） +10`（Q） | `MSRP`（CR） | R04-02 已确认 |

视频与 `文件/01/B模板02.xlsx` 的层级表头确认 `AP=Height`、`AR=Weight`、`AT=Width`，
更新后的需求文档已正式将宽映射为 `AT`。`E` 同时写 K（Shipping Weight）与 AR（Assembled Product
Weight）已确认。R04-01/R04-02 已冻结英寸列和价格值映射；输出扩展名跟随 B，目标 B 的 D 列本次不写。

## 技术约束

- 继续使用 `excel_mapper.ps1` 的 Excel COM 打开、写入、另存副本；禁止使用 openpyxl/ExcelJS 保存 B。
- 映射器新增显式 `Req04` profile；`Mainline`、`Req02`、`Req03` 默认行为和 JSON 摘要字段保持兼容。
- 目标工作表优先按精确名称定位；字段优先按规范化后的精确表头路径匹配，列字母兜底必须有文档/用户依据；歧义或缺失不得猜列。
- 源 A 的两个工作表必须分别定位；两表通过 `SKU` 字段连接，不按物理行号 zip；按用户选择的导出范围处理两表中的可见行或全部数据行，Visible 模式跳过隐藏/筛选行。两表均必须有非空 SKU；缺失 SKU、跨表无法匹配或重复 SKU 均报错，不得猜测或静默串行写入。
- Req04 默认只允许 `Append`：B 已有记录时从“末行 + 4”（中间保留三行）开始追加；末行检测只扫描 Req04 实际映射的目标列，不能被 B 的公式/常量脚手架干扰。确需覆盖时，才允许用户显式选择 `Replace`，并在 GUI 中二次确认；未确认不得覆盖已有记录。
- 空行准入沿用“任一映射业务字段非空”：全部业务字段为空的行跳过；某个字段为空时仅该目标字段保持空，不影响同一 SKU 的其他字段写入。SKU 为空或未能与另一源表匹配不属于可写入空行，而是连接错误。
- 写入采用数值语义：可完整解析的数字写为数值；数值转换失败按原文本写入，并在 JSON 摘要/GUI 日志中记录 SKU、源字段、原始值和目标字段的警告。目标公式、合并单元格或保护区域冲突时停止且不保存输出。
- Req04 七个新写入目标字段（J/K/AN/AP/AR/AT/CR）使用水平对齐“常规”（Excel `xlHAlignGeneral = 1`）和模板兼容的数值格式 `0.00_);[红色](0.00)`；成功转换的值必须保持真实数值类型。源业务字段若读到 Excel 错误值（如 `#N/A`、`#DIV/0!`、`#VALUE!`），必须报错并且不得生成输出；普通不可解析文本仍按原文本写入并记录警告。
- GUI 增加独立“支线 04”方案页，路径、导出范围和输出状态与其他 profile 隔离；拖放为可选能力，浏览按钮始终可用。
- 新增 `.ps1` 必须 UTF-8 BOM；PowerShell 二维数组下标减法必须加括号；不得使用 `$null` 清空单元格。

## 验收标准

- 在用户确认的真实 A/B 文件上，7 条映射按 SKU 连接逐字段正确，目标列无错位、无串列；Visible/All 两种导出范围均按选择生效。
- 空目标从目标数据起始行写入；已有数据时从最后目标记录行 + 4 写入，三行间隔保留且不插入整行。
- A 的 `导入 单位转换` 与 `价格` 两个源表均能参与同一批次映射，按 SKU 连接并遵循所选 Visible/All 范围。
- B 的公式、条件格式、数据验证、样式、非目标工作表及原始文件哈希保持不变；输出是 B 的副本。
- 源字段表头缺失或重复时，仅可使用需求明确授权的列字母兜底；目标列冲突、缺失/重复/无法匹配 SKU、非支持扩展名、公式/合并写入区均返回可读错误且不生成伪成功产物。数值转换失败不阻断批次，按文本写入并在摘要中可追踪。
- GUI 可切换“支线 04”，四组路径/范围重启后恢复；运行中控件锁定、完成/失败后恢复，黑框不弹出。
- 主线 01、支线 02、支线 03 的既有验证全绿；专项测试、文档和交接记录列出实际命令、退出码及未覆盖项。

## 分工

- Codex（主负责人）：实现 Req04 profile、GUI 页面、专项测试、回归、修复、整合和提交。
- Claude（独立审查）：审查需求/验收、识别字段与接口冲突、检查边界/回归/文档流程；未经协调不改实现文件。

## 当前状态

- 分支：`feature/req04-parallel`，已完成 Req04 实现与验证；本次继续调整导出范围选择。
- T31 已完成：共享需求、约束和验收草案已建立。
- T32 Claude 复审已完成：更新文档确认 `宽 -> AT`，且视频与模板层级一致。A/B 文件已确认，第二个视频已补充并完成登记。
- 用户已确认：两源表按 SKU 连接；导出范围由用户选择（默认仅可见行，也可选择全部数据行）；重量字段同时写入 K 和 AR；Req04 默认 Append，覆盖时须显式 Replace 并二次确认；空行按任一业务字段非空准入，空字段只影响对应目标字段；缺失/重复/无法匹配 SKU 报错；数值转换失败按文本写入并报警告，不阻断批次；尺寸使用 K/L/M 英寸值；价格 I/Q 写入 J/CR；输出扩展名跟随 B；目标 B 的 D 列本次不写。
- T33–T38 已完成；本次导出范围调整及回归结果见 `HANDOFF.md` 最新记录。

## 历史阶段：Req03


## 目标

在不改变主线 01 与支线 02 既有行为的前提下，新增第三条并行流程：把文件 A 的
`自定义SKU`、`SKU价(￥)`、`重量(g)`、`长`、`宽`、`高` 六个字段，按表头名写入文件 B
`导入 单位转换` 工作表的 `SKU(直接从sheet 1导入）`、`SKU价(￥)`、`重量(g)`、`长`、`宽`、`高`
六个目标列，只写数值，不改动 B 自带格式与公式。

- 本阶段素材目录：`文件/03/`
- 需求来源：`文件/03/项目需求文档03.docx`（md5 `8e7f51d29fd41a840fcb50f38582be56`）
- 分支：`feature/req03-parallel`，基线 `14ac950 docs: close req02 branch stage`

## 文件身份（按表头实测确定，不按文件名猜）

`文件/03/` 内没有文件名带 B 的素材。按「哪个工作簿含 `导入 单位转换` 工作表」反查：

| 候选 | 含 `导入 单位转换` | 结论 |
|---|---|---|
| `文件/01/B模板01.xlsx`、`文件/01/B模板02.xlsx` | 否 | 排除 |
| `文件/02/B模板.xls` | 否 | 排除 |
| `文件/03/XPY沃尔玛价格计算.xls` | **是** | **B 文件** |

- **A 文件 = `文件/03/A模板02.xls`**（372 数据行，其中 66 行为隐藏行）。
  `文件/03/A模板01.xls` 只有 8 行且 D 列数据区全空，不能作为本阶段源数据。
  两者与 `文件/01/`、`文件/02/` 下的同名文件逐字节相同（md5 一致），非新增素材。
- **B 文件 = `文件/03/XPY沃尔玛价格计算.xls`**（10,533,888 字节，md5 `7422f104cd1332d7ca99ca005f08bf78`）。
- 两个 mp4 是语义补充材料，`*.mp4` 已被 `.gitignore` 忽略，按 T29 登记名称 + 字节数 + md5。

## 已确认需求

1. `A.D 自定义SKU` → `B 导入 单位转换.A SKU(直接从sheet 1导入）`
2. `A.AA SKU价(￥)` → `B.B SKU价(￥)`
3. `A.AE 重量(g)` → `B.C 重量(g)`
4. `A.AY 长` → `B.H 长`
5. `A.AZ 宽` → `B.I 宽`
6. `A.BA 高` → `B.J 高`
7. 定位顺序：先按表头名（字段标题行）匹配；表头名匹配不到时再用需求文档给出的列字母兜底；
   两者都匹配不到则该字段不传输。
8. A、B 均支持路径选择或拖入窗口；按钮选择保留为后备入口。
9. A、B 自带格式（含公式）不得破坏；写入采用「粘贴为数值」语义，无法按数值写入时按文本写入。
10. B 中已有数据时，在最后一条数据行下方空 3 行后继续写入。
11. `自定义SKU` 需兼容真实业务文件中的表头 `自定义`（A模板01 为 `自定义SKU`，A模板02 为 `自定义`）。

### 语义口径（R03-01/R03-02 用户已裁决；R03-03–R03-05 有视频直接证据）

- **R03-01 行准入（用户已裁决 2026-09-12）**：沿用现有一致逻辑——六个字段任一非空即视为一条数据行。
- **R03-02 隐藏行（用户已裁决 2026-09-12）**：保留既有「仅可见行 / 全部数据行」开关，
  本方案默认「仅可见行」。
  视频侧证：实际操作选择的是筛选后的可见单元格，WPS 状态栏显示 `计数=306`；完整源数据为 372 行。
- **R03-03 视频证据**：两段 mp4 已使用 FFmpeg 完整解码并按时间轴抽帧核对，音轨全程静音。
  视频展示了逐列复制、目标处“粘贴为数值”、筛选后 306 行写入以及第二批次追加。
- **R03-04 追加位置**：第二段视频中目标已有数据为第 2-10 行，第 11-13 行留空，第二批从第 14 行开始，
  直接确认“隔三行”采用 `N + 4`。
- **R03-05 值类型**：SKU 列保持文本；`SKU价(￥)`、`重量(g)`、`长`、`宽`、`高` 在粘贴后被
  转为真正数值。视频通知分别显示“已转为数字，共计306处”和三列尺寸“共计918处”。
  **独立复核（Claude，2026-09-12）**：`文件/03/A模板02.xls` 的 D/AA/AE/AY/AZ/BA 六列
  `Value2` **全部返回 `String`**（如 `AA2` 为 `"47"`、`AA373` 为 `"2.04"`、`AY2` 为 `"50"`），
  源数据本身没有数值类型。因此「转为数值」不是可选优化，而是把文本源还原成 Walmart
  导入所需的数值；照搬 Req02 的 `$cell.Value2 = $value` 直通写法会写入文本。

## 技术约束

- 继续使用 Excel COM 打开、写入和保存 B 副本；不得用 openpyxl/ExcelJS 保存 B。
- **末行检测必须只看被映射的目标列。** 现有 `Get-LastRecordRow` 扫描整个 UsedRange 的常量，
  而 B 的 `导入 单位转换` 中 `Q1:Q5220` 是常量 `@100`，`R2:R5220`、`K2:N16601`、`D2:E16601`
  是公式。实测该表 A/B/C/H/I/J 六列第 2 行以下完全为空，但现有实现会得出 5220 并让首批数据
  从第 5224 行写入。Req03 必须改用「只见映射目标列」的末行检测。
- **目标工作表先按名称定位。** `价格` 表的 A1/B1 与 `导入 单位转换` 的 A1/B1 逐字符相同
  （均为 `SKU(直接从sheet 1导入）`、`SKU价(￥)`），仅靠表头会命中两个表。必须以工作表名
  `导入 单位转换` 为主，退回表头判定时须带上 `重量(g)`/`长`/`宽`/`高`，多命中时报错不猜。
- **表头匹配必须精确。** `重量(g)` / `重量(lb)` / `重量(lb)两位小数`、`长` / `长in` 都是不同
  字符串，归一化只做大小写、空白与不换行空格处理，**不得**做全角/半角括号转换或去符号模糊匹配。
  B 表头 `SKU(直接从sheet 1导入）` 本身即半角左括号 + 全角右括号混用。
- Req03 仅支持 `-WriteMode Append`；`Replace` 继续只对 Req02 开放。
- 写入类型须复现视频结果：SKU 写文本；B/C/H/I/J 五个数值字段将可解析的源文本转换为数值后
  写入 `Value2`，无法解析时按原文本写入。转换只接受完整数字字符串，不能截断或模糊转换。
- 字段级跳过：单个字段源或目标匹配不到时计入跳过并继续；B 的 `SKU(直接从sheet 1导入）`
  列匹配不到时整体失败，不静默产出无主键数据。
- 写入区域含公式或合并单元格时停止并提示，不覆盖。
- 表头名称是首要依据；列字母仅作为需求文档明确记录的兜底。
- PowerShell 二维数组下标中的减法必须加括号。
- 主线 01 与支线 02 既有映射、JSON 摘要字段和验证行为保持兼容。
- `ShelfAssistant(settings_path=...)` 与 `_load_paths` 的字符串类型检查必须保留。
- 可选拖放依赖缺失时 GUI 仍须正常启动并可通过「浏览」完成流程。

## 验收标准

- A模板02 的六个字段按表头名写入 B `导入 单位转换` 的 A/B/C/H/I/J 列，逐格比对无错位、无串列。
- 空目标从第 2 行写入；重复运行时从末行 + 4 写入，中间保留 3 个空白间隔行。
- B 的 `Q`/`R`/`K`/`L`/`M`/`D`/`E` 列既有常量与公式逐格不变；`价格` 与
  `运费表（公式数据，不动）` 两个工作表不得被写入。
- 原始 B 文件 `XPY沃尔玛价格计算.xls` 的 md5 保持不变
  （`7422f104cd1332d7ca99ca005f08bf78`）；输出始终是 B 的副本。
- 六条映射任一条断链时给出可读错误或计入 `skipped`，不猜测相邻列、不静默写入。
- 目标列缺失或歧义时停止；`价格` 表同名字段不得被当作目标写入。
- **R03-06 输出格式（用户已裁决 2026-09-12）**：输出必须沿用 B 的 `.xls` 格式；GUI 与映射器
  均拒绝其他输出扩展名，避免格式转换和扩展名与实际二进制格式不一致的风险。
- 主线 01 与支线 02 不回归：既有 B01 逐格验证、支线 02 验证、追加验证、对齐验证、
  Python unittest 全部通过，结果写入 `HANDOFF.md`。
- 界面可明确选择「支线 03」；三个方案的路径与导出范围互不覆盖，重启后恢复最后页面与各组设置。

## 分工

- Codex（主负责人）：实现 Req03 profile、GUI 第三方案页、测试、修复、整合与提交。
- Claude（独立审查）：需求/验收审查、边界与回归检查、文档与使用流程检查；
  接口冲突先记入 `HANDOFF.md`。

## 当前状态

- 分支：`feature/req03-parallel`，基线 `14ac950`，已创建并切换（2026-09-12）。
- 三份共享文档、Req03 映射器、第三方案 GUI、专项测试和交付文档均已完成（T23–T29）。
  Claude T28 首轮发现的非 `.xls` 输出缺陷已修复，针对性复审通过；最终回归、构建、安装和启动检查通过。
- R03-01 行准入、R03-02 默认导出范围和 R03-06 默认 `.xls` 输出均已由用户裁决；
  R03-03 视频内容、R03-04 `N+4`、R03-05 数值类型均有视频直接证据
  （R03-05 另经源文件类型实测复核）。当前没有待确认的语义项。
- 素材基线已登记：B 文件、docx、A模板01/02 的 md5 见上文与 `HANDOFF.md`。
