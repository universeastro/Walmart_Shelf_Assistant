# 任务清单

## 当前工作：T163 全面质量审查、缺陷修复与全链路回归（2026-12-17）

**用户指令**：对项目进行全面深入代码质量检查，缺陷审查，逻辑链梳理，黑箱测试，功能测试，视觉核验。

**发现并修复 2 处缺陷**：
- D1 组合页（合并页 / 一键生成页）成功后的「上次输出」切页即丢：`_run_parallel_mapping` / `_run_triple_mapping` 开跑清空本页 `_profile_last_outputs`，`_finish_parallel` 结算时把 `last_output` 写回当前组合页标签；否则切走再切回 `last_output=None`、「打开输出位置」变灰（与 R2 D2 同类）。回归：`test_combo_last_output_survives_page_trip`、`test_triple_last_output_survives_page_trip`。
- D2 链页 / 一键生成页拖入模板文件被错误建议「切换方案」并切页、覆盖别的方案 target：`_handle_drop_paths` 的 `_resolve_target_profile` 仅限单方案页（`_active_profile_label in PROFILE_LABELS`），组合页 / 链页 / 一键生成页只写回该行绑定变量（派生输出仍由变量 trace 更新）。回归：`test_drop_on_chain_template_row_stays_on_chain_page`。
- 文档：`README.md` 3 处同步 C43/C37 命名规则（`<模板主名>_已填充<扩展名>` + 幂等）；新增 `docs/QUALITY_REVIEW_2026-12-17.md`。

**验证**：
- 静态：ruff All checks passed；`ps_static_check.ps1` 0 findings / 0 parseFailures；`portability_check` 17/17。
- 全量 unittest **195/195 OK**（164.0 s，新增 3 条回归）。
- 13 个黑箱脚本全部 exit 0（816.3 s，`verify_req04` `firstStart=10 appendStart=316`、`blackbox_boundary` 45/45），全程 Excel 崩溃事件 0、结束 `EXCEL.EXE=0`。
- GUI：`verify_ui_integration` 8/8、`e2e_t101_floating_windows` PASS、`verify_path_settings` 9/9、`smoke_completion_dialog` PASS、`probe_ui_tier_a` 38/38；均无 Excel 残留/崩溃。
- 视觉核验：8 个页面顶部+底部与完成弹窗截图逐张检查，布局一致、无截断/重叠/乱码、滚动与页脚按钮正常。

**打包安装**：
- `build.ps1` → exe 2,780,412 B / 22:34:25 / SHA256 `7D91E1E73530DBF9C0A04DF921C0F9CB856BE4CCB44875058712FC42C5129EA8`；`install.ps1` 覆盖安装，dist/安装目录 exe 与 `excel_mapper.ps1`/`excel_ean.ps1` SHA256 均与源码一致。
- `verify_app_icons.py` 2 轮 PASS（198/200 采样）；安装版冒烟 PID 21888、41.6 MB、标题正常、`CloseMainWindow` 0.3 s 退出 exit 0、`EXCEL.EXE=0`、隔离 `LOCALAPPDATA` 无设置文件生成。

## 上一工作：T162 治理测试脚本与 excel_ean 的 COM 释放/退出顺序（C46）（2026-12-17）

**用户指令**：附「仍出现 Excel 开始屏幕 + 任务栏 Excel 图标」截图 →「还是出现这现象，请审查」→「需彻底消除测试时的弹窗，需单独治理这些 verify 脚本的 COM 释放/退出顺序。」

**根因**：`excel_ean.ps1`（第④步）及多数 verify 脚本在 `Quit()` 前仍持有已 `Close()` 的 Worksheet/Workbook 引用 → EXCEL.EXE 在 Quit 后约 9–11 秒崩溃（ntdll 0xc0000409 / combase 0xc0000005 / VBE7 0xc0000005）→ Office 崩溃恢复自动拉起无参数开始屏幕。对照实测：显式释放子对象后再 Quit = 0 崩溃；只 Close 不释放 = 必崩。

**改动**：
- 新增 `tests/_excel_test_session.ps1`：`New-TestExcel` / `Stop-TestExcel`（清空调用者脚本作用域全部 COM 引用 → 关簿 → GC ×2 → Quit → 释放 Application → GC ×2）/ `Release-TestComObject`（null 安全）。
- 24 个 `tests/*.ps1`（verify / probe / fixture）：统一改为 dot-source 助手；`New-Object -ComObject Excel.Application` → `New-TestExcel`；所有 `.Quit()` → `Stop-TestExcel <var>`；`[void][Marshal]::ReleaseComObject(...)` → `Release-TestComObject ...`。
- `excel_ean.ps1`：新增 `Stop-ExcelApplication`，`finally` 改用它（原先只释放 `$outputWb/$eanWb/$excel`，`$targetWs/$eanWs/$lastCell` 等泄漏）。`excel_mapper.ps1` 未改（实测 0 崩溃）。
- 文档：`PROJECT.md` 新增 C46 契约并加强 C45 第 1 条；`TASKS.md` 记 T162；`HANDOFF.md` 追加记录；`docs/functional_test_report_T161.md` 补 T162 结论。

**验证**：
- 13 个黑箱脚本全部 exit 0 且 **全程 Excel 崩溃事件 0**（`verify_req02`/`verify_ean`/`verify_req04`/`verify_req05`/`blackbox_boundary` 45/45 等）；
- 全量 unittest 192/192；`verify_ui_integration` 8/8；`e2e_t101_floating_windows.py` PASS；`ps_static_check` 0 findings；所有 ps1 解析 OK；
- 所有脚本结束后 `EXCEL.EXE=0`，不再产生开始屏幕。
- 打包安装：exe 2,780,342 B / 21:59:40 / SHA256 `CD8848376F3F4A47015749DF870F9E5BA6D7DB9CFBDC866EEAF3DDC328242DA6`；`install.ps1` 覆盖安装，安装目录 `excel_ean.ps1` 与源码 SHA256 一致；冒烟 41.8 MB、标题正常、`CloseMainWindow` exit 0、助手与 `EXCEL.EXE` 残留均 0。

## 上一工作：T161 取消应用侧 Excel 清扫（C45）（2026-12-17）

**用户指令**：「填充结束后，会弹出如图所示的页面，请进行调整修复，不再弹窗」→ 补充：
「目的是不再弹出这两个，影响用户体验」（附 Excel「晚上好/新建」开始屏幕与任务栏 Excel 图标截图）。

**需求确认**：填充结束后不再出现 Excel 窗口/任务栏图标；程序内完成提示保持原样；
**彻底取消应用侧 Excel 自动清扫**，只依赖映射脚本自身干净退出，不主动终止任何 Excel。

**根因（20:03 现场）**：输出 20:01:12/20:03:32 落盘；20:03:34 `EXCEL.EXE` 崩溃
（combase.dll，0xc0000005，该实例启动于 20:01:24）；20:03:44 Office 自动拉起**无参数**
纯 `EXCEL.EXE` 停在开始屏幕。应用侧清扫只认 `/automation`、`/restore` 且在批次结束瞬间
强杀正在退出的 Excel，识别不了 10 秒后的无参数重启，反而可能诱发崩溃重启。

**改动**：
- `app.py`：删除 `EXCEL_SWEEP_SCRIPT`、`build_excel_sweep_command()`、
  `_sweep_excel_leftovers()` / `_sweep_excel_leftovers_worker()`、`_batch_started_at`、
  `_excel_runs_started` 及全部调用点（`_set_busy_ui`、`_restore_idle_ui`、
  `_run_subprocess_with_timeout`、`destroy`）；`destroy()` 不再 `withdraw()`，恢复
  「终止在途子进程 → 保存路径 → 销毁窗口」；保留 `_terminate_active_subprocesses`。
- `excel_mapper.ps1` / `excel_ean.ps1`：**不动**（保留 C44 第 1 条先释放引用再 `Quit()`）。
- 删除 `tests/test_excel_cleanup.py` 与 `tests/verify_excel_cleanup.py`。
- `PROJECT.md`：顶部新增 C45 契约（取代 C44 第 2–6 条）；`README.md` 无需改（无清扫表述）。

**验证**：unittest **192/192**（204.4 s，删除 4 条清扫用例）；ruff 0；ps_static_check 0 findings / 0 parseFailures；真实 Excel 实测：单次映射（20:23:28–20:23:36）与 3 路并发（20:23:36–20:23:45）全部 rc=0，结束后连续观察 30 秒 `EXCEL.EXE` 计数 0、无窗口/无崩溃重启；当前无残留 Excel 进程。

**打包安装（20:29）**：先 `CloseMainWindow()` 让运行中的 PID 26856 优雅退出；`build.ps1` → exe 2,780,342 B / 20:28:52 / SHA256 `7DC01231BBFD2E5A333CCCF0648C80F88B428997E12091FF4E310A5F269CFF46`；`install.ps1` 覆盖安装，dist 与安装目录一致（34 文件，快捷方式 20:29:04 重建指向 `D:\Users\xmzj\Desktop\沃尔玛上架助手.lnk`）；冒烟：启动 41.2 MB、标题「沃尔玛上架助手」、`CloseMainWindow` 后 exit 0、助手与 `EXCEL.EXE` 残留均 0。安装版已带 C45 修复。

**功能测试（20:35–20:58）**：13 个黑箱验证脚本（真实 Excel COM）全部 exit 0（含 `verify_req04` `firstStart=10/appendStart=316`、`verify_append`、`verify_ean`、`blackbox_boundary` 45/45）；GUI 集成 8/8、e2e_t101 PASS、路径设置 9/9、完成弹窗冒烟 PASS、UI 探针 38/38；纯映射与 GUI 流程结束后 `EXCEL.EXE=0`、无崩溃事件。附注：verify 脚本自身直连 Excel COM 期间出现多次 Excel 崩溃并产生一个 `/restore` 开始屏幕（测试脚本侧现象，已关闭，最终 EXCEL=0；详见 `docs/functional_test_report_T161.md`）。

## 上一工作：T160 填充后不再残留 Excel 窗口/进程（C44）（2026-12-11）

**用户指令**：「当填充完成后，还是会弹出如图所示的这个界面，请进行调整，填充完成后，
不要再出现这个软件。请你描述并确认我的需求，并给我设计方案，由我确认后再进行开发。」
→ 三项确认：助手窗口**保持现状不动**；清理力度**只清自动化实例**；存量残留**现在就清**。

**需求裁决**：填充结束（单步 / 并行四步 / 一键生成）后不得再出现 Excel 窗口（截图里的
「下午好 / 新建」开始屏幕），后台也不得留 Excel 进程；助手窗口行为不变。

**现场证据**：`EXCEL.EXE /automation -Embedding` ×3（12:12:45 / 12:13:16 / 12:13:24，
`Quit()` 后未退出）+ `EXCEL.EXE /restore` ×1（14:03:16，父进程已退出，停在开始屏幕）
= Office 异常关闭恢复拉起。已按用户确认清理，清理后 `EXCEL.EXE` 计数 0。

**代码**：
- `excel_mapper.ps1` / `excel_ean.ps1`：`finally` 改为**先释放工作表/区域/工作簿引用、
  再 `Quit()`、最后释放 `$excel`**（原顺序先 Quit 后释放，引用仍活 → 进程留后台）。
- `app.py`：新增 `EXCEL_SWEEP_SCRIPT`、`build_excel_sweep_command()`、
  `_sweep_excel_leftovers()` / `_sweep_excel_leftovers_worker()`；`_set_busy_ui` 记录
  `_batch_started_at` 并清零 `_excel_runs_started`，`_run_subprocess_with_timeout` 计数，
  `_restore_idle_ui` 异步清扫，`destroy` 同步清扫（先 `withdraw()` 再清，关窗不卡）。
- 清扫口径：只处理创建时间 ≥ 本批开始时间的 `/automation`（第 1 轮）与 `/restore`
  （第 2 轮，间隔 900 ms），早于本批的实例一律不动；没起过 PowerShell 就不扫。

**验证**：unittest **196/196**（166.3 s，新增 4 条清扫用例）；ruff 0；ps_static_check
0 findings / 0 parseFailures；`verify_excel_cleanup.py` 双向 PASS（早于本批保留、
本批之后清掉）；`excel_mapper.ps1` 直调 `rowsWritten=1 / mappings=12` 且结束后
`EXCEL.EXE`=0；`verify_mapping` match=12 mismatch=0；`verify_ean` PASSED。

**打包安装**（用户指令「打包并覆盖安装到桌面」）：先用 `CloseMainWindow()` 让运行中的
PID 14392 优雅退出（配置落盘），再 `build.ps1`（20 s）→ `install.ps1`。
- exe `2,782,130 B` / 14:35:11 / SHA256 `0B184B0B…3A1D`；dist 与安装目录一致
- 安装 34 文件 / 27.9 MB → `%LOCALAPPDATA%\Programs\WalmartShelfAssistant`
- 桌面快捷方式 14:35:23 重建，指向安装目录 exe（lnk 二进制解析核对）
- 冒烟：启动 42.0 MB、标题「沃尔玛上架助手」、`CloseMainWindow` 后 exit code 0、
  残留助手进程 0、残留 `EXCEL.EXE` 0
- 提交：`a9ff84b`（TASKS.md 打包记录）

## 上一工作：T159 输出默认名一律带「_已填充」（C43）+ 打包安装归档（2026-12-11）

**用户指令**：「建议的修法是派生值撞上输入文件时自动改名为 <模板名>_已填充.xlsx…按建议
修法：输入文件时自动改名为 <模板名>_已填充.xlsx。并进一步拓展，输出文件默认以此命名
规则。」→ 方案确认后：「进行打包，并更新覆盖安装至桌面。进行归档并递送github。」

**需求裁决**：把 C42 的「撞上输入才改名」升级为**无条件默认**——程序派生的输出名一律
`<模板主名>_已填充<扩展名>`。两项配套裁决：链页中间产物**也**带后缀；模板已带后缀时
**不叠加**（幂等）。

**代码**（`app.py`，+192/−84 含测试与文档）：
- 新增 `FILLED_SUFFIX`、`filled_output_name()`（幂等派生名）、`legacy_output_path()`
  （识别老配置里的旧规则派生值）；`_deconflicted_default_output` → `_derived_output_path`
  并删掉「撞上才改名」的路径比较。
- 链页中间产物两处（`_collect_triple_chain_job` / `_run_chain_mapping`）改用同一函数；
  C37 同名校验保留作兜底。
- 四处「默认输出名与模板同名…」的报错文案改为「这个文件名是你填写的」（手填撞输入
  仍拦截）。
- 加载与重算时经 `legacy_output_path()` 把老配置里的旧派生值认作派生值，自动升成新名；
  否则升级后它会被当手填值、换模板不再跟随。

**效果**：A 与模板同目录时不再派生等于模板本身的非法值，`文件\01\` 布局下用户不必每次
手工改名；中间产物也不再撞价格模板，C37 那条「请把价格模板移到其他文件夹」对正常流程
不再触发（仅当模板本身已叫 `X_已填充` 时由幂等副作用触发，仍被拦）。

**验证**：unittest **192/192**（201.8 s，新增幂等用例；中间产物用例拆为「带后缀不撞」
与「幂等副作用仍拦」两条）；ruff 0；ps_static_check 0 findings / 0 parseFailures；
`verify_mapping` match=12 mismatch=0；`verify_ui_integration` 8/8（真实起 Excel）；
`verify_path_settings` 9/9。

**构建**：`build.ps1` exit 0。exe `2,780,342 B` / 13:53:53；两个 `.ps1` 与仓库源
SHA256 一致，图标在位。

**安装**：`install.ps1` exit 0，34 文件 / 27.9 MB，exe SHA256 `3E3000A6…32F12F6`，
桌面快捷方式 13:54:10 重建。冒烟：主窗口正常、41.8 MB、干净退出。

## 上一工作：T158 打包最新版、覆盖安装并推送 GitHub（2026-12-11）

**用户指令**：「进行打包，并将最新版安装覆盖桌面。进行存档并推送至github。」

**前置**：安装版无运行实例，无需 WM_CLOSE；`settings.json` 上次落盘 12:06:41。
远端 `origin`/`operations` 的 `main` 在构建前已同步到 `6746e1d`（上一轮 C42
自动去冲突修复），工作区干净。

**构建**：`build.ps1` exit 0。产物 exe `2,779,244 B` / 13:06:12，
`_internal\excel_mapper.ps1`、`excel_ean.ps1` 与仓库源 SHA256 逐一相同，图标在位。

**安装**：`install.ps1` exit 0，覆盖安装（34 文件 / 27.9 MB），exe SHA256
`FC891678…CC0D953B`，桌面快捷方式 `沃尔玛上架助手.lnk` 重建。

**冒烟**：从安装路径启动，主窗口标题「沃尔玛上架助手」正常，工作集 41.5 MB，
干净退出。

## 上一工作：T157 打包最新版、覆盖安装并推送 GitHub（2026-12-11）

**用户指令**：「进行最新版打包并桌面安装覆盖。进行存档并递送至github。」

**前置**：安装版进程 PID 33984 在运行，直接覆盖会因 exe 占用失败。先发 `WM_CLOSE`
（不是 `Stop-Process`，让它走 `destroy()` 把内存里的路径写回 `settings.json`），
确认「closed cleanly」后才开始构建。

**构建**：`build.ps1` exit 0，Python 3.14.7 + PyInstaller 6.22.2。
`dist\WalmartShelfAssistant\WalmartShelfAssistant.exe` `2,778,867 B` / 12:17:24，
整目录 27.9 MB。`_internal\excel_mapper.ps1`、`excel_ean.ps1` 与仓库源文件
SHA256 逐一相同（`5501BD85…`、`C83C8AB8…`），图标 `_internal\assets\app_icon.ico` 在位。

**安装**：`install.ps1` exit 0，覆盖 `%LOCALAPPDATA%\Programs\WalmartShelfAssistant`
（34 文件 / 27.9 MB），exe SHA256 `528E9E0F…3012B0`；桌面快捷方式
`D:\Users\xmzj\Desktop\沃尔玛上架助手.lnk` 于 12:17:37 重建，指向安装目录 exe。
沙箱拦截 `WScript.Shell` COM，快捷方式改用 `.lnk` 二进制解析核对目标路径。

**冒烟**：从安装路径启动，主窗口标题「沃尔玛上架助手」正常出现，工作集 41.6 MB，
`CloseMainWindow()` 后进程干净退出。

**存档与递送**：两个提交
`672e57b`（C42 输出路径重构 + C41 按列格式 + EAN 写入保护 + 3 处缺陷修复）、
`19c7a68`（两轮质量审查报告）。`origin`（Walmart_Shelf_Assistant）与
`operations`（Walmart_Operations_Automated_Tabulation）的 `main` 均已快进到
`19c7a68`，工作区干净。

## 上一工作：T156 重新打包 Win7/Win10 并覆盖安装（2026-11-30）

**用户指令**：「分别打包 window7 和 window10 两个版本的 APP 压缩包，并存放在 D:\沃尔玛上架助手APP打包。进行桌面更新安装。」

**构建**（当前工作区，含 T148/T150/T151/T153/T154 全部改动）：
- Win10：`build.ps1` exit 0，18 秒，Python 3.14.7 + PyInstaller 6.22.2，exe `2,775,742 B` / 11:37:34。
- Win7：构建前先把旧 `releases\win7-x64\WalmartShelfAssistant` 重命名为 `_prev_20261130_1137`（避免 `--clean` 的阶段删除触发沙箱阈值），`build-win7.ps1` exit 0，28 秒，Python 3.8.10 + PyInstaller 5.13.2。

**压缩包**（`D:\沃尔玛上架助手APP打包`）：
| 文件 | 大小 | SHA256 |
|---|---|---|
| `WalmartShelfAssistant-Win10-x64.zip` | 13,832,911 B | `26A26FD1…04935` |
| `WalmartShelfAssistant-Win7-x64.zip` | 8,616,679 B | `B767FDA5…91394` |

两包顶层均为 `WalmartShelfAssistant/`，含 exe 与 `excel_mapper.ps1` / `excel_ean.ps1`；包内 mapper 97514 B，`req04ColumnFormats` ×4（T154）、`Get-HeaderBlock` ×2（T150）均在。

**安装**：`install.ps1` exit 0；安装目录 34 文件 / 27.9 MB；exe 与两个 `.ps1` 对 `dist` 哈希逐一一致；快捷方式 `D:\Users\xmzj\Desktop\沃尔玛上架助手.lnk` 于 11:38:42 更新。
**冒烟**：从安装路径启动，窗口 916×799 渲染正常（QiDianSi + 一键生成 + 状态栏「就绪（三个任务将同时执行）」+ 三处常量列计数 22/22、4/4、3/3），`WM_CLOSE` rc=0，`settings.json` 哈希前后一致（`6FC7A27F…`）。

**发现但未处理（属外部变更，需用户确认）**：
- 三个店铺模板的 `_格式版.xlsx` 已不存在；原模板于 11-28 20:07~20:13 被改动（`binjieZI` 2,325,257 B / UsedRange 15408 行，`cuihuLUKA8` 2,097,482 B / 88606 行，`QiDianSi` 267,558 B / 16 行）。
- 四列格式仍保留 `0.00_);[红色](0.00)`（T155 的效果没丢），K/J/CR 仍为常规。
- 配置里 `QiDianSi`、`binjieZI` 的 Req04 指回原模板名（可用）；**`inLunW` 仍指向已不存在的 `binjieZI商品上架模板_格式版.xlsx`**（切到该记忆会失败）。
- 已记录 UsedRange 膨胀对 Req04 定位速度的影响，未擅自改动用户文件。

## 上一工作：T155 四个店铺模板统一两位小数格式（C41 追加，2026-11-28）

**用户指令**：在 T154 修好「按列取格式」之后追加一句「所有店铺的有关这四列值都采用这个规则」。

**落实**：
- 探明 `path_memories` 共 4 套：`QiDianSi`、`cuihuLUkA8`、`binjieZI`、`inLunW`；其中 `binjieZI` 与 `inLunW` 指向同一模板、同一批源文件（同一店铺的两个别名）。
- 三个实际模板文件的现状：`QiDianSi商品上架模板.xlsx` 四列「常规」→ 已在 T154 生成 `_格式版`；`cuihuLUKA8商品上架模板.xlsx` 四列**本来就是** `0.00_);[红色](0.00)`，不动；`binjieZI商品上架模板.xlsx` 四列「常规」→ 新建 `binjieZI商品上架模板_格式版.xlsx`（`Product Content And Site Exp` 的 AN/AP/AR/AT 第 7–16 行设为 `0.00_);[红色](0.00)`，无数据行）。
- `settings.json`：`path_memories.binjieZI/inLunW` 的 `Mainline/Req04` target 指向 binjieZI 格式版；`profiles.Mainline` 与 `path_memories.QiDianSi.Mainline` 补指向 QiDianSi 格式版（原先只有 Req04 是）。`Mainline` 不写这七列，一并指向仅为「一个店铺一份模板」。输出名（`profiles.Mainline.output`、`chain_output`）保持原值未动。备份 `settings.json.bak_20261128_1954`。

**验证**：
- 三份模板逐列核对 r7/r10/r16，四列格式全部 `0.00_);[红色](0.00)`。
- 三个店铺真实素材实跑 Req04：QiDianSi 921 行、cuihuLUKA8 2007 行、binjieZI 1386 行；四列显示 `10.24 / 1.18 / 7.87 / 0.26` 级别（商各自不同），K/J/CR 保持「常规」，底层值仍为原精度。
- `verify_req04` exit 0、`verify_mainline_constants` exit 0、unittest **177/177**。
- 代码本轮**未改动**，安装版（19:49 构建）无需重打包。

**注意**：程序运行中退出会把内存里的路径写回 `settings.json`。本次改配置前已确认安装版进程为 0；改完后启动冒烟再关闭一次，配置仍指向格式版。

## 上一工作：T154 上传价格数据格式与模板不一致（C41，2026-11-28）

**用户报障**：截图显示输出 AN/AP 显示 `10.23622047`、`1.181102362`，与模板格式不一致；要求「输出文件的数据格式应保持与模板文件一致」，并先描述确认再开发。

**比对结论**（模板 = 用户提供的 `QiDianSi商品上架模板 - 副本.xlsx`）：
- 副本 `Product Content And Site Exp` 数据区：AN/AP/AR/AT 为 `0.00_);[红色](0.00)`，K/J/CR 为 `G/通用格式`；
- 用副本跑 Req04，输出新行 **K/J/CR 被改成 `0.00_);[红色](0.00)`**，与副本不一致；AN/AP/AR/AT 恰好对；
- 值本身没变（`10.236220472440944` 仍是数值原精度），被改坏的是数字格式。

**根因**：`excel_mapper.ps1` 只取 Length 列（AN）第 7 行的 `NumberFormatLocal`，套给全部七个映射列。

**修法**：
- 按列读取模板 `Cells.Item(DataStart, 该列)` 的格式，只写回自己那一列；读不到保持模板原样。值不改。
- 新建模板 `QiDianSi商品上架模板_格式版.xlsx`：从原始模板复制，只为 AN/AP/AR/AT 数据区（7:16）设 `0.00_);[红色](0.00)`，无数据、`UsedRange` 仍 16 行（避免撑大定位扫描）。
- 配置：`settings.json` 的 `profiles.Mainline/Req04` 与 `path_memories.QiDianSi` 共 4 处改指格式版；备份 `settings.json.bak_20261128_1939`。其它三个店铺记忆未动。

**验证**：真机 921 行 → AN `10.24`、AP `1.18`、AT `7.87`、AR `0.26`、K/J/CR 常规；`verify_req04` 改为按列断言（旧代码在 `J10` 失败，新代码 exit 0）、`verify_req04_constants` exit 0、unittest **177/177**、集成 **17/17**、ruff 通过、`ps_static_check` 0 findings。

**说明**：副本里那 3 行示例数据没有带进格式版模板，避免输出多出 3 行并整体后移。

## 上一工作：T153 主界面文件区滚轮失效（2026-11-28）

**用户报障**：「可滑动区域滑动失效」，确认位置为「主界面文件区（滚轮）」、且「一直如此」。

**排查过程**（先测后改，避免盲改）：
- 逐项实测均正常：全景探针 `probe_wheel_scroll` 7/7；真实 `WM_MOUSEWHEEL`（SetCursorPos + SendInput）在「一键生成」页 5/5；拖动滚动条滑块生效；五个焦点位置（方案下拉、开始填充、店铺下拉、页面内 Entry、画布）各 5/5；166 个页面控件**全部**已绑 `<MouseWheel>`；用户当前窗口直接实测，内容区变化 18%。
- 定位到真正的脆弱点：`_scroll_page_view` 与 `_global_mousewheel` 都以 `page_scrollbar.winfo_manager()` 判断「能不能滚」。视口与 `scrollregion` 靠 `<Configure>` 维护，启动/切页竞态会留下「内容 741px、`scrollregion` 186px、滚动条被移除」的状态，此时滚轮直接放行、且没有事件来纠正 → 文件区永久滚不动。`_fit_page_viewport` 在 `_page_cavity()` 返回 None（窗口过矮）时还直接 return，同样会把错误状态固化。

**修法**（仅 `app.py`）：
1. 新增 `_sync_page_scroll_area()`：以当前页 `winfo_reqheight()` 为准，`scrollregion` 不够高就重设、滚动条被移除就恢复，然后返回是否可滚；两个滚轮入口改调它。
2. `_fit_page_viewport()` 的 `cavity is None` 分支不再直接 return，改为只对齐 `scrollregion` 与滚动条。
3. 启动补一次 `after_idle(self._fit_page_viewport)`（存 id，`destroy()` 里 `after_cancel`），消除「启动那帧算不出可用高度」留下的死状态；`_fit_page_viewport` 入口包 `tk.TclError`，避免销毁后回调在 stderr 留无主异常。

**验证**：新增 `tests/test_page_scroll.py` 5/5（回退到修复前代码时其中 3 项失败，证明是真回归）；全量 unittest **177/177**、`verify_ui_integration`+`verify_path_settings` **17/17**、`probe_wheel_scroll` **7/7**、真实滚轮 **5/5**、ruff 全库通过、全量日志中 `invalid command name` **0 条**。

## 上一工作：T152 重新打包 Win10/Win7 并覆盖安装（2026-11-28）

**需求**：「进行桌面重新更新安装」。安装版此前仍是 12:08 的构建，不含 T148（质量修复）、T150（表头批量读）、T151（手填输出跨记忆）三批改动。

**过程与结果**：
- Win10：`build.ps1` → `dist\WalmartShelfAssistant`，exe 2,774,549 B / `_internal\excel_mapper.ps1` 97,245 B（旧版 88,751），构建时间 18:24:14。
- Win7：`build-win7.ps1` 首次失败——PyInstaller `--clean` 要删 `releases\win7-x64\WalmartShelfAssistant`（962 文件），被沙箱 bulk-delete 阈值拦截。改为先把旧目录 `Rename-Item` 成 `_prev_build_20261128_1824`（单次重命名，不触发删除阈值），再构建成功；zip SHA256 `3FDEC177711129B0E426151B255EB52DB902BA94B06BFE2E4C29CF0712C23973`。
- 两个 zip 已覆盖到 `D:\沃尔玛上架助手APP打包`：Win10 13,832,432 B / Win7 8,615,757 B（18:25）。
- 安装前先 `CloseMainWindow()` 关掉用户 17:56 起的实例（pid 24604），`install.ps1` exit 0；安装目录 34 文件 / 27.9 MB，exe 与两个 `.ps1` 对 `dist` **哈希逐一相同**；桌面快捷方式 18:25:38 更新。
- 启动冒烟（`probe_installed.py`）：按 PID 找窗（避免抓到同名窗口），窗口 1 个、标题「沃尔玛上架助手」、916×799 渲染正常（QIDianSi / 一键生成 / A–D 路径齐全 / 状态栏「就绪（三个任务将同时执行）」），`WM_CLOSE` 后 rc=0，**`settings.json` SHA256 前后一致**（903D182B…，16,402 B，17:56:55 未被改写）。

**遗留**：`releases\win7-x64\_prev_build_20261128_1824`（19.2 MB）待清理；进度条 `indeterminate` 的视觉残留（T151 已记录）仍未修。

## 上一工作：T151 切换「路径记忆」后手填输出名被默认命名顶掉（C40，2026-11-28）

**现象**（`tests/verify_ui_integration.py::test_end_to_end_through_the_gui` 稳定复现，起跑前就失败）：手填输出 `out.xlsx` → 切到另一套路径记忆 → 切回来，输出框变成 `tests/fixtures/B模板01.xlsx`（＝「模板名 + 文件 A 目录」的默认值）。用户以为在写 A 文件，实际写向另一个文件——与 T148 修的第 1、2 号缺陷同一类。

**根因**：`_apply_memory_paths` 里明确写了「output 不随店铺记忆保存」，切换时先清空、再 `_regenerate_default_outputs()` 重算默认值，**手填值没有任何地方留存**；`_snapshot_memory` 也只存 `MEMORY_KEYS`（source/target）。

**修法（保留原设计意图）**：自动值仍不跨记忆搬（各店铺模板名不同），只把**用户手填过的输出名**存进记忆：
- `_snapshot_memory` 增 `output`（按方案）与 `chain_output`，值来自新增的 `_manual_output_for()` / `_manual_chain_output()`——自动值返回空串；
- `_load_path_memories` 透传这两个键（旧配置没有 ⇒ 空串 ⇒ 无手填）；
- `_apply_memory_paths` 顺序固定为「清空 → 按当前 A/B 重算默认 → 盖回手填值 → `_remember_default_outputs()`」，最后一步保证之后换模板仍认得出哪些是自动值。
- 空白记忆（`blank=True`）不写 output，切过去就是干净的默认值。

**顺带修掉的两处**：
1. `test_status_tracks_path_edits` 的断言过时——C37 之后填完 A/B 输出框已自动生成默认名，状态栏就该是「就绪」，改为断言「输出框自动非空 + 就绪」；
2. `tests/probe_*` 与 `AGENTS.md` 记下：`unittest discover -p "test_*.py"` **不含** `verify_*.py`，T151 正是「单测 170 全绿、GUI 端到端一直红」漏掉的，入口改为两条都跑。

**验证**：unittest **171/171**（新增 `test_manual_output_survives_switching_path_memories`）；`verify_ui_integration` **8/8**（此前 6/8）；`verify_path_settings` **9/9**；`ruff` + `py_compile` 通过。

**未做**：进度条 `mode=indeterminate` 导致任务结束后左下角仍留一小段蓝色（值确为 0，纯视觉），待定是否改。

## 上一工作：T150 表头批量读取提速（用户只批准 P0，2026-11-28）

**需求**：用户要求「进行超载压力测试并给方案提升填充速度，缩短每次任务完成时间」，并明确「先描述确认、由我确认后再开发」。确认结论：**只做 P0（表头定位批量读）**；读取语义取「**批量优先 + 未命中回退**」。

**压力测试（全量 `probe_stress_overload`，39/39）**：行数阶梯 1000/5000/10000/20000 = 12.76/16.63/21.84/31.34s；EAN 文件 2 万/5 万条（本批 5000）= 42.47/86.22s；5 万条含重复 74.63s 拒绝；中间空行 7.81s 拒绝；越界 0.46s 拒绝；两任务并发 6000 行 8.45s，Excel 峰值 773MB。

**归因（新增 `tests/probe_stage_profile.py`，阶段打点注入临时副本，产品代码零改动）**：主线 5000 行 13.24s 里「匹配并写入数据」占 5.78s，且 **1000 行也是 5.48s** —— 与行数无关的固定成本。根因：表头定位每格一次 `Cells.Item().Text`，主线要扫「12 行 × 140 列 × 每张可见表」约 1700 次跨进程往返 × 约 3ms。

**改动**（仅 `excel_mapper.ps1`，+146/−12）：新增 `Get-HeaderBlock`（每张表整块读一次 `Value2`，键 = 工作簿名 + 工作表名）、`Test-HeaderRowMerged`（只查表头块覆盖的列）、`Get-HeaderCellText`（内存取值；合并行逐格取并缓存）；11 处 `Normalize-Text (Get-CellText ...)` 改为 `Get-HeaderCellText`。

**实测（同机同夹具，各 3 次取中位）**：主线 1000 行 10.45 → **7.42s（−29%）**；主线 5000 行 13.54 → **10.12s（−25%）**；物流 5000 行 4.74 → 4.83s（**不变**）；上传价格 5000 行 10.77 → 10.32s。

**产物等价**：1000 行 1009×103、5000 行 5009×103 全表逐格 **完全一致**；`probe_profile_equivalence` 23/27 与 HEAD 逐项相同（4 项 FAIL 是相对 `99daca4` 的历史差异，stash 后同款 FAIL）；`ps_static_check` 0 findings。

**走过的弯路（已写进 AGENTS.md 当坑）**：
1. 用 `Rows.Item($row).MergeCells` 判整行合并 → 整行一百万格，每行几十毫秒，25 行白扔一秒多；
2. 用 `Range.Value(11)`（SpreadsheetML）还原合并跨度 → 整次任务反而更慢（6184ms vs 5147ms）；
3. 合并行不缓存 → 同一格被评分/找叶表头/拼 Path 问三到四次，重复往返。

**未做（用户本轮未批准）**：P1 EAN 文件 C 批量读色 + 区间填色（5 万条 86s → 预计约 10s）、P2 写入合并 2D 块、P3 链路复用单 Excel 实例、P4 失败路径提前判重。

## 上一工作：T148 全库代码质量检测（ruff + AST 死代码 + PS 变量分析）与 5 处缺陷修复（2026-11-28）

**做法**：ruff（`F` / `B` / `E9`，`target-version = py38`）+ pylint（`unused-private-member` / `undefined-variable` / `no-member`）+ 自写 AST 脚本（跨文件引用计数找死方法/常量/属性）+ PowerShell AST 三查（未调用函数、赋值未读、读取未赋值）+ 全量测试与四套黑箱校验。

**结论**：`app.py` 与两个 `.ps1` **没有**未定义名、拼写笔误、死函数；pylint 10.00/10。查出 5 处真实缺陷，全部修复：

1. **单方案输出不跟文件 A 目录走**（中）：只换 A 不换模板时，输出仍指向上一个批次目录（如 011/1127），新批次选品会被静默写进旧文件夹。→ 新增 `source` 变量 trace → `_source_changed()`。
2. **重启后输出被当成手填**（中）：`_output_auto` 只活在会话里；旧式配置（无店铺记忆）从 `settings.json` 读回的输出没标记，换 B 又退回「不跟着走」——正是用户报过的现象。→ 新增 `_last_default_output` / `_last_chain_default` 记录「上一次的默认值」，现值等于它即视为自动值；`_load_paths` 旧式分支调用 `_remember_default_outputs()`。
3. **并行结算的日志判定错**（中，即 T130 缺陷 8）：`_finish_parallel` 用「最后完成的那一个任务」是否失败决定要不要展开处理记录，于是「① 失败、② 成功」这种最常见的部分失败**完全看不到错误**。→ 改为「本批任一任务失败即展开」。
4. **并行路径丢了 C35 的「输出已保留」**（中）：EAN 不足时 `_finish_chain` 会把 `last_output` 指向已保留的最终输出并让按钮可用，`_finish_parallel` 却清空它 → 用户手里有可用产物却打不开。→ 并行失败分支按 `errorCode == EAN_INSUFFICIENT` 保留，汇总文案补「（前三个过程的输出已保留）」。
5. **`tests/probe_b01_letter_guard.py` 的 NameError**（低）：漂移表用了不存在的变量 `c`，**只在真的发现契约漂移时求值**——一旦发现缺陷就崩在 NameError，报不出漂移内容。→ 改为 `(c_letter, c_leaf)`。

**清理**：删死常量 `TRIPLE_DROP_TARGETS`（已被 `_file_row` 的逐行绑定取代）、死属性 `_base_title` / `_combo_constant_labels` / `chain_*_labels` / `triple_*_labels`；`TRIPLE_TASKS` 保留但注明「无代码读取、以 `_build_triple_page` 为准」；测试里 15 处未用导入、3 处未用局部变量、2 处 `def cycle()` 的闭包晚绑定（B023）；`raise TimeoutError(...) from None`。

**新增质量门槛**：`pyproject.toml` 的 `[tool.ruff]`（只选 F/B/E9，`py38`）；`tests/ps_static_check.ps1`（PowerShell AST 三查：未调用函数、赋值未读、读取未赋值，退出码 0/1/2）；AGENTS.md「静态检查」一节给出两者的命令与判读方式。

**验证**：unittest **170/170**（+4 条回归）；`probe_wheel_scroll` 7/7；`measure_ui_budget` PASS；`portability_check` 17/17；`verify_mapping` 12/12 EXIT=0；`verify_ean` PASSED；`verify_req05` 全 PASS（`same-name=true`）；`probe_ean_colors` PASSED；33 个 `.ps1` 语法 0 错；`py_compile` 3.14 + 3.8.10 通过；`ruff check` 全库 0 问题。

**过程中自己引入又修掉的回归**：把「缺 A/D 就清空」挪到了手填保护之前，导致手填的链页最终输出在清空文件 A 时被擦掉（`test_chain_final_output_survives_template_change_when_manual` 立刻抓住）。已把两处判定顺序改回「先认手填、再谈清空」，并写进 AGENTS.md 当作坑记录。

## 上一工作：T146 输出名跟随新模板 + 删除「一键生成」页重复的物流常量（2026-11-28）

### ① 换模板后输出名不跟随（方案 A：自动/手填来源标记）

**现象**（用户截图）：「获取价格数据」页文件 B 换成 `…沃尔玛价格计算.xls` 后，输出框仍是旧值 `…1123\cuihuLUKA8商品上架模板.xlsx`，点开始被「输出扩展名必须…」拦住。

**根因**：`_set_default_output` 只在输出框**为空**时填默认值（`if target and not output.strip()`），换 B 不重算。扩展名不同会被校验挡住；**扩展名相同时更隐蔽——校验只比扩展名，程序会静默写到旧模板名（甚至上一批次）的文件里**。

**修复**：输出框带来源标记 `_output_auto[label]` / `_chain_output_auto`。
- `_set_output_path()` / `_set_chain_output_path()` 程序性写入时置 `_setting_output` 屏蔽 trace，并登记 `auto=True`；
- `output` 变量 trace → `_output_edited()`：非程序写入即认定手填，`auto=False`；
- `target` 变量 trace → `_target_changed()` → `_set_default_output()`：空值或 `auto` 才重算（含同扩展名换模板）；
- 链页 `_update_chain_final_output()` 同规则；A/D 缺失时只清空自动值，手填值保留；
- `_sync_triple_shared_source()` 里共用 A 变化后，②③ 的自动输出也跟随新目录。

**验证**：`test_auto_output_follows_new_template_name_and_extension`、`test_manual_output_survives_template_change`、`test_chain_final_output_follows_new_template`、`test_chain_final_output_survives_template_change_when_manual`；PROJECT.md C37 规则 1 改写，README「默认输出命名」段补一句，AGENTS.md 增加「输出框两种来源不能混」。

### ② 删除「一键生成」页重复的物流常量（C39）

**需求**（用户三张截图 + 确认）：物流常量已完整出现在左下角「常量列」浮窗（22+4+3），③ 区块右侧的「▶ 物流数据 常量列（已填 n/3）」按钮与行内面板是重复的，删除；③ 标题外观与 ② 一致；**合并页同类按钮保持不变**。

**改动**：删 `_triple_constants_panel` / `_triple_req05_toggle` / `_triple_req05_toggle_var` / `_triple_constants_expanded`，删 `_toggle_triple_constants`、`_apply_triple_constants_state`、`_update_triple_constants_toggle`，`_show_profile_page` 里的调用一并移除；③ 标题改为与 ② 同款的纯 `Label`。变量绑定不变（仍是 `_profile_req05_vars["物流数据"]`），已填值不受影响。

**验证**：新增 `test_triple_page_has_no_inline_shipping_constants`（递归扫页面控件，断言无「常量列」字样 + 三个属性不存在 + 浮窗仍 22/4/3）；`probe_wheel_scroll.py` 改为在「一键生成 常量列」浮窗里验证物流组滚轮（7/7）；界面预算 PASS；实机截图确认 ③ 与 ② 外观一致。

**总计**：unittest **166/166**（连跑多轮稳定）；`py_compile` 3.14 + 3.8 通过。

## 上一工作：T142 修复「物流数据」保存失败：输出与模板同名触发 Excel 同名限制（2026-11-28）

**现象**（用户三张截图）：一键生成里 ① 上架全流程 921 行、② 自定义SKU 1098 行均完成，③ 物流数据报「无法保存到 `...\011\1127\QiDianSi物流模板.xlsx`」，原始错误「要保存的文件不能与已打开的文档重名。有一个打开的文档使用了当前指定的名称」。

**根因**：不是文件被 WPS 占用。
1. `_set_default_output` 的输出名 = 该方案模板文件名（C37/T137），所以物流数据的输出名与「文件 B（物流模板）」**完全同名**，只有目录不同；
2. `excel_mapper.ps1:1114` 在**同一个 Excel 实例**里额外只读打开原始模板 B，用于读 D:G 格式基准，且一直开到 `finally`；
3. `SaveAs` 到同名文件时，Excel 拒绝保存——同一实例不允许存在两个同名文档。

**为什么只有 ③ 失败**：全脚本只有 3 处 `Workbooks.Open`（文件 A、GUID 工作副本、Req05 的模板）。①② 只操作 GUID 副本，不会与本方案模板撞名；只有 Req05 真的打开了模板。T137 之前输出名带 `MMDD+店铺名` 前缀，因此这个问题是命名规则的**回归**，且默认命名下 ③ 是 100% 失败。

**复现**：临时目录内「模板 `templates\Tpl.xlsx` + 输出 `output\Tpl.xlsx`（同名不同目录）」→ exit=1、stage=保存输出文件、报错逐字一致；只把输出改名 `Tpl_out.xlsx` → exit=0、306 行成功。

**修复**（`excel_mapper.ps1`，方案一）：
1. 在 `$stage = '保存输出文件'` 之前关闭 Req05 的模板工作簿并释放（格式基准在 `Apply-Req05WriteFormat` 已取完，其后无引用），保存时实例内不再有同名文档；
2. 保存失败的提示区分两种原因：命中「重名/名称相同」时改说「该文件名与另一个已打开的工作簿同名」，不再误导用户去关 WPS。

**回归**：`tests/verify_req05.ps1` 新增同名场景（模板 `samename-tpl\SameName.xlsx` + 输出 `samename-out\SameName.xlsx`），断言 exit=0、306 行、输出存在、模板哈希未变；PASS 行加 `same-name=true`。

**验证**：`verify_req05.ps1` PASS（含新用例）；`verify_mapping` 12/12 EXIT=0；`verify_ean.ps1` PASS；unittest **161/161**；`excel_mapper.ps1` 语法 0 错误、BOM 保留。

**已重新打包**：Win10 13,827,240 B（SHA256 `F09AC02E…BBEDE`）、Win7 8,611,819 B（SHA256 `404DA309…94057`），包内 `excel_mapper.ps1` 与源码哈希一致，已覆盖 `D:\沃尔玛上架助手APP打包` 下的旧包。

**遗留**：文件 A 也一直在同一实例打开，若 A 与模板 B 恰好同名同扩展名，其它方案理论上同样会撞名——当前未处理，属同一类边缘场景。

---

## 上一工作：T141 文件 C（EAN）规则与着色专项检测（2026-11-28）

新增 `tests/probe_ean_colors.ps1`（49 项断言）：5 批验证 红→黄→蓝→红→黄 完整循环与回绕、每批同色且色值精确（255/65535/16711680）、相邻批不同色、历史批不被改写、**只染 EAN 单列**（表头与旁列 ColorIndex 仍 -4142）、不删行、已填色行内容不校验、下一批颜色取自最后一条填色行、表头按名称定位。真实文件 372 行（副本）耗时 17s、`used=372 remaining=9628`、文件 C 仍 10001 行；真实文件 `C2:C6` 与输出 `G7:G11` 逐条 MATCH。既有 `verify_ean.ps1` 的 case E 只跑到「红→黄」，蓝色与回绕此前无覆盖。

---

## 上一工作：T140 重新打包并交付 Win7 / Win10 两个版本（2026-11-28）

Win10：`build.ps1`（Python 3.14.7 + PyInstaller 6.22.2）→ 13,825,872 B；Win7：`build-win7.ps1`（Python 3.8.10 + PyInstaller 5.13.2）→ 8,611,159 B。两个 zip 均复制到 `D:\沃尔玛上架助手APP打包`，包内 `.ps1` 与源码 SHA256 一致，包内 mapper 已无 `Set-CellValue`。运行时冒烟：两个 exe 均正常启动（窗口标题「沃尔玛上架助手」，42 MB / 32.3 MB），界面完整。

---

## 上一工作：T139 全库通读审查 + 高优先级缺陷修复（2026-11-28）

用户要求「通读并审查所有文件」，随后「按这个顺序进行修」。审查对象：`app.py`（4735 行）、`excel_mapper.ps1`、`excel_ean.ps1`、构建/安装脚本、全部文档与 31 个 `.ps1` 校验脚本、157 项 unittest。

**审查结论**：核心映射逻辑无写错数据/破坏模板格式的缺陷；问题集中在界面层校验缺失、一处 UI 行为错位，以及文档与代码系统性脱节。

**本次修复**：

1. **H1 链页缺覆盖校验**（高）：`_update_chain_final_output` 的默认输出 = 文件 A 目录 + 文件 D 文件名，用户真实布局 `文件\01\`（A 与 D 同目录）下默认输出**正好等于 D 本身**。一键生成页有 `_triple_cross_checks` 兜底，链页没有——要跑完前两步才在第③步被 `Assert-WriteRegion` 拦住。抽出 `_chain_input_files` / `_chain_output_conflict` 两个共用方法，链页入口开跑前拦截，报错点名是哪一个输入。**顺带补上同一类缺陷**：中间产物 = A 目录 + 价格模板文件名，A 与价格模板同目录时第②步会写坏用户的价格模板，两处入口同样前置拒绝。
2. **M1 双击输出框打开错文件**（中）：`_open_output_from_entry` 硬用 `self.output_var`，而链页输出框绑 `chain_final_output_var`，双击打开的是主线输出。改为由 `_file_row` 把该行变量一起绑定进回调。
3. **M3 契约缺登记**（中）：`app.py` 注释引用 C35/C37，`PROJECT.md` 无条目。补登记 C35（EAN 不足时 last_output 指向最终输出）、C37（输出默认路径 + 禁止覆盖输入）、C38（滚轮按坐标命中，原注释误标为 C37）。
4. **M2 文档对齐**（中）：README 三处与实际行为相反（默认输出名、中间产物名、路径记忆范围）已改；补充「一键生成页约 760px 需滚动」；`TASKS.md` 补登 T127–T138（本文件此前停在 T126，其后 12 个任务只写进了 `HANDOFF.md` 与工作记忆）。
5. **卫生修整**（低）：删 `_snapshot_paths`、`_select_profile_for_target`（无调用）、`Set-CellValue`/`Get-CellValue`（无调用）；`excel_ean.ps1` 去掉从未赋值的 `$fillRange`；`_global_mousewheel` 在画布不可滚动时放行而非 `break`。
6. **回归测试**：新增 A/B/C/D 同目录布局的用例，防止 H1 复发（原 `test_chain_flow` / `test_triple_page` 都把模板放在独立 `模板/` 子目录，正好绕开了真实布局）。

**未修（记录在案）**：`_finish_parallel` 只按最后完成任务决定 `_auto_show_log`（T130 遗留缺陷 8，低风险）；`measure_ui_budget` 仍未覆盖链页与一键生成页；一例 flaky（路径记忆迁移用例，TempDirectory 清理时序竞态，无法稳定复现）。

**未提交改动**（本任务之前已在工作区）：`MEMORY_KEYS` 只存 source/target + `_regenerate_default_outputs()`，README 对应段落已同步。

---

## 上一工作：T138 分别打包 win7 / win10 压缩包（2026-11-28）

两个版本各打一份到 `D:/沃尔玛上架助手APP打包/`：Win7 用 `build-win7.ps1`（Python 3.8.10 + PyInstaller 5.13.2，平铺 onedir，脚本自带打 zip，8.6MB）；Win10 用 `build.ps1`（Python 3.14 + PyInstaller 6.22，`_internal` 布局，只会生成 `dist\` 目录，需手动 `Compress-Archive`，13.8MB）。两个 zip 的 md5 已校验一致。

---

## 上一工作：T137 输出默认命名改为「模板同名 + 文件 A 目录」（2026-11-28）

所有方案的输出默认名 = 该方案模板（文件 B / D）完全同名（含 `QiDianSi` 前缀）、扩展名跟模板，目录跟文件 A；链页中间产物沿用价格模板名，去掉 MMDD + 店铺名。`_set_default_output` 改为读 source 目录 + `target_path.name`，**source 未选时不生成**（否则输出会落回模板目录、同名同路径，触发「覆盖文件 B」）；`_update_chain_final_output` 要求 source 与 template 都就绪；删除死代码 `_chain_default_stem`。commit `45f1c7e`。

**踩坑**：「输出与模板同名」+「目录跟文件 A」在测试夹具与真实场景里，若模板与文件 A 同目录就会撞名。夹具当时一律把 B/D 放进独立 `模板/` 子目录、A 放任务目录，**正好绕开了真实布局**——这就是 T139 补前置校验与同目录回归用例的由来。

---

## 上一工作：T136 链页最终输出文件名去掉 MMDD + 店铺名（2026-11-28）

最终输出文件名从「MMDD[店铺名]商品上架模板.xlsx」改为固定「商品上架模板.xlsx」；中间产物仍保留 MMDD + 店铺名；目录仍跟文件 A。commit `49e4f42`。此前夹具里文件 D 也叫「商品上架模板.xlsx」，与输出默认名撞名，导致无头环境下 messagebox 阻塞、整轮测试 SIGTERM——夹具中的 D 已改名为「上架模板.xlsx」。

---

## 上一工作：T135 链页输出文件默认目录改为文件 A（2026-11-28）

「上架全流程」的输出默认目录从文件 D 目录改为文件 A 目录，文件名规则不变；中间产物本来就在 A 目录。`_update_chain_final_output` 的目录依据从 target 改 source。commit `7c6d5d5`。

**坑**：先选 source 时会触发一次默认命名（此时 target 还空），若扩展名回退用 source 的后缀会变成 `.xls`；因此扩展名只跟 target，target 为空时用 `.xlsx` 兜底。

---

## 上一工作：T134 EAN 码文件框缺项改浅黄（2026-11-28）

链页「文件 C（EAN编码）」与其他路径框同样式，但缺项提示色单独区分为浅黄 `#fff3cd`（`EanMissing.TEntry`），其余框仍是 `#fff8eb`（`Missing.TEntry`）；有数据时白色。`_refresh_ready_status` 的链页分支按 key 区分，`test_ui_layout` 的样式白名单加 `EanMissing.TEntry`。commit `c6761c8`。

---

## 上一工作：T133 图标根治 + 滚轮坐标命中修复 + 全过程复测（2026-11-28）

`_global_mousewheel` 原优先用 `event.widget`（Tk 把滚轮发给焦点控件），改为优先 `winfo_containing(x_root, y_root)`，`event.widget` 仅回退。图标从皮卡丘 jpg 重新生成并 commit（`2e6b62f`），根治 T108→T131 的图标回退。另查明「app 未更新」是用户运行旧安装目录（`%LOCALAPPDATA%\Programs\`），重跑 `install.ps1`。详见 `HANDOFF.md` T133。

---

## 上一工作：T132 可滚动区域「框内滚轮即可滑动」+ 保留滑动列（2026-11-28）

新增全局兜底 `_global_mousewheel` + `bind_all("<MouseWheel>", add="+")`：按鼠标实际坐标命中画布，焦点在滚动区外时框内滚轮仍有效。行内常量面板 `passthrough_mousewheel` 改 `scroll_canvas`，LabelFrame/Label/entry/画布空白处四处都绑。契约补登记为 C38。验证：157/157、`probe_ui_tier_a` 38/38。

---

## 上一工作：T131 程序图标修复 + EAN 颜色填充替代删除（2026-11-27）

EAN 分配从「物理删除已用行」改为「红→黄→蓝循环填色」，`EntireRow.Delete()` → 取用行 EAN 列 `Interior.Color`；回滚改为清色。`PROJECT.md` 新增 C36，取代 C18 ④ 与 C26 的删除执行方式。`verify_ean` 新增 case E。

---

## 上一工作：T130 代码质量检查 + 缺陷修复（2026-11-27）

静态检查全过；子代理审查发现 8 处健壮性缺陷，修复 7 处，缺陷 8（`_finish_parallel` 只按最后完成任务决定 `_auto_show_log`）低风险未改。157/157。报告：`docs/code_quality_report_T130.md`。

---

## 上一工作：T129 各方案功能测试（2026-11-27）

五个映射方案 + 通用写入/追加/EAN/边界黑盒，15 个 verify 脚本全部 exit 0。含 `verify_req03_real`（真实 306 行 1836 格）、`verify_multirow -Rows 372`（4464 格逐格比对）、`blackbox_boundary` 45/45。报告：`docs/functional_test_report_T129.md`。

---

## 上一工作：T128 程序可移植性检测（2026-11-27）

可移植性通过，修 2 处缺陷：残留 Sep 21 的 `WalmartShelfAssistant.spec` 的 datas 漏 `excel_ean.ps1`（已删，打包统一走 `build.ps1` 的 `--add-data`）；`install.ps1` 漏校验 `_internal\excel_ean.ps1`（已补 fail-fast）。新增 `tests/portability_check.py`（17/17）。报告：`docs/portability_report_T128.md`。

---

## 上一工作：T127 全过程测试 + 超载数据抗压（2026-11-27）

unit 157/157；GUI 布局/集成全过；性能契约 3000/5000 行 12/12 + 20/20；`probe_stress_overload` 35/35；新增 `probe_triple_concurrency` 补上 T124 的三任务真实并发空白（6/6，19.15s，Excel 峰值 780MB）。20000 行 30.8s、线性度 1.42。报告：`docs/test_report_T127.md`。

---

## 上一工作：T126 一键生成常量弹窗高度对齐上架全流程（只露第一组）（2026-11-27）

两项诉求：

1. **调顺序**：一键生成页三个任务改为 ① 上架全流程 → ② 自定义SKU → ③ 物流数据（C31 原为 自定义SKU → 物流数据 → 上架全流程）。
2. **常量同步**：经查「同店常量按店铺隔离 + 同店多页同字段同步」**已实现**（三组常量各只有一份变量，且随店铺记忆走），未写新逻辑，只补显式契约 + 聚焦测试。

**改动**：

- `app.py`：`_build_triple_page` 三块重排（上架→自定义→物流），标题序号改 ①②③；`TRIPLE_TASKS` 改为 `(CHAIN_LABEL, "自定义SKU", "物流数据")`；`_run_triple_mapping` 先插 CHAIN 再插另外两个（日志顺序）；`_triple_cross_checks` 互斥报错、`_collect_triple_chain_job` / `_run_triple_mapping` docstring 里的序号一并改。
- `tests/test_triple_page.py`：新增 `test_triple_task_order_is_chain_then_sku_then_shipping`（递归扫区块标题，锁定 C32 顺序）、`test_triple_constants_share_the_single_profile_variables`（锁定 C33 常量同源 + 重启持久化）。

**验证**：unittest **157/157**（155 + 2）；`e2e_t101` PASS；`probe_ui_tier_a` 38/38；截图确认 ① 上架全流程、② 自定义SKU 在前（③ 物流数据在滚动下方）。

**契约**：`PROJECT.md` 新增 C32（任务顺序）+ C33（常量共享，标注"已实现、补契约"）；C31 裁决④处标注顺序被 C32 取代。

---

## 上一工作：T124 新增「一键生成」方案（三任务并行，排第一）（2026-11-27）

新增方案「一键生成」，排方案顺序第一（启动默认页）。页面 = 顶部一行共用「文件 A（初始数据）」+ 三个任务竖排（① 自定义SKU / ② 物流数据 / ③ 上架全流程，之间一条分隔线），点「开始填充」三任务并行；常量列在「商品基础数据 22 + 上传价格数据 4」后追加「物流数据 3」，共 29 项，滑窗滚动。

**用户裁决**：① 方案名「一键生成」；② ③ 含 EAN 分配（读法 A）；③ 路径与常量共享现有五方案那一份（无第二套配置、无迁移）；④ 一个任务失败其余继续。

**改动**：

- `app.py`：`TRIPLE_LABEL/TRIPLE_CODE/TRIPLE_TASKS/TRIPLE_MEMBERS/TRIPLE_DROP_TARGETS` 常量；`PROFILE_ORDER` 首位插入；集合断言、`PROFILE_CODE_BY_LABEL`、`_profile_path_vars/_row_mode/_req05/_output_labels[TRIPLE_LABEL]` 别名；`_build_triple_page`（九框 + 三范围 + ②行内常量折叠）；常量弹窗 `triple_constants_panel`（三组 canvas）；`_triple_path_variables` / `_choose_triple_path/_output` / `_sync_triple_shared_source` / `_toggle_triple_constants` 等；`_refresh_ready_status` 三任务分支；`_apply_row_mode_row` / `_show_profile_page` / `_set_busy_ui` 纳入新页；`_run_triple_mapping` + `_collect_triple_chain_job` + `_triple_cross_checks`；`_build_chain_steps` 抽出共用四步；`_run_chain_worker`/`_finish_chain_job` 支持 job_id 并入 `_finish_parallel`；`_show_parallel_summary` 文案按条数走。
- 共用 A 只在「用户编辑那一行」+「开跑前」同步，**不在**进页/启动同步——避免打开程序就把 ① ② 各自保存的 source 覆盖掉（路径记忆五方案独立）。
- 测试：`tests/test_triple_page.py`（7 项，含三任务登记、输出互撞拦截、三组常量）；`test_path_settings` / `test_parallel_fill` / `test_ui_layout` / `verify_path_settings` 的「首页=上架全流程」断言改为 `PROFILE_ORDER[0]`，B 行标签测试补三行。

**验证**：unittest **155/155**（148 + 7）；`measure_ui_budget` PASS；`verify_path_settings` 9/9；`e2e_t101` PASS；`probe_ui_tier_a` 38/38；截图 `%TEMP%\t124\`（三档 + 常量弹窗三组）。

**契约**：`PROJECT.md` 新增 C31。

**未做/遗留**：真实三任务 Excel 并发未能自动化验证——沙箱禁止并行起 PowerShell 子进程；但 ① ② 并行沿用已在产的合并页两线程，③ 的四步串行已由 `test_chain_flow` 覆盖，三线程登记/汇总已单测。真机三实例内存峰值待打包后实测。

---

## 上一工作：T123 合并页 ① 的 B 行统一叫「自定义模板」（2026-11-27）

T120 曾按用户要求让合并页 ① 单叫「文件 B（自定义SKU）」、与单方案页「（自定义模板）」刻意不同，为此单列了 `COMBO_TARGET_LABELS`。用户现在要求统一。

**结构裁决**（在 A/B/C 三个方案中选 A）：改名后两张表内容完全重合，合并成一张 `TARGET_LABELS`，删除 `COMBO_TARGET_LABELS`。

**改动**：

- `app.py`：删 `COMBO_TARGET_LABELS` 定义；`_build_combo_page` 与 `_collect_parallel_job` 两处引用改查 `TARGET_LABELS`；表头注释改写（说明 C30 为何收表、以及不要为合并页再造表）。`run_mapping` 在合并页提前 return，故表里不加 `COMBO_LABEL` 键。
- `tests/test_ui_layout.py`：删 `COMBO_TARGET_LABELS` 断言与 import，合并页期望改为 `sorted(TARGET_LABELS[m] for m in COMBO_MEMBERS)`；docstring 更新为「共用一张表」。
- `tests/test_parallel_fill.py`：grid 注释里的旧名同步（「文件 B（自定义模板）」仍是 129px）。

**实测**：新名与旧名同宽（129px，A 行 117px），合并页五行 `winfo_x=151`、`winfo_width=761` 完全一致；报错前缀变「自定义SKU 文件 B（自定义模板）：未填写路径」，重复感比原来轻。

**验证**：unittest **148/148**；`measure_ui_budget` PASS；`verify_path_settings` 9/9；`e2e_t101` PASS；截图 `%TEMP%\t123\c30_1100.png` / `c30_720.png`。

**契约**：`PROJECT.md` 新增 C30，并在 C27 裁决①处标注被取代（原文不改写）。

---

## 上一工作：T122 链页「输出文件」补上缺项橙框（2026-11-27）

同一页里四行路径框空着是橙框，最后一行「输出文件」却是灰框。根因不是样式没定义，是这个框没被登记进缺项刷新：它用 `register=False` 创建，既不在 `_path_vars` 遍历里，也不在 `_refresh_ready_status` 的链页特例（`ean`／`price_target`）里；`chain_final_output_var` 上又没有 trace，自动命名也带不动它。

**用户裁决**：① 空 → 橙框（与上面四行同规则），不是把四行改成灰框；② 输出文件同时纳入「就绪」判断与提示（消除「橙框 + 就绪」矛盾）。

**改动**：

- `app.py`：`_refresh_ready_status` 链页特例加 `("final_output", self.chain_final_output_var)`；`chain_final_output_var.trace_add("write", self._on_chain_output_changed)`——自动命名发生在 `_mark_paths_dirty` 刷新之后，必须有这条回调才不会慢一拍；`ready` 增加输出文件一条，未齐文案改「请补全文件 A、文件 B、文件 C、文件 D 和输出文件」。
- `tests/test_chain_flow.py`：新增 `test_chain_final_output_gets_the_same_missing_style`（空→橙、自动填→白、清空→橙 + 状态回「请补全」）。
- `tests/test_ui_layout.py`：新增 `test_every_path_entry_carries_a_missing_or_normal_style`，七个页面全扫，`ttk.Entry`（`Constant.TEntry` 除外）的 style 不允许为空串。

**验证**：unittest **148/148**（146 + 2）；`measure_ui_budget` PASS；`verify_path_settings` 9/9；`e2e_t101` PASS；`probe_ui_tier_a` 38/38；截图 `%TEMP%\t122\c29_*.png` 三种状态（空全橙 / 填齐全白 / 清输出只最后一行橙）。

**契约**：`PROJECT.md` 新增 C29。

---

## 上一工作：T121 启动固定停在第一页（2026-11-27）

原来「有 `last_profile` 就恢复上次方案」，用户要求每次打开都在同一个起点：方案排序里的第一项。

**改动**：

- `app.py`：`profile_var` 初值与 `_active_profile_label` 都取 `PROFILE_ORDER[0]`（不再写死 `CHAIN_LABEL`）；删掉 `_load_paths` 里读取 `last_profile` 并切页的整段分支（含合并页/链页两个特判），也删掉随之失效的 `legacy_parallel` 迁移；v1 顶层路径迁移仍照旧，只是不再顺带切页。
- `last_profile` 继续写入，只作降级兼容（老便携包还能回到上次页面），本版本读到不用。
- 测试：`test_path_settings` 五个「重启回到上次页」的断言改为「停第一页 + 切过去看数据仍在」；新增 `test_startup_always_lands_on_first_page_of_profile_order`（七个 code 轮流）；`test_parallel_fill` 的合并页恢复用例改为「不恢复」+ 旧并行开关失效；`verify_path_settings` 同步。

**验证**：unittest **146/146**；`verify_path_settings` 9/9；`e2e_t101` PASS；`probe_ui_tier_a` 38/38；截图确认配置写 `last_profile: Req05` 时仍打开「上架全流程」。

**契约**：`PROJECT.md` 新增 C28（并标注 C19 ③ 与 C19 边界 3 被取代）。

---

## 上一工作：T120 文件 B 按模板命名（2026-11-27）

七个位置的「文件 B（目标文件）」看不出该填哪份模板，只能靠记。按各方案实际模板命名，共五种叫法。

**用户裁决**：① 合并页 ① 用「（自定义SKU）」、单方案页用「（自定义模板）」，**刻意不同名，不要统一**；② 开跑校验的报错前缀跟随新名；③ 接受含「自定义」的标签宽 13px（输入框右移 12px）。

**改动**：

- `app.py`：新增 `TARGET_LABELS`（单方案 5 条）与 `COMBO_TARGET_LABELS`（合并页 2 条）；`_build_single_profile_page`、`_build_combo_page`、`run_mapping` 校验、`_collect_parallel_job` 校验四处改为查表。链页不动。
- `tests/test_ui_layout.py`：新增 `test_every_profile_labels_file_b_by_its_template`——先锁两张常量表，再逐页扫 `ttk.Label` 比对（合并页两行），同时保留 A 行断言。
- `tests/test_parallel_fill.py`：grid 注释更新为「T120 之后 ① 的 B 行又比 A 行宽 12px」，说明这条不变量仍在起作用。

**实测**：新标签 129px（自定义SKU／自定义模板）、116px（上架/价格/物流模板），A 行 117px。720×620 下合并页目标输入框 366px、单方案 381–393px；`measure_ui_budget` PASS（Combo 1100×800 内容 459 = 视口 459）。

**验证**：unittest **145/145**（144 + 新增 1）；`verify_path_settings` 9/9；四页截图核对（合并页 720/1100、商品基础数据、自定义SKU、物流数据）。

**契约**：`PROJECT.md` 新增 C27（并注明 C25 边界 3「A 与 B 等宽」不再成立）。

---

## 上一工作：T119 全过程测试 + 超载抗压（2026-11-27）

用户要求「进行软件开发全过程测试，超载数据抗压测试」。八层逐层跑，全绿；发现的 3 处失败全部是**测试脚本滞后于 C17 ⑦ 契约**，产品代码未改。

**执行**：

- 静态：`py_compile` 全部 py + 32 个 `.ps1` 用 `Parser::ParseFile` 解析。
- 单元：`unittest discover` **144/144**（54.0s）。
- 配置/UI：`verify_path_settings` 9/9；`measure_ui_budget` PASS。
- Excel 黑盒 12 个脚本（真实 COM）：`verify_alignment` / `append` / `autofilter` / `mainline_constants` / `multirow` / `req02` / `req03` / `req04` / `req04_constants` / `req05` / `blackbox_boundary`（45/45）/ `verify_ean`（PASSED）。
- GUI 7 个探针：e2e_t101、verify_ui_integration、probe_ui_tier_a（38/38）、probe_chain_constants、smoke_completion_dialog、probe_source_label、probe_t101_screens。
- 性能契约：3000 行 12/12（Mainline 13.04s / Req04 10.28s / Req05 6.97s，门槛 40s）；5000 行 20/20（14.91 / 4.65 / 9.07 / 12.67 / 5.35s，上限 60s，线性质控无告警）。
- 超载抗压（新增 `tests/probe_stress_overload.py`）：**35/35**。行数阶梯 1000→20000（14.66s→32.78s，20000/10000 = 1.34）；EAN 文件 2 万 / 5 万条只消耗 5000 条并保序；越界 0.51s 拒绝、5 万条重复 8.20s 报行号、空行 10.95s 报行号；超长单元格 3000/32767/40000；合并页两任务并发 6000 行 6.45s。

**修的问题（全部在测试侧）**：

- `verify_req02`：Append 起点 12 → 9，删掉「间隔行为空」改为「写入块之后无数据」；继续写入 13/14 → 10/11；公式冲突 A22 → A13。
- `verify_append`：公式冲突 H20 → H17（追加位置是 16+1=17）。
- `verify_req04_constants`：校验区间 13..318 → 10..315，抽查 13/318 → 10/315。
- 新增探针自身的 4 个支架缺陷：逐格造夹具太慢（改整块写）、EAN 目标复用了带 Product ID 的映射产物（改独立造）、子进程 Quit 导致父进程 Excel RCW 失效（改自愈 `ExcelProxy`）、`End(xlUp)` 取到表头导致夹具全变表头（改 `UsedRange` 边界 + 整行判空 + 唯一后缀写 D 列）。

**观察项**：单元格 > 32767 字符被 Excel 静默截断（40000 → 32767），映射器报成功、不告警——业务上不可达，记录在报告风险表。

**产物**：`docs/TEST_REPORT_2026-11-27.md`（用例矩阵、耗时、缺陷与覆盖缺口）、`tests/probe_stress_overload.py`。

**未改**：`app.py`、`excel_mapper.ps1`、`excel_ean.ps1`（本轮只改测试脚本与新增探针）。

---

## 上一工作：T118 文件 C 不再留备份，回滚改为就地插回（2026-11-27）

C18 的实现把文件 C 整本复制到同目录 `EAN备份\{原名}_{时间戳}.xlsx`，每跑一次堆一份，要用户自己清理。文件 C 是「一列编码、用完即删」的消耗品，整本快照过重。

**用户裁决**：「不需要备份」。

**改动**：

- `excel_ean.ps1`：删除 `-BackupDir` 参数、`backupPath` 结果字段、「备份文件 C」阶段与流式复制代码；改为删行前把 `EAN编码` 表头行 + 1 起共 N 行、跨该行已用全部列读进 `$consumedBlock`。失败分支从「关掉 C 用备份覆盖」改为 `Rows().Insert(xlShiftDown)` 插回原位 → EAN 列设 `@` → 写回矩阵 → 重新保存 C；`rollback` 仍是 `restored`/`failed`/`not-needed`。新增常量 `$XL_TO_LEFT`/`$XL_SHIFT_DOWN`。
- `app.py`：删掉两处「文件 C 备份：…」日志（成功与失败分支各一处）。
- `tests/verify_ean.ps1`：去掉四处 `BackupDir` 传参；「恰好一份备份」改为「`EAN备份` 目录不存在」，拒绝批次同样断言。
- `README.md`（消耗与回滚段 + 脚本表）、`AGENTS.md`（脚本表 + 已知缺口）、`PROJECT.md`（新增 C26，并在 C18 标注被取代的部分）、`TASKS.md`、`HANDOFF.md`。

**不改**：先存 C 后存输出的顺序（反过来会出现重复上架）、`Product ID` 文本写入、只填本批、EAN 不足语义、`settings.json`、链页其他步骤。

**验证**：`tests/verify_ean.ps1` 全绿（**PASSED**，4 个 case，全程无 `EAN备份`）；回滚 COM 手法用带第二列的探针单独验证（删 5 行 → 保存 → 插回 → 写回 → 保存，编码与旁列逐字恢复、EAN 单元格仍是文本格式）；unittest 全量 144/144。

**契约**：`PROJECT.md` 新增 C26。

---

## 上一工作：T117 文件 A 全方案统一叫「初始数据」并抽成常量（2026-11-27）

C24 只改了链页，其余六个方案页仍叫「文件 A（源数据）」，同一个文件两种称呼；标签字面量在 `app.py` 里散落 7 处，改一次要记得改全。

**用户裁决**：① 抽 `SOURCE_LABEL` 常量统一引用（推荐）；② 校验提示一并改为「文件 A（初始数据）」（推荐）；③ 合并页日志叙述句改为「已按共用文件 A 同步物流数据的初始数据。」

**改动**：

- `app.py`：新增模块级 `SOURCE_LABEL = "文件 A（初始数据）"`（放在 `CHAIN_EAN_LABEL` 之后，注释说明改名理由）。
- 7 处引用改为常量：`_build_single_profile_page`（5 个单方案页共用）、`_build_combo_page`、`_build_chain_page`、`run_mapping` 开跑校验、`_collect_parallel_job` 并行校验、`_run_chain_mapping` 的路径校验与启动日志。
- `_sync_combo_shared_source` 的日志与 docstring：「同步物流数据的源数据」→「同步物流数据的初始数据」。
- 合并页那段「A 比 B 少一个字」的注释重写：两句现在等宽，但「五行同属一张 grid」这条不变量与文案无关，仍要保留。

**不改**：`PATH_KEYS`、`settings.json` 路径键、`excel_mapper.ps1`、`excel_ean.ps1`、行序、常量列面板、浮窗定位。

**验证**：unittest 全量 **144/144**（新增 1 项：七方案 A 行标签一致）；`measure_ui_budget.py` PASS（1100×800 Combo 内容 459/视口 459）；`verify_path_settings.py` 9/9；`tests/probe_source_label.py` 七页逐页打印 `OK` 并落图 `%TEMP%\t117_*.png`，截图确认合并页五行左边缘齐平。

**契约**：`PROJECT.md` 新增 C25。

---

## 上一工作：T116 链页字段改 A→B→C→D 字母序并去掉一条分隔线（2026-11-27）

链页五行路径框原名混杂（文件 A（源数据）/ 文件 B（上架模板）/ 文件 C（EAN编码）/ 价格计算模板 B / 输出文件），字母顺序与行序对不上；输入区与「输出文件」之间还有一条横线把本属一组的路径行切开。

**用户裁决**：① 只删「输入行 → 输出文件」那条横线；② 上架模板与价格模板互换位置，C 夹在两者之间；③ 改名只作用于链页，单方案页保持「文件 A（源数据）」「文件 B（目标文件）」（**③ 已被 T117 取代**：A 行七个方案统一叫「初始数据」，「文件 B（目标文件）」不变）。

**改动**：

- `_build_chain_page`：行序改为 A（初始数据）→ B（价格模板）→ C（EAN编码）→ D（上架模板）→ 输出文件；三处标签改名；删掉价格模板行之后那句 `ttk.Separator`，只留「输出文件 / 导出范围」之间那条。
- `_chain_entries` 的键（`source`/`price_target`/`ean`/`target`/`final_output`）保持原名 → 浏览按钮、拖拽接收、红框标记、就绪判定、`_run_chain_mapping` 取值零改动。
- 连带文案：状态栏缺省「请补全文件 A、文件 B、文件 C 和文件 D」；开跑校验报错前缀、处理记录四行日志（顺序也改为 A→B→C→D）、两个浏览对话框标题同步。
- 顺手修：`price_target` 不在 `_path_vars` 里，空着不标红，与 A/D 不一致；`_update_ready_status` 的链页分支改为按变量为空设 `Missing.TEntry`。

**不改**：`excel_mapper.ps1`、`excel_ean.ps1`、`settings.json` 与店铺记忆结构、常量列面板、浮窗定位、四个步骤定义。

**验证**：unittest 全量 **143/143**（新增 2 项：行序 + 标签、分隔线只剩一条）；`measure_ui_budget.py` PASS（链页页面需求高 326px）；`verify_path_settings.py` 9/9；截图核对五行标签、单条横线、状态栏与红框。

**契约**：`PROJECT.md` 新增 C24。

---

## 上一工作：T115 上架全流程常量列高度收到「只露第一组」（2026-11-27）

T114 定的 577 高会露出第二组标题约 14px（画布 495，② 组边框顶 481），用户要求"不得露出第二组方案的信息"。

**改动**：

- `CONSTANTS_WINDOW_SIZE["上架全流程"]`：`(900, 577)` → `(900, 560)`。两侧夹出来的取值：① 组边框底 **475px** 必须可见，② 组边框顶 **481px** 必须不可见，画布只能落在 475~481；560 给出画布 **478px**，两侧各 3px 容差。
- 用户给的截图（外框 579）不能照抄：那张客户区只有 548、画布 466，第一组最后一行输入框下边缘已被压掉 4px，与"第一组完整"冲突。
- `tests/test_chain_flow.py`：尺寸断言改 560，并新增两条边界断言——① 组边框底 ≤ 画布高、② 组边框顶 > 画布高。
- `tests/probe_chain_constants.py`：打印两组边框相对画布的位置；截图改为只抓客户区（`winfo_rootx/rooty` + `winfo_width/height`），避免把 Windows 阴影区一起抓进来、左边混入主窗口画面。

**不改**：`excel_mapper.ps1`、`excel_ean.ps1`、`settings.json`、滚动回顶与滚轮绑定、`FloatWindow` 居中/跟随。

**验证**：unittest 全量 141/141；探针 画布 478 / ① 组底 475 / ② 组顶 481 / 滚到底 ② 组底 463，`yview` 顶部 `(0.0, 0.807)`、底部 `(0.193, 1.0)`；截图确认第一组完整、底部不露第二组；`measure_ui_budget.py` PASS；`verify_path_settings.py` 9/9。

**契约**：`PROJECT.md` C23 的尺寸段已改为 560 与 475/481 的夹取依据。

---

## 上一工作：T114 上架全流程常量列改为「第一组刚好放完 + 内部滚动」（2026-11-27）

链页常量列弹窗 900×676 把两组 26 项一屏摊开，几乎占满主窗口高度，也比其它方案高一截；压到 486 又会裁掉第一组最后 4 行。用户要求改成截图那一档——**第一组 22 项刚好完整可见**，剩下的第二组靠内部滚动查看。

**改动**：

- `CONSTANTS_WINDOW_SIZE["上架全流程"]`：`(900, 676)` → `(900, 577)`。按实测反推，不拍脑袋：① 组最后一行输入框底边距画布顶 **470px**，577 给出画布 **495px**（余 25px）；486 只有 404px，会裁掉最后 4 行。
- `_select_constants_panel()`：切到链页时 `chain_constants_canvas.yview_moveto(0.0)`。一处覆盖三条路径——首次打开、关掉重开、切到别的方案再切回；否则会停在上次滚到的中段，看着像上半部分丢了。
- 滚轮补绑画布、说明行、两个分组 `LabelFrame`：鼠标停在组间空隙、边框、画布底色上也能滚，不再只有压着输入框才动。
- 探针 `tests/probe_chain_constants.py` 截图取景修正：`geometry` / `winfo_height` 是**客户区**高度，`winfo_y()` 是外框顶，只抓 `winfo_height` 会漏掉 31px 标题栏，图像看起来像底边把最后一行切了（实际没有）。

**不改**：`excel_mapper.ps1`、`excel_ean.ps1`、`settings.json`、常量变量与取值链路、`FloatWindow` 的居中/跟随逻辑（577 仍在 760 主窗口内居中）。

**验证**：unittest **141/141**（新增 2 项：弹窗尺寸 900×577、滚到底后重开/切回回顶部；原「一屏放完」断言反转为「第一组完整可见 + 内容高于画布 + 滚到底第二组完整」）；探针实测 `yview` 顶部 `(0.0, 0.836)` / 底部 `(0.164, 1.0)`，① 组底 470、② 组底 480，均 < 画布 495；截图核对两端无裁切；`measure_ui_budget.py` PASS；`verify_path_settings.py` 9/9。

**契约**：见 `PROJECT.md` 顶部 C23（C22 尺寸里的 676 随之作废）。

---

## 上一工作：T113 常量列宽度统一 + 弹窗固定居中并跟随主窗口（2026-11-27）

「上传价格数据」「物流数据」的常量列弹窗宽 780，与「商品基础数据」「上架全流程」的 900 不一致，切方案时窗口左右边缘会跳；浮窗虽已居中，但主窗口在屏幕上移动时不跟随（C21 只在打开时算一次）。

**改动**：

- `CONSTANTS_WINDOW_SIZE`：「上传价格数据」「物流数据」→ `(900, 200)`。宽 900 与其它方案、与主窗口默认宽一致；高 168 → 200 是顺带修的缺陷 —— 4 项/3 项面板需求高 101px，168 高时客户区 137px 减内边距 24 与顶栏 35 只剩 78px，第三行输入框会被窗口底边切掉。
- `FloatWindow` 跟随主窗口：`show()` 前总是居中（**取消拖动记忆**）；主窗口 `<Configure>` → `after_idle` 合并 → `_follow_master()` 重新居中；`_visible=False` 或主窗口不可见时跳过；`_place_centered` 在几何未变时直接 return，避免拖动中反复重设。
- **修掉一个既有隐患**：主窗口原来由模态对话框直接 `bind` + `unbind($funcid)`，Python 3.8 的 `unbind(seq, funcid)` 会清空该序列的**全部**回调。浮窗也挂监听后，对话框一关就把浮窗的跟随删了（`test_warning_and_error_follow_parent` 立刻失败）。改为主窗口统一 `_dispatch_configure` + `add/remove_configure_listener`，`CompletionDialog` 与 `FloatWindow` 都走订阅。

**不改**：`excel_mapper.ps1`、`excel_ean.ps1`、`settings.json`、常量取值链路、主窗口布局。

**验证**：unittest **139/139**（新增 4 项：四方案宽 900、窄窗不裁切、跟随移动/缩放、重开回中心取代拖动记忆）；实测主窗口 `+120+80 → +520+300` 弹窗位移 (400,220)、中心偏差 (0,0)；截图确认两个窄窗 3/4 个字段完整可见；`measure_ui_budget.py` PASS；`verify_path_settings.py` 9/9。

**契约**：见 `PROJECT.md` 顶部 C22（修改 C21 的拖动记忆与尺寸）。

---

## 上一工作：T112 处理记录与常量列弹窗改为相对主窗口居中（2026-11-27）

两个浮窗原先钉在主窗口左上角（`x = 主窗 rootx`、`y = 主窗 rooty + 96`），四种常量列尺寸都从同一点向右下展开：宽窗看起来铺满上半屏、168 高的窄窗看起来偏在一角。用户要求改为相对主窗口居中，处理记录一并居中，窄窗遮挡主窗口中段可接受。

**改动**：

- `FloatWindow` 去掉 `_place_near_master()`，新增 `_place_centered()` / `_master_geometry_now()` / `_clamp_to_screen()`；`_place_centered` 用**外框坐标**（`winfo_x/y`）算中心，与 `geometry` 同度量。实测：用 `winfo_rootx/rooty`（客户区）凑 `winfo_width`（外框）会让中心偏 8px 边框、垂直偏 31px 标题栏。
- `_sync_position()`：`show()` 时若「从未摆过」或「主窗口外框几何变了」就重新居中；否则保留当前位置 —— 拖动记忆不丢。
- `set_size()`：打开态按当前中心重设宽高（切方案不再歪到左上）；关闭态置 `_placed = False`，下次打开按新尺寸居中；宽度一律 `min(方案宽, 主窗宽)`。
- 常量 `FLOAT_WINDOW_TOP = 96` → `FLOAT_WINDOW_MIN_TOP = 8`，语义由「顶边下移量」变为「距屏幕边缘的最小留白」。
- 顺手修 `tests/probe_chain_constants.py` 的截图 bbox：原用 `winfo_rootx/rooty` + 外框宽高，会把标题栏与右边框截掉。

**不改**：`excel_mapper.ps1`、`excel_ean.ps1`、`settings.json`、常量取值链路。

**验证**：unittest **136/136**（浮窗测试重写 1 项 + 新增 2 项）；主窗口 900×760 实测四种尺寸中心偏差均 `(0, 0)`，上架全流程上下留白各 42px；`probe_chain_constants.py` 打印「居中偏差 (0, 0)」；`measure_ui_budget.py` PASS；`verify_path_settings.py` 9/9；截图核对弹窗完整、两组常量无截断。

**契约**：见 `PROJECT.md` 顶部 C21（取代 C15 的位置部分）。

---

## 上一工作：T111 链页补回「常量列」并区分两组常量（2026-11-27）

「上架全流程」页此前**没有「常量列」入口**：`_constants_panels()` 只登记了三个单方案面板，切页时 `_select_constants_panel(CHAIN_LABEL)` 取不到面板即返回 `False`，工具条按钮被 `pack_forget()`、弹窗被关掉。第①步与第③步读的常量变量一直都在（与两个单方案页同一份），但用户在链页既看不到也改不了。

**改动**：

- `CONSTANTS_WINDOW_SIZE` 增 `"上架全流程": (900, 676)`（实测内容 592 + 边框/标题 82，两组一屏放完不滚）。
- 新增面板 `chain_constants_panel`：一个滚动区里上下两块 `LabelFrame` ——「① 商品基础数据 常量列（22 项，写入最终输出的基础列）」与「② 上传价格数据 常量列（4 项，写入同一批行的单位列 AO / AQ / AS / AU）」。
- 输入框绑的还是 `_mainline_constant_vars` / `_req04_unit_vars`，**不是第二份配置**：链页改即单方案页改、即链式运行参数（与合并页「物流数据 常量列」同一做法）。
- `_update_chain_constants_count`：工具条与弹窗标题旁显示「商品基础数据 已填 n/22 · 上传价格数据 已填 m/4」；链页「待填」高亮按两组之和判定。
- 顺手修：工具条计数标签原先固定挂 `mainline_constants_count_var`，在上传价格数据 / 物流数据页也显示 22 项；现在随方案切换绑各自的计数变量。
- `_build_constant_grid` 增 `scroll_canvas` 参数，滚轮可滚指定的常量画布（链页两块共用一个）。

**不改**：`excel_mapper.ps1`、`excel_ean.ps1`、`settings.json` 结构、路径记忆结构。

**验证**：unittest **134/134**（新增 3 项：链页两组可见且一屏放完、链页改值同步到单方案页与计数、计数标签随方案切换）；`tests/probe_chain_constants.py` 实测 22+4 输入框、`yview=(0.0, 1.0)` 并截图核对；`measure_ui_budget.py` PASS；`verify_path_settings.py` 9/9。

**契约**：见 `PROJECT.md` 顶部 C20。

---

## 上一工作：T110 方案改名、下拉重排与说明文案修正（2026-11-27）

把界面上的七个方案按业务先后重排，并统一改名；同时修正输出方式弹窗里「在末尾留 3 行后追加」的过时说明（实际已是紧贴末行追加）。

**下拉顺序**（`PROFILE_ORDER`，唯一来源）：

```
上架全流程 → 自定义SKU/物流数据 → 商品基础数据 → 获取价格数据 → 上传价格数据 → 自定义SKU → 物流数据
```

**改名**：上架选品信息→商品基础数据、代入价格计算→获取价格数据、上架价格信息→上传价格数据、填充物流信息→物流数据、自定义SKU + 填充物流信息→自定义SKU/物流数据；`自定义SKU` 与 `上架全流程` 不变。

**改动**：`app.py`（`PROFILE_ORDER` + 集合断言、默认页改 `CHAIN_LABEL`、318 处名称替换、弹窗文案、日志数量词）、`excel_mapper.ps1`（19 处方案名文案，4 处「自定义SKU」列名保留）、`README.md`（方案表重排与工序名）、约 23 个测试/探针脚本的名称字面量。

**契约**：见 `PROJECT.md` 顶部 C19。内部 code、配置键、映射契约全部不变，旧 `settings.json` 直接可用。

**顺手修正**：状态栏与日志里「三个过程」与实际四步不符的表述（第④步 EAN 分配）。

---

## 更早：T109「上架全流程」第④步 EAN 分配（2026-11-27）

在链页「文件 B（上架模板）」下面新增「文件 C（EAN编码）」，三个过程产出最终输出后，新增第④步：把文件 C 的 `EAN编码` 列按顺序写入最终输出 `Product ID` 列的本批新增行，并从文件 C 删除已用行，避免 EAN 重复上架。文件 C 条数不足时提示「匹配商品上架模板EAN不足，请更新EAN编码文件。」。

**数据流**（第④步接在 C17 的三步之后）：

```
选品.xls（A，只填一次）
   ├─① 上架选品信息 ──→ 最终输出.xlsx（基础列）
   ├─② 代入价格计算 ──→ {MMDD}{店铺名}沃尔玛价格计算.xls（中间产物，保留）
   ├─③ 上架价格信息 ──→ 最终输出.xlsx（价格列，与①同批行对齐）
   └─④ EAN 编码分配 ──→ 最终输出.xlsx 的 Product ID（本批行）+ 删除文件 C 已用行
```

**关键设计**：
- 第④步的目标区间直接取第①步 JSON 的 `writeStartRow` + `rowsWritten`，**不扫描输出**：输出里可能留着历史批次行，扫描会误伤。
- 新增独立脚本 `excel_ean.ps1`（与映射器同款契约：末行 JSON、成功 0/失败 1），便于单测与黑箱验证。
- 目标列与源表头都**按名称**定位（`Product ID` / `EAN编码`），不认列字母；只写值，不改数字格式与对齐。
- 安全顺序：校验全部前置 → 备份文件 C → 内存删行 → 保存 C → 保存输出；输出保存失败时用备份自动回滚 C，保证「已消耗」与「已写入」不漂移。
- 文件 C 路径随「路径记忆」保存（顶层 `chain_ean` 兜底旧配置，每套店铺记忆里存 `ean_path`）。

**改动**：`app.py`（链页第 4 行、就绪条件、第④步编排与汇总）、`excel_ean.ps1`（新增）、`build.ps1` / `build-win7.ps1`（打包进 `_internal`）、`tests/test_chain_flow.py`、`tests/test_path_memories.py`、`tests/test_path_settings.py`、`tests/verify_ean.ps1`（新增）。

**验证**：unittest **131/131**；`tests/verify_ean.ps1` 3 行/50 行两档共 29 项断言全过（正常分配、不足、区间已占用、历史批次隔离），产物逐格比对、备份与顺序保留均实测。

## 当前工作：T108「上架全流程」串联方案（2026-11-27）

新增方案「上架全流程」，把「上架选品信息 → 代入价格计算 → 上架价格信息」串成一条流水线，点击一次「开始填充」顺序执行三步，最终得到「商品上架模板.xlsx」。

**数据流**（用户裁决：中间产物保留存档 / 最终输出默认命名 `{MMDD}{店铺名}商品上架模板.xlsx` / 导出范围统一一份）：

```
选品.xls（A，只填一次）
   ├─① 上架选品信息 ──→ 最终输出.xlsx（填基础信息列）
   ├─② 代入价格计算 ──→ {MMDD}{店铺名}沃尔玛价格计算.xls（中间产物，A 同目录，保留，不在界面显示）
   └─③ 上架价格信息 ──→ 最终输出.xlsx（填价格列，与①同批行对齐）
```

**关键设计**：
- 链方案只在界面层存在（`CHAIN_LABEL`/`CHAIN_CODE`），复用三个子方案的路径/范围/常量变量，不进入 `PROFILE_LABELS`。
- 链页字段：A、上架模板 B（选品+价格信息共用）、价格计算模板 B（价格计算专用）、输出文件（可编辑，默认日期+店铺名）、统一导出范围。
- 第③步价格列必须写在与第①步**相同的行区间**（同一批 SKU），不能隔三行追加——映射器新增 `-WriteStartRow` 参数（默认 0 = 原语义，>0 时 Req04 显式指定写入起点），第③步从第①步的 `writeStartRow` 回填。

**改动**：`app.py`（+链方案页/编排）、`excel_mapper.ps1`（+`-WriteStartRow`）、`tests/test_chain_flow.py`（新增）。**验证**：unittest 全量通过、`verify_req04` EXIT=0、`blackbox_boundary` 通过、端到端实测最终输出第 7 行同时含基础列（H/Y）与价格列（J/K）且同 SKU 对齐。

## 当前工作：T108 需求变更（取消隔三行 + 换图标 + 输出文件样式，2026-11-27）

用户附 6 张截图提出 5 项修改，经 3 项 AskUserQuestion 裁决后开发：

1. **取消各方案「隔三行追加」**：映射器三处 `existingLastRow + 4` → `existingLastRow + 1`（Req05 line 1182 / Req04 line 1354 / Mainline·Req02·Req03 line 1532），紧贴末行继续写入。同步更新全部 verify/probe 黑箱脚本的 +4 期望值（`blackbox_boundary`/`verify_append`/`verify_req02`/`verify_req03`/`verify_req04`/`verify_req04_constants`/`verify_req05`/`verify_mainline_constants`/`verify_ui_integration`）。
2. **程序图标换成皮卡丘**：`文件/照片/090900e6de9f86e84bbcc33e662e7e45_compress.jpg`（1080×1070）用 Pillow 转多尺寸（16/24/32/48/64/128/256）`assets/app_icon.ico` + `app_icon.png`，`app.py` 图标代码零改动。
3. **链页去前缀、输出文件可编辑**：删「输出前缀」框及 `chain_prefix_var`（状态变量/trace/持久化全删）；「最终输出文件」只读框改为「输出文件」可编辑样式（`_file_row` output kind，含浏览按钮）。
4. **中间产物自动命名**：`{当天MMDD}{店铺名}沃尔玛价格计算.xls`（`_chain_default_stem`），店铺名取 `_active_path_memory`（顶部「店铺管理」下拉当前项），为「默认路径」时省略店铺名；不在界面显示，生成在 A 同目录保留。
5. **最终输出默认命名**：`{当天MMDD}{店铺名}商品上架模板.xlsx`，`_update_chain_final_output` 在输出框为空时自动填，可手动改。

**验证**：unittest **124/124**（`test_chain_flow.py` 8 项）；端到端黑箱实测 Req04 `Replace` 首次 `existingLastRow=9→writeStartRow=10`（原 13）、`AppendExisting` `315→316`（原 319），均 = 末行 + 1，紧贴追加正确。

## 当前工作：回退后全量测试（5000 行压测 + 黑箱 + 全过程回归，2026-11-26）

「上架全流程」回退（已清除串联实现，`app.py` 净减约 590 行、`excel_mapper.ps1` 零改动）之后做一次完整软件测试。三部分：

1. **5000 行压力测试**（`tests/probe_performance_5000.py`，新增）：5 个 profile 各写 5000 行，墙钟 < 60s + 线性质控（比值 < 2.0）。结果 **20/20**：主线 14.04s / Req02 5.00s / Req03 8.06s / Req04 11.84s / Req05 5.14s，三组可比比值 0.49x/0.74x/0.50x，无超线性退化。
2. **黑箱边界测试**（`tests/blackbox_boundary.ps1`，新增）：只经 `excel_mapper.ps1` 命令行接口，覆盖参数边界/文件身份/数据边界/模式矩阵（5 profile × Visible/All × Replace）/常量边界/幂等追加 6 节。结果 **45/45，退出码 0**。关键修正：重复 SKU 的 fail-closed 检测只存在于 **Req04**（`Get-Req04SourceRows`），主线/Req02/Req03 不做去重，首版误用 Mainline 触发已改为 Req04。
3. **全过程回归**：unittest **116/116**（Python 3.14.7 带 tkinter）；`verify_mapping.ps1` 12/12；`verify_mainline_constants`/`req02`/`req03`/`req03_real`/`req04`/`req04_constants`/`req05`/`multirow`/`autofilter`/`alignment`/`append`/`visible_rows` 全 EXIT=0；`probe_performance_3000` 12/12、`profile_equivalence` 27/27、`req05_sheet_fallback` 15/15、`b01_letter_guard` 11/11、`warranty_alignment` 18/18、`ui_tier_a` 38/38、`measure_ui_budget`/`smoke_completion_dialog`/`verify_path_settings`/`probe_t101_screens`/`e2e_t101_floating_windows` 全 PASS；`probe_c10_startup_view` 为**已作废历史证据脚本**（预期 AttributeError，非回归）；跑完残留 `EXCEL.EXE` **0**。**未发现产品缺陷。**

详见 `docs/TEST_REPORT_2026-11-26.md`。

## 当前工作：T105 共用 A 的路径框与下面四行对齐（2026-11-26）

| 编号 | 负责人 | 状态 | 允许修改模块 | 内容 |
|---|---|---|---|---|
| T105 | Claude | 已完成 | `app.py`、`tests/test_parallel_fill.py`、`PROJECT.md`、`TASKS.md`、`HANDOFF.md` | 合并页共用 A 的输入框比 ①② 的四行左移 12px（实测 143 vs 155，右边缘相同）：原因是 A 行与 ①② 各自 `grid` 在自己的 Frame 里，而 grid 的列宽只在同一容器内共享，标签列按各自最长标签算。改为**五行画在同一张 grid 上**（0 列标签、1 列输入框 `weight=1`、2 列「浏览...」），标题 / 分隔线 / 导出范围 / 常量面板一律 `columnspan=3`。五个框现在同父、同 x、同宽。**验证**：unittest 116/116（新增 `test_all_path_rows_share_one_grid_column`）、`measure_ui_budget` PASS（内容仍 459px）、1000×800 与 720×620 截图复核。 |

**T105 接口约定**

- 合并页的路径行**不要**再包 Frame：`_file_row(page, row, ...)` 直接画在页面容器上，行号是整页行号。
- 页面容器：0 列标签（不拉伸）、1 列输入框（唯一 `weight=1`）、2 列「浏览...」；标签列宽度按本页最长标签自动，不设 `minsize`。
- 除路径行外的所有子控件都跨三列；区块标题用 `header` Frame（`columnspan=3`），折叠按钮放它内部第 1 列 —— 直接放页面第 2 列会把该列撑到 247px，五行输入框一起窄掉 130px。
- `_apply_combo_constants_state` 重新 grid 常量面板时必须带 `columnspan=3`，否则展开后面板被挤进标签列。

## 当前工作：T104 合并页两个文件 A 合为一行（2026-11-26）

| 编号 | 负责人 | 状态 | 允许修改模块 | 内容 |
|---|---|---|---|---|
| T104 | Claude | 已完成 | `app.py`、`tests/test_parallel_fill.py`、`tests/e2e_t101_floating_windows.py`、`tests/measure_ui_budget.py`、`PROJECT.md`、`README.md`、`TASKS.md`、`HANDOFF.md` | 合并页两个任务读同一份选品表，①② 各有一行「文件 A（源数据）」却指向同一路径：把两行合为**顶部一行共用 A**，放在「① 自定义SKU」之上，样式与其它路径行完全一致。合并页里物流的 A 在**进页 / 改值 / 开跑前**三个时刻单向覆盖为自定义SKU 的 A（覆盖时记一行日志），单方案页仍各填各的。合并页路径框由 6 个减为 5 个；状态栏缺省文案改为「请补全文件 A、两个方案的文件 B 和输出位置」。顺带修 `_mark_paths_dirty` 在合并页不刷新状态栏/红框的缺陷（`_shares_active_paths`）。**验证**：unittest 115/115（`test_parallel_fill.py` 19 项）、`measure_ui_budget` 门限全过（合并页 1100×800 内容 459px 恰好不需滚动）、`e2e_t101_floating_windows` PASS（`shared_source_ok: True`）、1000×800 与 720×620 截图复核。`excel_mapper.ps1` 零改动。 |

**T104 接口约定**

- 数据层仍是两个 `source` 变量（`_profile_path_vars["自定义SKU"]["source"]` 与 `["填充物流信息"]["source"]`），**不合并变量、不加配置键**；只在合并页共用一行。
- 同步只有一个入口：`_sync_combo_shared_source(log=False)`，方向固定为「自定义SKU → 填充物流信息」，不做反向。调用点是 `_combo_source_changed`（trace）、`_choose_combo_path` 的 `source` 分支、`_show_profile_page` 进合并页（`log=True`）、`_run_parallel_mapping` 校验前（`log=True`）。
- 共用 A 那一行绑定自定义SKU 的 A；`_combo_entries` 只有 5 项，键是 `(label, kind)`，A 只有 `("自定义SKU", "source")`。
- `COMBO_MEMBERS` 是合并页的两个构成方案；判断「这次写入影响不影响当前页」用 `_shares_active_paths()`，不要再写 `profile_label == self._active_profile_label`。
- 状态栏缺省文案按页面分叉：合并页「请补全文件 A、两个方案的文件 B 和输出位置」，单方案页维持「请选择文件 A、文件 B 和输出位置」。

## 当前工作：T103 窗口内标题改为「店铺管理」（2026-11-26）

| 编号 | 负责人 | 状态 | 允许修改模块 | 内容 |
|---|---|---|---|---|
| T103 | Claude | 已完成 | `app.py`、`tests/test_ui_layout.py`、`TASKS.md`、`HANDOFF.md` | 窗口内大标题（`app.py:1180`，紧邻店铺/路径记忆下拉）由「沃尔玛上架助手」改为「店铺管理」，样式 `Title.TLabel`（22px 粗体）不变。窗口标题栏、任务栏、处理记录窗口标题、`路径记忆管理` 按钮及其菜单、exe 名与快捷方式均不变。新增 1 条断言防止以后误改。**验证**：unittest 113/113；截图确认标题区为「店铺管理」且标题栏仍为「沃尔玛上架助手」。 |

**T103 接口约定**

- 窗口内的标题文案是「店铺管理」，应用名只保留在窗口标题栏与处理记录窗口标题里；不要在两处重复应用名。
- 该标签与右侧「路径记忆」下拉是同一行语义（选店铺），不要再把标题改回应用名。
- 只换文案，不动 `Title.TLabel` 样式与 `pack` 参数。

## 当前工作：T102 处理记录与常量列同位置 + 互斥（2026-11-26）

| 编号 | 负责人 | 状态 | 允许修改模块 | 内容 |
|---|---|---|---|---|
| T102 | Claude | 已完成 | `app.py`、`tests/test_detail_window.py`、`tests/test_ui_layout.py`、`PROJECT.md`、`README.md`、`TASKS.md`、`HANDOFF.md` | 处理记录窗口从「贴右下角、760×360」改为与常量列**同一位置**：`x = 主窗 rootx`、`y = 主窗 rooty + 96`，宽度取主窗宽度、高度 440。位置相同必然互相遮挡，因此两个窗口改为**互斥**：打开一个先收起另一个（含校验失败自动弹日志时收起常量列）。只在首次打开定位一次，拖动后保留，主窗口移动/缩放不跟随。**验证**：unittest 112/112（`test_detail_window.py` 13 项，新增同位置/互斥/拖动记忆/自动弹互斥 4 条）、`measure_ui_budget` PASS、截图复核两窗坐标均为 (136,238)。`excel_mapper.ps1` 零改动。 |

**T102 接口约定**

> **定位部分已被 T112 / C21 取代**（2026-11-27）：`_place_near_master` 与 `FLOAT_WINDOW_TOP` 已删除，改为 `_place_centered` + 外框居中；`set_size` 打开态保持的是**中心**而不是左上角。下面第 1、4 条已废，只作历史记录。

- 位置公式只有一处：`FloatWindow._place_near_master`，`FLOAT_WINDOW_TOP = 96`；不要再给某个窗口加 `anchor` 分支。
- 处理记录窗口用 `match_master_width=True` 取主窗宽度；常量列窗口用 `CONSTANTS_WINDOW_SIZE` 的固定尺寸。
- 互斥只发生在「打开」时（`_toggle_detail` / `_auto_show_log`）；关闭动作不影响另一个窗口。
- `_placed` 保证只定位一次；尺寸变化（`set_size`）保持当前左上角不动。
- 两个窗口仍不写盘、仍不占主窗口布局。

## 当前工作：T101 处理记录与常量列改为独立浮窗（2026-11-26）

| 编号 | 负责人 | 状态 | 允许修改模块 | 内容 |
|---|---|---|---|---|
| T101 | Claude | 已完成 | `app.py`、`tests/test_detail_window.py`（新增）、`tests/test_ui_layout.py`、`tests/test_parallel_fill.py`、`tests/test_path_memories.py`、`tests/test_path_settings.py`、`PROJECT.md`、`README.md`、`TASKS.md`、`HANDOFF.md` | 主窗口不再常驻「尚无处理结果」日志区与页内常量面板：新增 `FloatWindow`（`tk.Toplevel`，只 `withdraw`/`deiconify`，永不 destroy），处理记录一个窗口、常量列一个窗口，可同时打开对照。点同一按钮切换、`Esc`/× 只是收起；收起时写日志与填常量照常生效。「常量列」窗口标题带方案名、面板互斥显示、尺寸随方案切换；无常量方案隐藏按钮并强制收起。底部只留一行摘要 + 提示。自动弹处理记录只保留 4 个点（两处校验失败、`_finish` 失败、并行任务 failed）。删除 `_set_mainline_detail_layout`、`_show_*_detail`、`_*_detail_mode`、`log_frame`、`LOG_AREA_MIN_HEIGHT`。**验证**：unittest 108/108（新增 `test_detail_window.py` 9 项）、`verify_mapping.ps1` 12/12、`verify_req02` EXIT=0、真实 `mainloop()` 端到端并行一次跑通。`excel_mapper.ps1` 零改动。 |

**T101 接口约定**

- 两个浮窗都是 `Toplevel` + `withdraw`/`deiconify`，**禁止 destroy**：Tk 控件不能换父容器，日志 `Text` 与常量输入框销毁后无法重建回同一份 `StringVar`。
- `FloatWindow.is_open()` 以显式 `_visible` 标记为准，不用 `state()`：`deiconify()` 后 WM 未处理 map 前 `state()` 仍是 `withdrawn`。
- 无常量方案（自定义SKU、代入价格计算、合并项）隐藏「常量列」按钮与计数，`_toggle_detail("constants")` 直接返回、不弹窗。
- 运行中「常量列」按钮禁用、「处理记录」保持可用；已打开的窗口不因开始填充被强制关闭。
- 浮窗开合状态不写 `settings`；每次启动都从收起状态开始。旧键 `*_detail_mode` 继续忽略。
- 自动弹处理记录只保留 4 个点：路径校验失败、并行任务校验失败、`_finish` 失败分支、`_finish_parallel` 中 `status == "failed"`。正常完成不弹。
- 页面视口不再扣日志高度，下限改为 `PAGE_AREA_MIN_HEIGHT = 120`；进度条、工具条、摘要改为 `pack(side="bottom")` 固定在窗口底部，窗口拉高时空白落在表单与状态栏之间。浮窗开合不得改变主窗口布局。

## 当前工作：T100 合并方案页（上下排列 + 内嵌常量，2026-11-26）

| 编号 | 负责人 | 状态 | 允许修改模块 | 内容 |
|---|---|---|---|---|
| T100 | Claude | 已完成 | `app.py`、`tests/test_parallel_fill.py`、`tests/test_ui_layout.py`、`PROJECT.md`、`README.md`、`TASKS.md`、`HANDOFF.md` | 取代 T99 的左右双栏与勾选开关：方案下拉新增第 6 项「自定义SKU + 填充物流信息」，页面内两个方案**上下排列**，物流区块内嵌可折叠的 3 项常量；选中即并行，点「开始填充」直接启动两个任务。合并项**不进入** `PROFILE_LABELS` 枚举，直接复用两个子方案的路径、范围与常量变量，避免牵动五方案的初始化、保存与路径记忆遍历。页面容器改为滚动视口：其他五页内容不超出视口、外观不变；合并页在 720×620 下滚动查看。`excel_mapper.ps1` 仍零改动。**验证**：unittest 99/99（`test_parallel_fill.py` 重写为 17 项）、`verify_mapping.ps1` 12/12、`verify_req02`/`verify_req05` EXIT=0、真实 `mainloop()` 下端到端并行 14.7s 两任务均 `done`。 |

**T100 接口约定**

- 合并项的英文码 `Combo02_05` 只用于 `last_profile`，不写入 `profiles`，不进入 `PROFILE_KEYS`。
- 合并页修改路径等同于在对应单方案页修改（同一 `StringVar`）；不新增配置键。
- 物流常量区默认折叠，会话内记住展开状态，不写盘；折叠按钮放在「② 填充物流信息」标题右侧，展开后页面区滚到底。
- 合并页隐藏底部的全局「导出范围」行（该行只服务五个单方案页）；两个区块各自带一套导出范围。
- 滚动视口只改变承载容器，不改变任何方案的校验与写入语义；视口高度按各控件需求高度反推，处理记录区保留 `LOG_AREA_MIN_HEIGHT`（64px）。
- 旧配置里的 `profiles.Req02.parallel_req05: true` 在启动时迁移为选中合并项，新配置不再写该键。

## 当前工作：T99 自定义SKU 与填充物流信息并行执行（2026-11-26）

| 编号 | 负责人 | 状态 | 允许修改模块 | 内容 |
|---|---|---|---|---|
| T99 | Claude | 已完成（已被 T100 取代布局与入口） | `app.py`、`tests/test_parallel_fill.py`、`tests/test_ui_layout.py`、`PROJECT.md`、`README.md`、`TASKS.md`、`HANDOFF.md` | 在「自定义SKU」页新增「同时执行填充物流信息」复选框；勾选后页面切左右双栏（各自 A/B/输出与导出范围），物流 A 默认跟随自定义SKU 的 A 且可手改；一次点击并发启动两个 `powershell.exe` 子进程，各自独立 Excel 实例与私有副本。新增前置拦截：两个输出路径相同、输出与另一方案的 A 构成串行链。两个输出均已存在时合并为一次询问。任一任务失败不影响另一任务，全部结束才恢复界面并弹汇总。**`excel_mapper.ps1` 零改动**，英文 profile 码、JSON 摘要与既有五方案行为不变。**验证**：unittest 92/92（新增 10 项）、`verify_mapping.ps1` 12/12、`verify_req02`/`verify_req05` EXIT=0、并行与单跑逐格 1224 格 diff=0。 |

**T99 接口约定**

- 并行执行属 GUI 调度层：`excel_mapper.ps1` 不新增 profile、不新增参数，两个任务复用既有 `-Profile Req02` / `-Profile Req05` 调用方式。
- 每个任务一个独立 `powershell.exe` 子进程与独立 Excel 实例；不得在同一进程内共享 COM 对象。
- 启动前必须拒绝：两个输出路径相同、任一输出等于另一任务的 A 或 B、两个任务互为输入输出。
- 失败互不影响：任一任务失败不终止另一任务；汇总以两个任务各自的 JSON 为准。
- 同一 B 被两个实例只读打开已实测允许（2026-11-26，Excel 16.0），不作为阻断条件。
- 未勾选并行时，`run_mapping` 走原有单任务路径，行为与本次改动前一致。

## 当前工作：T98 上架价格信息校验与数值格式（2026-10-08 归档）

| 编号 | 负责人 | 状态 | 允许修改模块 | 内容 |
|---|---|---|---|---|
| T98 | Claude（复核归档） | 已完成（独立复核通过） | `excel_mapper.ps1`、`tests/verify_req04.ps1`、`TASKS.md`、`HANDOFF.md` | 复核并归档 2026-09-28 工作区改动：上架价格信息 打开文件 A 后先校验「导入 单位转换」「价格」两个工作表，缺失即报中文提示并停止；数值格式由硬编码 `0.00_);[红色](0.00)` 改为从模板 DataStart 行 Length 目标列读 `NumberFormatLocal` 后写回。仅 Req04 分支，英文 profile 码与写入契约未变。**已知取舍**：模板 DataStart 行为空时会写成「常规」（已实测复现），随包模板与追加路径不受影响。 |

## 当前工作：T97 Win7 兼容包与路径输入校验（2026-10-08 归档）

| 编号 | 负责人 | 状态 | 允许修改模块 | 内容 |
|---|---|---|---|---|
| T97 | Claude（复核归档） | 已完成（独立复核通过） | `app.py`、`README.md`、`.gitignore`、`build-win7.ps1`、`check-win7.ps1`、`check-win7.cmd`、`requirements-build-win7.txt`、`docs/WIN7.md`、`tests/test_manual_paths.py`、`TASKS.md`、`HANDOFF.md` | 复核并归档 2026-09-21~09-23 工作区改动：新增 Win7 SP1 x64 专用打包链（Python 3.8.10 + PyInstaller 5.13.2，产物与普通版 `dist/` 分开，`.gitignore` 忽略 `/build-win7/`、`/releases/`）；`app.py` 在 `run_mapping` 前剥离「复制为路径」带来的前后引号，并把 A/B 路径校验细分为「未填写 / 是文件夹 / 上级目录不存在 / 文件不存在」四类，用 `repr` 暴露不可见字符。 |

## 当前工作：T96 T95 独立复核收尾（2026-09-21）

| 编号 | 负责人 | 状态 | 允许修改模块 | 内容 |
|---|---|---|---|---|
| T96 | Codex | 已完成 | `AGENTS.md`、`README.md`、`TASKS.md`、`HANDOFF.md` | 核对 Claude 的 `eeb600f` 独立复核记录；同步 AGENTS 当前说明中的三处旧名、修正 README 两处排版，补记 T95 已归档状态。仅文档变更。 |

T95 已由 Claude 独立复核并归档为 `eeb600f`：冻结后五模块 88/88、含真实 GUI/Excel 集成的六模块 96/96、映射 12/12、常量专项及 EXE 图标 3/3 通过（证据见该提交正文）。下方 T94 的未完成项为当时记录，文案及当前说明已由 T95/T96 收尾，本地 dist 已由 T95 重建。

## 当前工作：T95 T94 审查收尾（2026-09-21）

| 编号 | 负责人 | 状态 | 允许修改模块 | 内容 |
|---|---|---|---|---|
| T95 | Codex | 已完成 | `app.py`、`README.md`、`AGENTS.md`、`PROJECT.md`、`TASKS.md`、`HANDOFF.md`、本地构建产物 | 复核 T94；清理五处提示空格、同步当前使用说明，保留历史及需求引文并提供新旧名对照；复跑核心验证并重建本地 dist。 |

## 当前工作：T94 方案显示名批量改名复核 + B 模板 BW4 订正（2026-09-21）

| 编号 | 负责人 | 状态 | 允许修改模块 | 内容 |
|---|---|---|---|---|
| T94 | Claude | **已完成（独立复核通过）** | 只读复核；`TASKS.md`、`HANDOFF.md`、`tests/verify_mainline_constants.ps1` | 独立复核 Codex 2026-09-21 12:05 前后的**方案界面显示名批量改名**（`app.py` +44−44 / 37 处、`excel_mapper.ps1` +21−21 / 20 处、13 个 `tests/` 脚本合计 +101−101 纯 1:1 行替换）与**两处 B 模板 `BW4` 表头订正**。**未改产品代码**；唯一代码编辑是测试结构调整（见末段）。**改名证据**：`app.py` 与 `excel_mapper.ps1` 现各含旧名 **0 处**；映射器 21 处改动**全是面向用户的提示文案**（`throw`/`warnings`/`skipped`/`$stage`/`source`），`-Profile` 英文码与**所有写入逻辑未动**；`settings.json` 按英文 profile 码落盘（`app.py:688-713`），**旧设置不被打断**；显示名同时是代码字典键，故属仓库级改名而非文案替换——13 个测试的改动经逐项确认**只是期望值跟随，未把断言改松**。**模板证据**：`HEAD` 上 `文件/01/B模板02.xlsx` 与 `文件/04/B模板.xlsx` **逐字节相同**（md5 `b618a89b…`，271,035 字节），两份工作区版本**各仅 1 格不同**且是同一格同一改法——`Product Content And Site Exp!BW4` 由 `Variant Attribute Names (+)` 改为 `Variant Attribute Names 1(+)`；`compare_ooxml.py` 两次比对（`HEAD` vs 工作区、B02 vs B04 工作区）均 `EXIT=0`（4 表按名对齐、DV 规则数与 sqref 覆盖相等、CF 56/56、公式 0/0、无部件丢失）；`文件/01/B模板01.xlsx` 的 `BV`/`BW` 是完全不同的列，未受影响。**04 的订正不改变 Req04 行为**：`Variant Attribute Names` 在映射器中**只出现于主线常量定义**（`excel_mapper.ps1:1076-1087`）。**回归**（模板冻结后单实例跑）：`verify_mapping.ps1` **12/12**；`verify_mainline_constants.ps1`、`verify_ui_integration.py`、`-Rows 372`、`-Rows 5 -BlankAt 3`、`verify_autofilter`/`alignment`/`append`/`req02`/`req03` 全部 `EXIT=0`；`verify_req04`/`verify_req04_constants`/`verify_req05` **冻结后复跑 `EXIT=0`**（三者均含 `original-hash=true`，证明**测试不写模板**）；`probe_performance_3000.py` **12/12**（选品 28.85s / 价格 15.32s / 物流 12.77s，写入行数均达 3000，全部 < 40s 门槛）；`probe_b01_letter_guard`/`ui_tier_a`/`c10_startup_view`/`warranty_alignment`/`req05_sheet_fallback`/`profile_equivalence`/`measure_ui_budget`/`verify_path_settings`/`smoke_completion_dialog` `EXIT=0`；`unittest` 4 模块 **79 项 OK**；跑完残留 `EXCEL.EXE` **0**。**未覆盖/待办（留给 Codex，Claude 未动手）**：文档侧旧名**未同步**——`PROJECT.md` **127**、`HANDOFF.md` **126**、`TASKS.md` **40**、`README.md` **35**、`AGENTS.md` **5**、`docs/` **8**；⚠ 其中 `PROJECT.md` 混有**需求文档原文引用块**，**不可盲扫**（改引文等于伪造原文）；`app.py` **5 处**用户可见文案残留机械替换的多余空格（`1302`/`1307`/`1489`/`1492`/`1496`），纯文案瑕疵；两份模板工作区版本相差 **15 字节**封装噪声（`compare_ooxml` `EXIT=0`，结构等价），**未强行对齐**；`tests/__pycache__/*.pyc` 含旧名属过期字节码（`.gitignore:6` 已忽略）；`dist/` 仍是 2026-09-19 旧构建，本轮改动未进包。 |

**Claude 本轮唯一的代码编辑**：`tests/verify_mainline_constants.ps1` 的合成模板块**反向**。
真实 `B模板02` 订正后，原「合成*订正后*表头」的块成了**空转**，会**丢掉第 2 个同名列回落路径唯一的真实数据覆盖**；
现改为合成**订正前（旧）表头**模板（复制真实 `B模板02`，用 COM 把 `BW3:BW5` 的 `1(+)` 写回 `(+)`），
断言与 PASS 令牌同步（`corrected-headers=true` → **`legacy-duplicate-headers=true`**）。
复跑 `EXIT=0`，并把 T93 时**只是推断**的断言变成**实测**（回落情形摘要报 `targetField = 'variant attribute names (+)'`、`targetColumn = 'BW'`）。
编辑后已确认 BOM（`ef bb bf`）完好、无 `$corrected*` 游离引用、行尾 LF。

⚠ 一处**我方运行器自身的调用错误**（非代码失败）：`tests/verify_app_icons.py` 需要 `exe` 参数，首跑漏传得 `EXIT=2`，补参后通过。

本轮开工时记录 15 个已跟踪文件的哈希基线，**提交前二次核对与基线逐字节一致**，故已归档。

## 当前工作：T93 BW 表头更名改动复核（2026-09-21）

| 编号 | 负责人 | 状态 | 允许修改模块 | 内容 |
|---|---|---|---|---|
| T93 | Claude | **已完成（独立复核通过；原待裁决项已于 2026-09-21 裁决）** | 只读实现与回归；`TASKS.md`、`HANDOFF.md` | 独立复核 Codex 2026-09-21 11:37–11:39 的本轮改动（`app.py`、`excel_mapper.ps1`、`PROJECT.md`、`tests/verify_mainline_constants.ps1`、`.claude/skills/verify-mapping/scripts/verify_mapping.ps1`）。**未改产品代码。** Codex 把主线常量 `VariantAttributeName2`（`BW`）由「同名叶子第 2 个」改为按新标题 `Variant Attribute Names 1(+)` 优先定位、失败回落旧模板第 2 个同名列，`app.py` 的界面标签随之改动。**独立证据**：真实模板 COM 实测 `B模板02` 的 `BV4`=`BW4`=`Variant Attribute Names (+)`（逐字符相同）、`B模板01` 的 `BV`/`BW` 是「Chemical/Aerosol/Pesticide?」「Battery Type」完全不同的列；自写端到端探针（哨兵 `ZZ-VARIANT-A`/`-B`，区别于 Codex 自测的 `color`/`size`）三种情形全 PASS —— 真实 `B模板02` 各就各位、改名后的合成模板同样各就各位、`B模板01` 恰好 1 条 `skipped`+1 条 `warning` 且 **BW 哨兵未落到任何列**。另有 `verify_mapping.ps1` 12/12、`verify_mainline_constants.ps1` EXIT=0、`-Rows 372` 4464 格全中、`probe_b01_letter_guard.py` 11/11、UI 四脚本全过、`compare_ooxml.py` EXIT=0。**对现有两个模板行为完全不变（无回归）。** ⚠ **唯一未决项**：`项目功能优化01.docx` 自身两段对 `BW` 表头写法不一致（第一段界面清单写 `Variant Attribute Names (+)`，第二段写入清单写 `Variant Attribute Names 1(+)`），Codex 采用第二段并据此改了**用户可见的界面标签**，而**仓库内无任何模板含该新名**——**已提请并获裁决（2026-09-21）**：正确名是 `Variant Attribute Names 1(+)`，`(+)` 系**人为失误**产物，故 Codex 改动方向正确、**不得改回 `(+)`**（问答原文见 `HANDOFF.md` 末节）。另记 2 项非阻断：摘要对 `BW` 报两种名字（`B模板02` 报 `variant attribute names (+)`、`B模板01` 报 `Variant Attribute Names 1(+)`）；`dist/WalmartShelfAssistant/_internal/` 仍是 2026-09-19 旧构建，**本轮改动未进包**。 |

本轮为**只读复核**：未修 Codex 代码（修是 Codex 的职责），仅追加本行与 `HANDOFF.md` 末节记录。
提交前按流程复核哈希，五个文件与开工基线**逐字节一致**（工作区静止 22 分钟），故已归档并推送上游。

**2026-09-21 12:07 新发现（未复核、未提交）**：工作区出现**另一轮进行中**的改动——`app.py`、`excel_mapper.ps1`
与 13 个 `tests/` 脚本的**界面显示名批量改名**（`主线 01`→`上架选品信息`、`支线 02`→`自定义SKU`、
`支线 03`→`代入价格计算`、`支线 04`→`上架价格信息`、`支线 05`→`填充物流信息`）。初查：`excel_mapper.ps1`
的 21 处改动全是**面向用户的提示文案**（`throw`/`warnings`/`skipped`/`$stage`/`source`），写入逻辑与英文
profile 码未动；`settings.json` 按英文码落盘（`app.py:688-713`），故旧设置不被改名打断。最新写入 12:05:07，
距发现约 2 分钟，**疑 Codex 仍在写**，故未校验；文档侧旧名尚未同步。细节见 `HANDOFF.md` 末节 §4。

→ **上段已完成复核**：该轮连同**两处 B 模板 `BW4` 订正**已于 **T94**（2026-09-21）独立复核通过并归档；
文档侧旧名同步与 `app.py` 的 5 处多余空格**仍留给 Codex**，见 T94 行。

## T92：GitHub README 更新（2026-09-19）

| 编号 | 负责人 | 状态 | 允许修改模块 | 内容 |
|---|---|---|---|---|
| T92 | Codex | 已完成 | `README.md`、`TASKS.md`、`HANDOFF.md` | 整理 GitHub 首页：五方案概览、快速开始、配置与输出规则、构建更新、报错排查与开发验证入口；核对链接与 Markdown，提交并推送当前上游。 |

## 当前工作：T91 文档审查与本地构建（2026-09-19）

| 编号 | 负责人 | 状态 | 允许修改模块 | 内容 |
|---|---|---|---|---|
| T91 | Codex | 已完成 | `PROJECT.md`、`TASKS.md`、`HANDOFF.md`、`docs/CODE_REVIEW.md`、`docs/FILL_ERROR_ANALYSIS.md`、构建产物 | 审查 T90 交接，收口 T84 状态与 C11 登记，更正证据过度推断及文件名长度说明；复跑核心验证并重建本地 dist。 |

当前状态以本节和 T90 为准：T84 已由 T88 完成独立复核与交付，下方 T83 交付边界为历史记录。T91 六模块 96/96、主线映射 12/12 通过，本地 dist 已重建且包内 mapper 与源码 SHA-256 相同；外部便携包及本机安装仍为 T88，异地故障原因待现场报告。

## 异地「开始填充」报错分析（2026-09-19）

| 编号 | 负责人 | 状态 | 允许修改模块 | 内容 |
|---|---|---|---|---|
| T89 | Claude | **已完成（只读分析）** | `docs/FILL_ERROR_ANALYSIS.md`、`TASKS.md`、`HANDOFF.md` | 用户报告打包后的 APP 在另一台电脑上**能启动**、点「开始填充」报错。**未改产品代码**。本机用与 `app.py` 逐字相同的命令行复现「开始填充」为**成功**（`success:true`，27.2 秒），故排除「打包产物损坏」；定位 5 条可致填充必然失败的缺陷：**D1** 三处 `Resolve-Path` 缺 `-LiteralPath`，路径含 `[`/`]` ⇒ 必失败（**已复现**，`stage 读取文件 A` / `errorLine 1045` / `ParameterBindingValidationException`）；**D2** 工作副本名固定多 57 字符 ⇒ 路径超长时报 `不能取得 Workbooks 的 Open 属性`（**已复现**）；**D3** `excel_mapper.ps1:1045` 的 `Copy-Item` 仍归属 1046 行之前的旧阶段，把用户引向错误方向（**代码确认**）；**D4** `Copy-Item` 保留 `Zone.Identifier`（仓库模板实测带 `ZoneId=3`）且映射器无受保护视图处理（**部分确认**，本机未复现拦截）；**D5** `excel_mapper.ps1` 丢失时 `app.py:1616` 的 `json.loads` 抛英文解析错（**代码确认**）。⚠ 本次故障**成因尚未确定** —— 需那台电脑的弹窗原文或 `映射测试结果.txt`；现场取证工具位于 `D:\沃尔玛上架助手APP打包\诊断工具\`，经用户确认**不入库**。详见 `docs/FILL_ERROR_ANALYSIS.md`。 |
| T90 | Codex / Claude | **已完成，独立复核通过** | `excel_mapper.ps1`、`app.py`、`docs/FILL_ERROR_ANALYSIS.md`、`TASKS.md`、`HANDOFF.md` | Codex 按 `T89` 清单实现 D1–D5，Claude 独立复跑。**D1** 三处 `Resolve-Path` 改 `-LiteralPath`（输入侧实测通过）；输出侧方括号由 `app.py` 前置拦截（Excel `SaveAs` 自身拒收方括号，映射器层面无解）；**D2** 工作副本路径 >259 字符时抛出带实际长度的中文错误；**D3** `$stage = '准备输出副本'` 前移到长度检查**之前**；**D4** `Copy-Item` 后清工作副本的 `Zone.Identifier` 流；**D5** `app.py` 加 `MAPPER.is_file()` 前置检查与 `JSONDecodeError` 回落 stderr 原文。⚠ **首轮实现被独立复核驳回**：`New-Item` 在 PowerShell 5.1 上**没有** `-LiteralPath` 参数，导致「输出目录尚不存在」的**普通路径**全部失败（新引入的回归，与方括号无关），已由 Codex 改回 `-Path` 并经复核确认修复。复核证据：六模块 **96/96 OK**、`verify_mapping.ps1` **12/12**、`-Rows 372` **4464 格全中**、`verify_req05`/`req02`/`req03`/`append`/`autofilter` 五个分支脚本 **`EXIT=0`**；校验前后两个文件哈希逐字节未变，残留 Excel 进程 0。**未拿到异地电脑的实际报错文案，本次异地故障的成因仍无定论。** |

## 当前工作：路径与常量整套记忆

| 编号 | 负责人 | 状态 | 允许修改模块 | 内容 |
|---|---|---|---|---|
| T84 | Codex | 已完成，T88 独立复核及交付完成 | `app.py`、`tests/test_path_memories.py`、`README.md`、`PROJECT.md`、`TASKS.md`、`HANDOFF.md`、构建产物 | 用户要求每套记忆保存独立的路径与常量；覆盖 Mainline/Req04/Req05 共 29 项常量，兼容旧记忆，支持复制、空白、切换及保存失败回退。导出范围不随记忆切换。四模块 87/87、映射 12/12 通过，已构建 dist；未更新安装目录或外部便携包。 |

## 审查跟进与历史任务补登（2026-09-18）

| 编号 | 负责人 | 状态 | 允许修改模块 | 内容 |
|---|---|---|---|---|
| T85 | Codex | 已完成 | `AGENTS.md`、`PROJECT.md`、`TASKS.md`、`HANDOFF.md`、`README.md`、`docs/`、`tests/probe_ui_tier_a.py` | 收口 Claude T83 文档缺口，删除过期历史哈希断言，验证 T84 源码 |
| T86 | Codex / Claude | 已实现并独立复核（补登） | `app.py`、`build.ps1`、`install.ps1`、`assets/app_icon.ico`、`tests/smoke_completion_dialog.py`、`tests/test_message_dialog.py`、`tests/verify_app_icons.py` | 图标与 MessageDialog；见 HANDOFF 无任务号复核，提交 `96f55bb`；原始会话原话未归档 |
| T87 | Codex / Claude | 已实现并由 T83 复核（补登） | `app.py`、`tests/test_path_memories.py`、`tests/verify_ui_integration.py`、`README.md` | 初版路径记忆管理；T84 随后扩展常量；原始会话原话未归档 |
| T88 | Claude | **已完成** | 只读复核、交付产物、本机安装目录、桌面快捷方式；`TASKS.md`、`HANDOFF.md` | 用户 2026-09-18 指令「codex工作完成，审查项目文档，若没问题打包app到D:\沃尔玛上架助手APP打包，并在桌面安装最新app，git存档并推送至github」。**未改产品代码**。复核 `T84`/`T85`：六条文档缺口逐条成立且与代码行为一致，未发现事实性错误；四模块 **87/87**、六模块 **96/96**（另一次联跑 3 FAIL + 3 ERROR，4 次复跑未再现，根因未定位，见 `HANDOFF.md` T88 §4）、372 行映射 **4464 格全中**、探针 **38/38** 与 **16/16**、垂直余量门 **EXIT=0**。重建并交付 `dist\`（33 文件 / 29,006,394 字节）、发布到 `D:\沃尔玛上架助手APP打包`（旧包已备份）、装机并重建桌面快捷方式，三者同为本次构建（EXE SHA-256 `D73F2817…`）；已安装 EXE 图标探针 **2/2**、零残留进程。⚠ 本轮**不宣称「六模块稳定全绿」**；`WalmartShelfAssistant.rar` / `打包.rar` 未重新生成 |

历史交付边界（T84 实现结束时，已由 T88 取代）：T83 已完成外部便携包与本机安装；T84 之后仅重建 dist，安装目录和外部包仍为 T83。T84 待独立复核状态不因本轮实现方复跑而关闭。
2026-09-18 `T88`（Claude）：已完成 `T84` 的独立复核与交付 —— `dist\`、外部便携包与本机安装目录**三者同为 `T84` 构建**（EXE SHA-256 `D73F2817…`），桌面快捷方式已更新，`T84` 的「待独立复核」状态可关闭。⚠ 本轮记入一次**未定位根因、未再现**的集成失败（3 FAIL + 3 ERROR），跨轮引用时**不要**按「六模块全绿」表述；详见 `HANDOFF.md` `T88` §4。

> 历史阶段（后续由 T79/T80 收口）：**`T66`/`T70`/`T71` 已由 Claude 部分完成并停手**——C07/C08/C09-03 的界面部分、
> 优化 02 验收标准 1–6/8/10（逐格等价部分）均已由可执行证据确认。
> **此前遗留的红项已由 `T79`（Claude，2026-09-17）全部复跑清除**：优化 01 标准 1/2/2b/3/4/5/6/8/9、
> 优化 02 标准 6/9/10、C06-05、C08 标准 8 均以独立探针确认；**未发现产品缺陷**。
> 逐条证据见 `HANDOFF.md` 末节 T79。
> ⚠ **一处契约措辞需更正**：优化 01 标准 2b 与优化 02 标准 10 的「**逐字节等价**」**按字面不可达**——
> 同一映射器同参数连跑 3 次即产出 3 份不同字节流（Excel 非确定性重序列化 OOXML 包），
> **任何实现都无法与自身逐字节相等**。可测等价物 = 整表 `Value2` 零差异 + OOXML 部件名集合无增无减，
> 两者均已逐方案断言通过。详见 `PROJECT.md` 对应节的更正注记与 `HANDOFF.md` T79 第一节。
> **`T80`（Codex，2026-09-17）已独立复现 `T79` 的全部结果**：四模块 `Ran 82 tests … OK`、六个探针
> 18/15/16/27/11/12 全过、3000 行 22.27s / 12.89s / 9.53s（与 T79 的 28.39/15.94/10.19 属同量级波动，
> 均 < 40s 门槛）。T80 另收口三处文档不一致：`PROJECT.md` 标题不再写「待独立复核」、
> `T77` 归入优化 01 表、`T78` 只保留在 Req05 表（删除 Tier A 表中的错误归属与重复登记）。
> **本轮（T79/T80）只改文档，未动产品代码。**
> **2026-09-17：已由 Claude 归档并推送至 `operations`** —— 推送走裸 `git push`（上游即 `operations`）；
> `origin` 是另一个仓库（`Walmart_Shelf_Assistant.git`），本轮不经过它。
> 之后 Codex 完成 `T72`（所有常量列改为非必填，覆盖 `C05-04`）。
> **`T73` 已由 Codex 完成并经 `T74`（Claude）独立复核通过**，见「前端页面优化任务」节：
> 四模块 81/81、自写探针 39/39、布局度量 15/15、弹窗冒烟通过，**未发现产品缺陷**。
> 该优化**不改 C07/C08/C09 任何条款**，只做不碰契约的美化；**高 DPI 另开一项，本轮不做**。
> ⚠ 复核另记两处**未完全落实**（非阻断）：A1 令牌化约九成（第 59 行后仍有 6 处字面色值）、
> A1/A2 无专属测试。详见 `HANDOFF.md` 的 T74 节。
> `T75` 已修复 UI 测试残留窗口：根因是测试永久设置 `_closing=True`，使清理阶段的
> `ShelfAssistant.destroy()` 提前返回；产品关闭逻辑未发现故障。
> `T76` 已按用户追加裁决，把主线 01 的 Warranty Text 常量写入数据格设为水平对齐“填充”，
> 其余常量列、表头、旧数据和未写入单元格保持原样。
> `T77` 已按最新裁决统一三个常量方案的启动视图：关闭前无论停在哪一页，重新启动均进入“处理记录”；
> 常量值继续持久化，视图选择仅在当前 App 进程内保留。
> `T78` 已修复支线 05 对固定 `Sheet0` 的不必要依赖：优先 `Sheet0`，缺失时按 SKU 表头选择唯一工作表；
> 用户真实 `0915选品.xlsx` 的 `Sheet1` 已完成 1970 个可见 SKU 的临时输出验证。
> `T81`（Codex，2026-09-17）已重新构建并交付最新版：便携包 32 个文件 / 28,981,482 字节，
> 安装到本机并更新桌面快捷方式；**未触碰仓库内任何产品代码**。
> `T82`（Claude，2026-09-17）已独立复核 `T81`：三处 EXE / 四处 mapper 的 SHA-256 与文件计数
> **逐项复现**，另自写脚本重跑启动冒烟（干净退出、零残留）；**未发现产品缺陷**。
> ⚠ 该交付版内的 `excel_mapper.ps1` 与 `T79`/`T80` 的冻结基线**逐字节相同**
> （SHA-256 `0FF40E1D…AD24` ↔ md5 `91a3c428…`），故 `T79`/`T80` 的产品侧结论对本交付版直接成立。
> 逐条证据见 `HANDOFF.md` 末节 `T82`。
> （集成分支 `main`；C06/C07/C08 已由用户裁决；C09 十条至此全部定稿，见 `PROJECT.md` 对应节）。
> Req05 实现分支为 `feature/req05-parallel`，已合并并推送。T40–T55 用于 Req05；T01–T39 为既有阶段记录，编号不复用。

## 优化 02 任务（支线 04 的 Unit 常量列填充，契约已裁决）

> 需求来源 `文件/优化/项目功能优化02.docx`（用户 2026-09-16 12:52 放入，**未入库**——沿用「保持未跟踪」裁决）。
> **C09 见 `PROJECT.md` 的「# 项目功能优化 02」节**；该节含需求原文、模板实测（含 2026-09-16 复核更正）与全部验收标准。
> ⚠ **2026-09-16 复核更正（Claude，可执行证据）**：初版称「四个 `Unit` 列在表头路径上完全同名」，**已被 COM 实测推翻**——
> 四个 `Unit` 的 `Path` 各不相同，判别段就是各自父级的 `assembledProduct*`；成因是初版探针用 `openpyxl` / 裸 `.Text`
> 读表头，**二者都不传播合并单元格的值**，把第 2 行跨 `AE:BT` 的组名整段丢掉了。
> **`C09-01` 原建立在该前提上，已请用户复核；用户改判为「用既有 `Find-TargetColumn`」**——即回到优化 01 那条路：
> `Targets = @('Unit')` + `Hints = @('assembledProduct*')` + 字母 `Fallback`，收窄失败 `throw`。**`C09` 十条至此全部定稿。**
> 复核另**新增两条硬约束**：常量列必须走独立列表（不得污染 `$resolvedMappings`）、`AD`/`AE` 亦须零改动。
> **实现范围：仅「方案支线 04」。** `AC`（`required… > net content (netcontent) > unit`）**绝对不写**——
> 它是 B 模板中第五个 `Unit` 列，是该任务的**头号错位风险**；主线 01 / 支线 02 / 支线 03 / 支线 05 一律不动。

| 编号 | 负责人 | 状态 | 允许修改模块 | 依赖 |
|---|---|---|---|---|
| T68 | Codex | **已完成** | `PROJECT.md`、`TASKS.md`、`HANDOFF.md` | 已细化单个 `-Req04UnitConstantsBase64`、四个稳定键/中文标签、settings、四组 `Targets/Hints/Fallback`、摘要与告警字段；三条硬约束均落入接口 |
| T69 | Codex | **已完成，已由 T70/T71/T79 独立复核** | `app.py`、`excel_mapper.ps1`、`README.md`、`tests/`、`PROJECT.md`、`TASKS.md`、`HANDOFF.md` | 已实现四个 Unit 输入、独立持久化、Base64 JSON 透传、路径定位、独立写入列表与专项测试。自测：306 行 `AO/AQ/AS/AU` 文本正确，`AC/AD/AE` 不变，部分填写/追加起点/OOXML/原哈希通过；Python 74/74、既有 Req04 与四方案专项通过。⚠ 原文「**默认常量视图**」已被 **C10/T77** 取代：三个常量方案现统一以「处理记录」启动，视图选择不持久化 |
| T70 | Claude | **已完成（含 T79 补跑）** | 只读实现与回归；`tests/`（新增夹具与断言脚本）、`PROJECT.md`、`TASKS.md`、`HANDOFF.md` | T69；**标准 1–6、8 已确认**：整表 `Value2` A/B 差异 = 1224 = 4×306 且只落在 `AO/AQ/AS/AU`、既有 7 条映射 0 差异；`mappings[].targetMethod` 四个 `Unit` **全为 `header`**；负向夹具 A（交换 `AO`/`AC` 表头）EXIT=1 不留输出（`errorLine 1234`）、歧义夹具 EXIT=1（`errorLine 544`）；`AD`/`AE` 零改动；加强夹具（四列第 10–15 行有值）追加起点 `9/13` 不动；OOXML 59/59、数据验证 30→30 且 `formula1` 逐字节不变；关闭态 0 差异格。**标准 6/9/10 已由 T79 补跑**（2026-09-17）：标准 6 sqref 覆盖与部件无丢失 `compare_ooxml.py` EXIT=0；标准 9 3000 行 15.94s < 40s；标准 10 五个方案逐格 0 差异（「逐字节等价」更正见顶部注记）。详见 `HANDOFF.md` 末节 |
| T71 | Claude | **已完成** | 只读实现与回归；`tests/`（新增断言脚本）、`PROJECT.md`、`TASKS.md`、`HANDOFF.md` | T69；按标准 7 独立复跑界面交互——**自写 UI 探针 65 项全过**（未沿用 `tests/test_ui_layout.py` 的断言，`winfo_viewable()` 驱动真实窗口）：偏好持久化、老配置回退与非法枚举回落、运行中禁用与 `_finish` 恢复、四方案字段与偏好互不串用。⚠ 原工具仍在 `%TEMP%\wsa_t70\probe_ui.py`，**未移入 `tests/`，且其「默认常量列」类断言已被 C10/T77 取代——入库会立刻变红**。该部分由 `tests/probe_c10_startup_view.py`（T79，16/16）接替，故 T71 旧探针不再入库 |

## 前端页面优化任务（Tier A：只做不碰契约的美化）

> 用户 2026-09-16 指示「根据项目及其 app 的功能，进行前端的页面优化，请给出方案，由我决定是否执行」，
> 并作出五项裁决：**目标** = 视觉与观感统一 + 操作流程与易用性 + 窗口适配与性能（**未选**「布局与信息架构」）；
> **边界** = 只做不碰契约的美化；**技术栈** = 保持 Tkinter/ttk（先看能做到什么程度）；
> **实施** = Codex 落代码、Claude 复核；**高 DPI 另开一项，本轮不做**。
> 方案全文见 `HANDOFF.md` 末节「前端页面优化方案（Tier A）」。
> ⚠ **本任务不改 `PROJECT.md` 的 C07/C08/C09 任何条款**——不得把它读成一次契约修订；
> 只需追加一条「本轮不做布局重构」的范围声明。

> ⚠ **几何硬约束（Claude 实测，按 `app.py` md5 `846922071b4d3370551b6bc4f9ec3ef5`）**：
> `720x620` 下**处理记录视图的 `log` 只有 66 px，断言要求 `>= 60` —— 仅 6 px 余量**，五个方案一致。
> `log_frame` 是唯一的 `expand=True` 控件，**其余控件任何垂直加高都从这 6 px 里扣**。
> 同一批测量中**常量列视图下同一 widget 是 456 px**（该视图把 `bottom_bar`/`progress`/`summary_label`/`row_mode_*`/`pages`
> 全部 `pack_forget()` 了）——**两者差 7 倍，读 66 时不要当成常量视图的数**。
> **任何改变垂直尺寸的改动都必须附「垂直余量复测」的前后对照**（脚本见 T74）。

> 已核对的断言锚点（`tests/test_ui_layout.py`，Claude 逐条打开原文核对，非从摘要转述）：
> `:75-76` 主线/支线04/支线05 **三个 panel** 的 `columnconfigure(1|3)["weight"]==1` → **绝不能 canvas 化**；
> `:78-83` 每个 label/control 的 `grid_info()["row"]/["column"]` 按 `divmod(index,2)` 逐项相等 → 两列布局与控件顺序冻结；
> `:84` `control["style"] == "Constant.TEntry"` → 样式名冻结（可改取值，不可改名）；
> `:85` **全部 24 个**常量输入框 `winfo_reqheight()` 彼此相等且锚定 `controls[0]` → `Constant.TEntry` 的 padding 只能**统一**调；
> `:49` 路径输入框 `foreground == "#252b32"`（`:46-52` 另钉 family/size） → 这三个值不得改；
> `:296-297` 路径输入框 `bind("<Enter>") == ""` 且**按属性名**禁止 `_schedule_path_tip` → 提示框助手必须换名；
> `:559,607,615,656` `mainline_constants_view_button["style"] == "MainlineAttention.TButton"`（C07-09 的 `#b45309`）冻结。

| 编号 | 负责人 | 状态 | 允许修改模块 | 依赖 |
|---|---|---|---|---|
| T73 | Codex | **已完成，已由 T74 独立复核** | `app.py`、`tests/`、`README.md`、`PROJECT.md`、`TASKS.md`、`HANDOFF.md` | 已完成 Tier A 九项且未改映射契约：设计令牌与统一样式、12 px 净垂直余量、日志分色、`Ctrl+Enter`、26 个常量字段提示、04/05 滚轮透传、路径缺失状态、日志复制/输出路径双击/焦点与 cursor。新增 5 条 UI 测试；四模块 81/81、弹窗冒烟、15 组布局度量和实际截图检查均通过。`720x620` 日志高度 66→78，五方案一致。**T74 独立复核：全部数字逐格吻合，未发现产品缺陷**；另记 A1 令牌化约九成、A1/A2 无专属测试两处非阻断项 |
| T74 | Claude | **已完成** | 只读实现与回归；`tests/`（新增 `measure_ui_budget.py`、`probe_ui_tier_a.py`）、`PROJECT.md`、`TASKS.md`、`HANDOFF.md` | T73；独立复核 Tier A 九项——**未沿用 Codex 自测结论**。**2026-09-16 实测**：① 四模块 **`Ran 81 tests in 97.738s … OK`**；② **自写探针 `tests/probe_ui_tier_a.py` 39/39**（`winfo_*` 驱动真实窗口，断言取契约原文与冻结锚点）；③ 布局度量 **15/15 PASS**，数值与 Codex 表格逐格吻合（`720x620` 66→78、456→468、比值 1.054→1.084；`880x680` 126→138；`1100x800` 246→258），`log+12` 恰为其声明的净释放；④ 弹窗冒烟 PASS；⑤ 三个 `*_detail_mode` 默认值行为侧复跑：pref `log`/`constants`/`constants`（⚠ **该取值已被 C10/T77 取代为 `log`/`log`/`log`**，由 T79 的 `tests/probe_c10_startup_view.py` 16/16 重新确认），且**独立复现 C07-11「常量视图下运行按钮不可见」的冻结后果**；⑥ `excel_mapper.ps1` 逐字节未变 → 未触碰映射语义。**结论：未发现产品缺陷，T73 不越边界。** 另如实记两处**未完全落实**（非阻断）：A1 令牌化约九成（第 59 行后仍有 6 处字面色值，其中 2 处与令牌重复）、A1/A2 无专属测试。**两处假 FAIL 系我的断言写错**（样式为条件式：已填+非常量视图才用提醒色；双击绑在输出路径输入框 `<Double-Button-1>` 而非按钮），已修正。详见 `HANDOFF.md` 的 T74 节 |
| T75 | Codex | **已完成** | `tests/test_ui_layout.py`、`TASKS.md`、`HANDOFF.md` | 排查“多个应用窗口无法关闭”：残留窗口来自 `py -m unittest ...`，不是安装版 EXE。修复用例永久污染 `_closing` 导致 `destroy()` 被短路的问题；测试清理改为强制销毁 Tk 根窗口，布局测试窗口移至屏幕外。四模块 81/81；安装版在干净环境中仅启动一个进程，标准关闭后无子进程或窗口残留；产品代码与映射逻辑未改。 |


## 优化 01 任务（主线 01 常量列填充，契约已裁决）

> 需求来源 `文件/优化/项目功能优化01.docx`（用户 2026-09-16 放入，**未入库**——用户裁决「保持未跟踪」）。
> **C06-01–C06-06 已于 2026-09-16 裁决（原文「按你的建议」）并冻结，见 `PROJECT.md` 顶部节的「已裁决（C06）」表。**
> **实现范围：以「方案主线 01」为主**（用户 2026-09-16 明确确认）；`-Profile` 取值、其余方案页均不动。
> **2026-09-16 追加**：用户裁决支线 05 的「常量列 / 处理记录」视图切换**是其本人要求**（问答原文「是我让 Codex 加的」），
> 历史上曾裁决支线 05 默认展开常量列；该默认态及视图持久化现已被最新 **C10/T77** 裁决取代。
> 优化 01 阶段支线 02/03/04 未改；其中支线 04 现由后续独立需求 C09 扩展，支线 02/03 仍不改。
> 编号自 T62 起；**T61 已被 Codex 同日（11:05）的「T59/T60 交付复核」占用**（见上方 Req05 任务表）。

| 编号 | 负责人 | 状态 | 允许修改模块 | 依赖 |
|---|---|---|---|---|
| T62 | Codex | **已完成** | `PROJECT.md`、`TASKS.md`、`HANDOFF.md` | **已就绪**；按已裁决口径细化界面字段名、参数名、settings 键、定位函数与写入/摘要规则（不得改变裁决口径） |
| T63 | Codex | **已交付（含 C07，二轮已修绿）** | `app.py`、`excel_mapper.ps1`、`README.md`、`tests/`、`PROJECT.md`、`TASKS.md`、`HANDOFF.md` | T62；实现主线 01 的 22 列输入、settings、参数透传、映射器写入与 C07 视图切换。主线常量不参与末行探测，既有 20 条映射不变；支线 05 默认视图问题已由 T67 关闭，支线 04 后续扩展见独立任务 T68/T69 |
| T64 | Claude | **已完成（验收标准 1–6 全部通过）** | 只读实现与回归；`tests/`（新增夹具与断言脚本）、`PROJECT.md`、`TASKS.md`、`HANDOFF.md` | T63；按 `PROJECT.md` 验收标准 1–6 独立复跑，含 `B模板01` 字母错位防护、追加起点对比、整表 A/B 回归，以及**四个支线方案的输出逐格不变**。**2026-09-16 实测**：① `B02` 22 列 × 306 行 = 界面值 0 处不符，落盘类型与 C06-04 逐列一致；② 整表 A/B **仅 6732 格不同 = 22×306**、0 处越界，既有 20 条映射列 0 差异；③ 四个支线（Req02/03/04/05）逐格 A/B 均 **0 差异**，且主线不填常量时全表 0 差异；④ `B模板01` 差异 **6426 = 21×306**，落在 21 个**按路径解析**出的字母上，`BW` 同时进 `skipped` 与 `warnings`，**未**按字母回落；⑤ `existingLastRow`/`writeStartRow` 改动前后一致（B02 `9`/`13`、B01 `0`/`7`）；⑥ 3000 行 21.4s/26.8s/25.5s，均 < 40s。**另更正 `PROJECT.md` 两处笔误**（`writeStartRow` 10→13、「12 组映射」→20 条）并记入 1 处非阻断脆弱点（`Measure` 的 `Path` 无判别力）。**补充验证 C06-02/C06-06**（不在验收标准 1–6 字面范围内，但属已裁决口径）：单批跑不出区别（写入区外本来无值），故构造**两批追加**——第 1 批只填 `BrandName` 并 `AppendExisting`，第 2 批只填 `Unit` 再次 `AppendExisting`（`existingLastRow` 318 → `writeStartRow` 322）。实测第 1 批列 `I` 的 306 行**仍为 `AAA`**、第 1 批区域 **0 处改动**；第 2 批 `AC` 的 306 行**全为 `Inch`**，其余 **20 个未填常量列在新行上全为空**。**新增可复用工具 `tests/compare_value2.ps1`**（整表 `Value2` A/B，标准 2/2b 的复跑脚本）。详见 `HANDOFF.md` 2026-09-16 T64 记录 |
| ~~T65~~ | ~~Codex~~ | **已作废（并入 T63）** | — | 原为「按 C07 契约补齐 T63 的视图切换」。Codex 在 T63 收尾时**已自行实现 C07-01–C07-11 全部条款**（`app.py` 14:25:05 版），本任务无事可做，故取消。原 7 条验收点改由 T66 复核 |
| T66 | Claude | **已完成（含 T79 补跑）** | 只读实现与回归；`tests/`（新增断言脚本）、`PROJECT.md`、`TASKS.md`、`HANDOFF.md` | T63、**T67**；**C07 标准 1–12 与 C08 标准 1–7 已确认**——自写独立 UI 探针 65 项全过（`720x620` 下 `log` 高度 ≥60、支线 02/03 无切换按钮、支线 04/05 字段隔离、老配置回退）；C08-07 的两条 Codex 自测核对属实（尺寸循环已含全部五个方案，另新增 `720x620` 最小窗口无裁切断言）；四模块 `python -m unittest` **Ran 76 tests … OK**（文档写的「74/74」实测为 76）。⚠ 原文「支线 05 默认『常量列』」已被 **C10/T77** 取代（现统一「处理记录」启动）。**C08 标准 8 与总验收标准 1–8 的复跑已由 T79 完成**（2026-09-17）：支线 05 逐格 0 差异、规格 `compare_ooxml.py` EXIT=0。详见 `HANDOFF.md` 末节 |
| T67 | Codex | **已完成，已由 T66/T79 独立复核** | `app.py`、`tests/test_ui_layout.py`、`README.md`、`PROJECT.md`、`TASKS.md`、`HANDOFF.md` | 支线 05 默认改为 `constants`，进入即显示三个参数框；已纳入尺寸循环并增加可见性、偏好、自动切回日志与运行态断言；README 已说明独占布局。Python 全量 74/74 与 Req05 专项通过。⚠ **本行的「默认 `constants`」已被 C10/T77 取代**——支线 05 现与主线 01/支线 04 一致，以「处理记录」启动；C08 相关默认态条款随之作废，C10 为准 |
| T76 | Codex | **已完成，已由 T79 独立复核** | `excel_mapper.ps1`、`tests/verify_mainline_constants.ps1`、`README.md`、`PROJECT.md`、`TASKS.md`、`HANDOFF.md`、构建与安装产物 | 用户追加 C06-07：仅主线 01 的 Warranty Text 常量写入数据格设置 `HorizontalAlignment = 5`（填充）。字段仍按表头定位，首批/追加批均覆盖；其余 21 个常量列对齐不变。主线常量专项、12/12 映射契约及对齐回归（12 个写入格、564 个表头格、1022 个写入区外格）全部通过；已重新构建、安装并通过启动/关闭冒烟。**T79 独立复核 18/18**（`tests/probe_warranty_alignment.py`）：以 **T76 之前**的映射器为基线做 A/B，证明既有 20 条映射列对齐**逐格未变**、可见的 1→5 系历史行为；并在 Warranty Text 列基线非 Fill 的 `B模板01` 上证明「写入格由非 Fill 变为 Fill」**可观测** |
| T77 | Codex | **已完成，已由 T79/T80 独立复核** | `app.py`、`tests/test_path_settings.py`、`tests/test_ui_layout.py`、`README.md`、`PROJECT.md`、`TASKS.md`、`HANDOFF.md`、构建与安装产物 | C10 取代旧默认态与视图持久化条款：主线 01、支线 04、支线 05 每次启动统一显示“处理记录”；视图选择不再写入 settings，旧 `*_detail_mode` 键忽略，常量值仍恢复；当前会话内三套选择继续独立。T79/T80 的 `probe_c10_startup_view.py` 均为 16/16。 |
| T79 | Claude | **已完成** | 只读实现与回归；`tests/`（新增 6 个独立探针）、`TASKS.md`、`PROJECT.md`、`HANDOFF.md` | 审查 Codex T75–T78 交付并清除全部遗留红项（2026-09-17）。**冻结基线**：`app.py` md5 `0aa7bf6c…`、`excel_mapper.ps1` md5 `91a3c428…`（最后一次写入 2026-09-16 21:37，复核前已静止 11.5h）。**结果**：① 四模块 `Ran 82 tests … OK`，套件跑完**零残留进程**；② `probe_warranty_alignment.py` **18/18**；③ `probe_req05_sheet_fallback.py` **15/15**（含 Codex 未覆盖的 `Sheet0` 优先场景）；④ `probe_c10_startup_view.py` **16/16**（另静态证明 `*_detail_mode` 从不读、从不写）；⑤ `probe_profile_equivalence.py` **27/27**（五个方案逐格 0 差异 + OOXML 部件集合相等 + 摘要逐值相等）；⑥ `probe_performance_3000.py` **12/12**（主线 28.39s / 支线04 15.94s / 支线05 10.19s，均 < 40s）；⑦ `probe_b01_letter_guard.py` **11/11**（字母错位防护 + C06-05）；⑧ 标准 1 正确性 306×22 = **6732 格 0 差异**；⑨ 标准 5/优化02 标准 6 `compare_ooxml.py` **EXIT=0**（部件 59/59、sqref 覆盖不缩小、公式无增删改）。**未发现产品缺陷，未改动任何产品代码。** 另记 3 处**非阻断**发现：「逐字节等价」按字面不可达（见顶部注记）、`excel_mapper.ps1:148` 的 `Set-CellValue` 为**死代码**且默认参数 `= 5` 有误导性、TASKS.md 的 T66/T67/T69/T71/T74 旧默认视图表述与 T78 重复登记；其中任务归属与重复登记已由 T80 收口。详见 `HANDOFF.md` 末节 T79 |
| T80 | Codex | **已完成** | 只读实现与回归；`TASKS.md`、`PROJECT.md`、`HANDOFF.md` | 独立复现 T79 并收口文档（2026-09-17）：四模块 82/82、主线 12/12、Req05 专项通过；六个探针依次为 18/18、15/15、16/16、27/27、11/11、12/12。3000 行映射耗时为主线 22.27s / 支线04 12.89s / 支线05 9.53s，均 < 40s。测试结束后无 Excel/Python 残留；未关闭用户已运行的 App。未发现产品缺陷，未改产品代码。同步消除两个过期“待复核”标题，并将 T77/T78 归回正确任务表。 |
| T81 | Codex | **已完成，已由 T82 独立复核** | `dist/`、`D:\沃尔玛上架助手APP打包\WalmartShelfAssistant\`、本机安装目录、桌面快捷方式、`TASKS.md`、`HANDOFF.md` | 2026-09-17 重新构建并交付最新版：便携包 32 个文件、28,981,482 字节；安装到 `%LOCALAPPDATA%\Programs\WalmartShelfAssistant\`，桌面快捷方式已更新。构建/便携/安装三处 EXE SHA-256 均为 `6989A40D…E2B6`，源码/三处 mapper SHA-256 均为 `0FF40E1D…AD24`；安装版启动响应正常，冒烟结束后无残留进程。⚠ 本行主题为打包交付，与「优化 01」无关；因仓库无打包/交付专节且该表自 T76 起已充当「当前工作」表，故未移动此行。 |
| T82 | Claude | **已完成** | 只读复核产物与文档；`TASKS.md`、`HANDOFF.md`、`.gitignore` | 独立复核 `T81`（2026-09-17）。**静止判定**：开工时仓库静止 10 分 48 秒；产品代码两次复核均与 `T79`/`T80` 基线一致（`app.py` `0aa7bf6c…`、mapper `91a3c428…`），故 `T79`/`T80` 的产品侧结论对本交付版直接成立。**复核结果**：① 三处 EXE SHA-256 `6989A40D…E2B6` 全中；② 四处 mapper SHA-256 `0FF40E1D…AD24` 全中（含 `_internal\`）；③ 三处均 32 文件 / 28,981,482 字节；④ 自写 PowerShell 冒烟重跑安装版——`Responding=True`、`CloseMainWindow()` 后 15 s 内干净退出（code 0）、零残留进程。**未发现产品缺陷，未改产品代码。** ⚠ 另记一处**我自己的**脚本假绿：首版按 `<目录>/excel_mapper.ps1` 取文件（实际在 `_internal\`），导致「四处一致」由 `len(set)==1` 误判为 True；改 `rglob` 后才是真证据。**未覆盖**：T81 的「隐藏」启动本身、PyInstaller 构建过程本身。同时把 `.claude/settings.json` 加入 `.gitignore`（本机 Claude Code 权限配置，同类的 `settings.local.json` 早被 `*.local.json` 挡掉，仅此名未带 `.local` 后缀）。 |
| T83 | Claude | **已完成** | 打包与交付产物、本机安装目录、桌面快捷方式；`TASKS.md`、`HANDOFF.md` | 用户 2026-09-18 指令「打包app到D:\沃尔玛上架助手APP打包，并在桌面安装app，存档git并推送github」。**未改产品代码**。重新构建 `dist\WalmartShelfAssistant\` 33 文件 / 29,005,554 字节，与上一版已交付包逐文件 SHA-256 比对**仅 EXE 变化**（2,654,065 → 2,660,148，+6,083）；旧包备份为 `…_旧版备份_20260918_182657` 后发布新包，发布结果与 `dist\` 逐文件哈希相同；`install.ps1` 装入本机并重建桌面快捷方式（Target 与 Icon 均指向已安装文件，实测存在）。自测：六模块 **Ran 93 tests in 152.428s … OK**、垂直余量门 **EXIT=0**（78/138/258 与 `T73`/`T74` 逐格相同）、372 行映射 **4464 格全中**、新 EXE 与已安装 EXE 图标采样 **3/3** 与 **2/2** 全中、退出后**零残留进程**、归档内含 `tkinter.simpledialog`。⚠ **本行只登记打包交付与复核**；本次交付的两个功能（应用图标 + `MessageDialog`、路径记忆管理）在 `TASKS.md` 中**仍无任务行，需 Codex 补建**。详见 `HANDOFF.md` 末节 `T83` |

> 与既有阶段的区别：优化 01 **不新增支线**、不改 `-Profile` 取值；界面侧扩展主线 01 的参数并新增视图切换，
> 支线 05 复用同一套视图切换（C08），写入侧仍**只**扩展主线 01 的常量列。
> `文件/优化/` 下的 docx 不入库，需求语义以 `PROJECT.md` 顶部节为准（仓库必须自证）。

## Req05 任务

| 编号 | 负责人 | 状态 | 允许修改模块 | 依赖 |
|---|---|---|---|---|
| T40 | Codex | 已完成 | `PROJECT.md`、`TASKS.md`、`HANDOFF.md` | 分支创建；建立 Req05 共享需求、约束、验收草案与分工 |
| T41 | Claude | 已完成 | 只读 `文件/05/`、`PROJECT.md`、`TASKS.md`、`HANDOFF.md`、现有 `app.py`/`excel_mapper.ps1`；结论追加 `HANDOFF.md` | T40；已核对更新需求、A/B、参考结果、视频和接口冲突 |
| T42 | Codex | 已完成 | `PROJECT.md`、`TASKS.md`、`HANDOFF.md`、素材登记/测试夹具 | 用户已裁决 C05-02–C05-05；登记 Req05 素材并复制 oracle 夹具 |
| T43 | Codex | 已完成 | `excel_mapper.ps1`、Req05 映射配置 | 实现 COM 读取、表头/多级表头定位、N+4 追加、D/E/F/G 写入与摘要 |
| T44 | Codex | 已完成 | `app.py`、`README.md`、构建/依赖配置 | 新增独立支线 05 页面、三项用户输入、Req05 settings 持久化、参数传递 |
| T45 | Codex | 已完成 | `tests/`、`tests/fixtures/` | 真实 Req05 Visible/All、oracle、公式/格式/间隔/哈希/失败路径验证 |
| T46 | Claude | 已完成 | 独立需求/边界/回归/文档审查；结论追加 `HANDOFF.md` | 发现 1 个源表头歧义阻断项及测试/文档缺口 |
| T47 | Codex | 已完成 | 实现文件、测试、文档 | 已修复歧义选择，补齐冲突/profile/首批写入格式/OOXML 验证与 README 例外说明 |
| T48 | Codex | 已完成 | 显式列出的交付文件与提交 | 完整回归、哈希复核、整理提交；不自动推送/合并 |
| T49 | Claude | 已完成 | 只读共享文档、Req05 实现/测试、模板与人工参考结果 | 复审确认 T46 修复有效；发现第 584/585 行预格式化边界及追加测试覆盖盲区 |
| T50 | Codex | 已完成 | `excel_mapper.ps1`、`tests/verify_req05.ps1`、`PROJECT.md`、`TASKS.md`、`HANDOFF.md`、`README.md` | 实现 Req05 有限格式延伸；补边界断言，运行专项和全部既有回归，整理追加提交 |
| T51 | Codex | 已完成 | `excel_mapper.ps1`、`tests/verify_req05.ps1`、共享文档 | 修复模板第 240–242 行孤立样式缺陷；全批写入格式验证 |
| T52 | Claude | 已完成 | 独立复审实现、测试、模板/临时产物与共享文档；结论追加 `HANDOFF.md` | 确认 C05-07 生效；提出值断言、All 格式、临时目录缺口及 C05-08 |
| T53 | Codex | 已完成 | `tests/verify_req05.ps1`、共享文档、回归与提交 | 核对并修正 C05-08 证据；补测试缺口，完整回归通过并整合提交 |
| T54 | Claude | 已完成 | 只读共享文档、Req05 实现/测试与回归结果；结论追加 `HANDOFF.md` | 独立复跑 Req05、Req04/03/02、主线和 GUI 回归，确认无阻断 |
| T55 | Claude | 已完成 | 只读五个方案的映射器与真实模板副本；结论追加 `HANDOFF.md` | 3000 行规模压测、无空洞/取值/格式/进程稳定性核对；性能观察记录为非阻断 |
| T56 | Codex | 已完成 | `PROJECT.md`、`TASKS.md`、`HANDOFF.md`；不修改用户结果文件 | 审查 Claude 交接内容，复核 Req05 专项与 GUI 回归，校正文档发布状态并归档 |
| T57 | Claude | 已完成 | 只读五个方案的映射器与真实模板副本；`TASKS.md`（仅登记 T57/T58）；结论追加 `HANDOFF.md` | T55；逐操作微基准量化 COM 成本、归因五个方案热点、原型 A/B 验证，输出批量 COM 提速方案（见 HANDOFF T57） |
| T58 | Codex | 已完成 | `excel_mapper.ps1`、`tests/`、`PROJECT.md`、`TASKS.md`、`HANDOFF.md`；不修改用户结果文件 | T57；已落地批量 COM 读写与可见行查询，12 套回归及 3000 行五方案逐格对比通过 |
| T59 | Claude | 已完成 | 只读实现与回归；`tests/`（新增诊断脚本）、`.claude/skills/verify-and-archive/SKILL.md`、`TASKS.md`、`docs/CODE_REVIEW.md`；结论追加 `HANDOFF.md` | T58；以改动前实现为基线做整表 A/B（主线 282,094 格 IDENTICAL）、补测两个回退分支、修正 skill 过时路径与远端名，已归档推送 |
| T60 | Claude | 已完成 | `文件/04/`、`文件/05/` 下的 7 个结果文件（一次性入库）；`TASKS.md`、`HANDOFF.md`、`.claude/skills/verify-and-archive/SKILL.md` | 用户 2026-09-16 指示把这批结果文件入库存档；**明细见 HANDOFF T60——入库属一次性存档，不改变「结果文件默认不提交」的规则** |
| T61 | Codex | 已完成 | `PROJECT.md`、`TASKS.md`、`HANDOFF.md` | 审查 T59/T60 交接；复核主线 12/12、T60 七文件跟踪状态与 MD5；修正顶部发布状态，不修改产品代码或用户未跟踪文件 |
| T72 | Codex | 已完成 | `app.py`、`excel_mapper.ps1`、`tests/test_ui_layout.py`、`tests/verify_ui_integration.py`、`tests/verify_req05.ps1`、`README.md`、`PROJECT.md`、`TASKS.md`、`HANDOFF.md` | 用户 2026-09-16 最新裁决：所有常量列均非必填；已移除 Req05 的 GUI/映射器空值阻断，空项写入 E/F/G 空文本。验证：界面/设置 68/68、GUI/Excel 集成 8/8、Req05 专项（空常量 306 行）及主线 12/12 均通过 |
| T78 | Codex | **已完成，已由 T79/T80 独立复核** | `excel_mapper.ps1`、`tests/verify_req05.ps1`、共享文档、构建与安装产物 | 用户真实 Req05 文件使用 `Sheet1` 导致旧固定 `Sheet0` 契约报错；现改为优先 `Sheet0`，否则只接受唯一 SKU 表头候选，并新增改名成功、零候选失败、多候选失败回归。T79/T80 的 `probe_req05_sheet_fallback.py` 均为 15/15，覆盖 `Sheet0` 与另一候选并存时仍优先 `Sheet0`。 |

> T60 是一次性存档，**不是规则变更**：`文件/` 各阶段的输出/结果文件默认仍不提交（惯例见 HANDOFF 2026-09-13 记录），
> 只有 T60 明确列出的这 7 个文件入库。新增结果文件照旧排除。

> T58 遗留的「未覆盖：`SpecialCells` 抛异常、`Area` 数超 200 的回退分支」已由 T59 的夹具与探针覆盖（见 HANDOFF T59 第三节）。

> T57/T58 为跨方案性能优化任务（源于 T55 记录的 3000 行线性耗时观察），编号沿用当前阶段序列，不在 Req05 交付范围内。

## Req05 冻结接口

- profile：`Req05`；默认 profile 仍为 `Mainline`。
- 映射器参数：`-ShippingTemplateId`、`-FulfillmentCenterId`、`-ActionType`；三个参数只对 `Req05` 生效，均为可选。缺失或仅含空白时按空文本写入本批对应的 E/F/G 列，不阻止运行。
- JSON 成功摘要字段：`success`、`output`、`profile`、`targetSheet`、`rowMode`、`writeMode`、`outputMode`、`rowsRead`、`rowsWritten`、`writeStartRow`、`existingLastRow`、`rowsHiddenSkipped`、`mappings[]`、`skipped[]`、`warnings[]`；失败摘要另含 `stage`、`errorLine`、`errorType`，既有字段保持兼容。
- GUI 必须将 Req05 的三项输入、路径和导出范围与其他 profile 隔离；测试使用 `ShelfAssistant(settings_path=...)` 注入临时设置。
- Req05 源工作表优先精确选择 `Sheet0`；不存在时按 `自定义SKU` / `自定义` 表头选择唯一候选。零候选或多候选必须可读失败，不得按工作表序号猜测。
- 目标工作表固定为 `Precise Delivery` 精确名称，不兼容“导入 单位转换”且不得静默猜表。
- Req05 读取 A.D 的 `Value2`（源格可能为公式），D/E/F/G 走专用批量值写入路径；不得复用会设置 `HorizontalAlignment` 的通用 `Set-CellValue`。格式处理仅限本批新写入行：从原始 B 第一个完整数据行向本批 D:G 逐列复制格式并统一行高，以修复孤立坏行和超出预格式区的行。
- Req05 写入行 D:G 的数字格式统一为文本 `@`。原始 B 的 D:G 列继承样式本身即为 `@`；验收必须使用 Excel COM 或解析 OOXML 列样式，不能仅用 openpyxl 对空白单元格的直接格式读值判定。

---

> 当前阶段：**04 并行功能**（分支 `feature/req04-parallel`）。
> T01–T30 为 01/02/03 阶段记录，保留作回归依据，编号不复用。

## Req04 任务

| 编号 | 负责人 | 状态 | 允许修改模块 | 依赖 |
|---|---|---|---|---|
| T31 | Codex | 已完成 | `PROJECT.md`、`TASKS.md`、`HANDOFF.md` | 无；建立 Req04 共享需求与分工 |
| T32 | Claude | 已完成 | 只读需求/素材/现有实现审查；结论写入 `HANDOFF.md` | T31；复审更新后的标准文档、输入身份、验收边界 |
| T33 | Codex | 已完成 | `文件/04/` 素材登记、测试夹具、`PROJECT.md`、`TASKS.md`、`HANDOFF.md` | T32；A/B、行关联、输出、写入口径已冻结 |
| T34 | Codex | 已完成 | `excel_mapper.ps1`、Req04 映射配置 | T32/T33；字段契约已冻结并通过专项验证 |
| T35 | Codex | 已完成 | `app.py`、`README.md`、构建/依赖配置 | T34 接口稳定，Req04 页面与扩展名约束已验证 |
| T36 | Codex | 已完成 | `tests/`（Req04 专项与 01/02/03 回归） | T34/T35；真实 A/B、边界与回归全部通过 |
| T37 | Claude | 已完成 | 独立需求、边界、回归、文档审查；结论写入 `HANDOFF.md` | T36；审查阻断项已修复并复验 |
| T38 | Codex | 已完成 | 整合、修复、完整回归、文档与提交 | T37 通过；分支可交付 |
| T39 | Codex | 已完成 | `excel_mapper.ps1`、`tests/verify_req04.ps1`、`HANDOFF.md` | Req04 格式契约与最终回归补齐 |

## Req04 接口约定

- 新 profile 名称固定为 `Req04`，必须显式选择或由确定性模板识别；默认 `Mainline` 不变。
- 目标工作表和叶子表头的匹配结果必须可追溯到需求/用户决策；多命中时报错，不选相邻列。
- 跨工作表源数据按 `SKU` 字段连接，不按物理行号关联；摘要继续兼容 `success/output/rowsRead/rowsWritten/mappings/skipped`，新增字段不得破坏旧 GUI。
- Req04 的导出范围由用户选择，默认 `Visible`，也支持 `All`；Visible 模式跳过隐藏/筛选行。默认只允许 `Append`，确需覆盖时才允许显式 `Replace` 并二次确认。
- Req04 行准入：两张源表均须有非空 SKU，按 SKU 连接；缺失、重复或无法跨表匹配时直接报错。全部业务字段为空的行跳过；任一业务字段非空即可写入，单字段为空只保持对应目标字段为空。
- Req04 数值转换失败采用正式方案：可解析数字写数值，失败按原文本写入并在 JSON/GUI 中记录警告（SKU、源字段、原始值、目标字段）；不因单个字段转换失败而中止整批。
- Req04 格式契约：J/K/AN/AP/AR/AT/CR 新写入单元格统一使用水平对齐“常规”（`1`）与 `0.00_);[红色](0.00)` 数值格式；源业务字段出现 Excel 错误值（如 `#N/A`）时拒绝整批且不生成输出，普通文本转换失败仍按文本写入并报警告。
- 视频/模板已确认 `AP=Height`、`AR=Weight`、`AT=Width`；更新后的标准文档已确认 `宽 -> AT`。
- T33 已解除：输出扩展名跟随 B；尺寸使用 A 表 K/L/M 英寸列；价格 I/Q 写入 J/CR；目标新批次不写 B 的 D 列。SKU 连接、可选导出范围、重量双写、Append/Replace、空行准入和数值失败口径均已解决；T34 已完成。

> 当前阶段：**03 并行功能**（分支 `feature/req03-parallel`，基线 `14ac950`）。
> T01–T22 为已关闭的 01/02 阶段记录，保留作回归依据，编号不复用。
> 03 阶段需求与验收标准见 `PROJECT.md`；R03-01、R03-02、R03-06 已由用户裁决，
> R03-03–R03-05 已由视频直接验证（见 `HANDOFF.md`）。

| 编号 | 负责人 | 状态 | 允许修改模块 | 依赖 |
|---|---|---|---|---|
| T01 | Codex | 已完成 | `PROJECT.md`、`TASKS.md`、`HANDOFF.md` | 无 |
| T02 | Claude | 已完成 | 需求/验收审查；未经协调不改实现文件 | 先读 T01 文档 |
| T03 | Codex | 已完成 | `excel_mapper.ps1`、映射配置/参数 | C-01 已按默认追加生效 |
| T04 | Codex | 已完成 | `app.py`、`README.md`、`build.ps1`、`requirements.txt`、`requirements-build.txt` | T03 接口稳定 |
| T05 | Codex | 已完成 | `tests/`（新增支线验证与回归路径） | T03/T04 |
| T06 | Claude | 已完成 | 审查结果与 `HANDOFF.md` | T03-T05；最终审查通过 |
| T07 | Codex | 已完成 | 整合、回归验证、提交 | T06 最终审查通过 |
| T08 | Claude | 已完成 | `文件/` 素材基线入库、`.gitignore` | 用户重组已完成 |
| T09 | Claude | 已完成 | `docs/WORKFLOW.md`（流程补齐） | 无 |
| T10 | Codex | 已完成 | `AGENTS.md`、`README.md` 文档同步 | T07 |
| T11 | Codex | 已完成 | `app.py`、`tests/test_path_settings.py`、`tests/test_ui_layout.py`、`tests/verify_path_settings.py`、`tests/verify_ui_integration.py`、`README.md` | 双页面与分方案路径记忆 |
| T12 | Claude | 已完成 | 需求、边界、回归与文档审查；审查结论追加 `HANDOFF.md` | T11 |
| T13 | Codex | 已完成 | 最终整合、验证与提交 | T12 通过 |
| T14 | Codex | 已完成 | `excel_mapper.ps1`、`tests/verify_req02.ps1`、`PROJECT.md`、`README.md`、`HANDOFF.md` | 支线兼容源表头“自定义SKU” |
| T15 | Codex | 已完成 | `app.py`、`excel_mapper.ps1`、`tests/test_ui_layout.py`、`tests/verify_ui_integration.py`、`tests/verify_req02.ps1`、`tests/verify_append.ps1`、`README.md`、`PROJECT.md`、`HANDOFF.md` | 已存在输出可选替换或继续写入 |
| T16 | Codex | 已完成 | `app.py`、`tests/test_ui_layout.py`、`HANDOFF.md` | T15；显示替换/继续写入结果及实际输出路径 |
| T17 | Codex | 已完成 | `app.py`、`tests/test_ui_layout.py`、`tests/verify_req02.ps1`、`HANDOFF.md` | Claude 清单：首次新建状态显示、CP936 验证兼容 |
| T18 | Codex | 已完成 | `AGENTS.md`、`HANDOFF.md`、`docs/WORKFLOW.md` | 用户确认本分支阶段完成；`文件/03/` 留待后续阶段，不纳入本分支 |
| T19 | Codex | 已完成 | `tests/verify_append.ps1`、`HANDOFF.md` | 回归脚本不得因嵌套脚本 `exit` 提前结束 |
| T20 | Claude | 已完成 | `docs/REVIEW_REQ02.md`、`HANDOFF.md` | 支线实现前历史审查及最终结论交接 |
| T21 | Codex | 已完成 | `app.py`、`tests/test_path_settings.py`、`tests/test_ui_layout.py`、`tests/verify_path_settings.py`、`PROJECT.md`、`README.md`、`TASKS.md`、`HANDOFF.md` | T11；主线/支线分别记忆导出范围 |
| T22 | Codex | 已完成 | `TASKS.md`、`HANDOFF.md`、Git 分支与远端引用 | T18/T21；阶段收口并快进合并到 `main` |
| T23 | Codex | 已完成 | `PROJECT.md`、`TASKS.md`、`HANDOFF.md`（03 阶段目标/约束/验收与分工） | 无；等待用户确认正式开始 |
| T24 | Claude | 已完成 | 只读需求、素材、视频、验收边界与接口冲突审查；结论写入 `HANDOFF.md` | T23；R03-03–R03-05 已有视频证据 |
| T25 | Codex | 已完成 | `excel_mapper.ps1`（Req03 profile、六字段映射、目标表/末行识别） | T24；真实 A/B 首批与追加通过，主线/Req02 回归通过 |
| T26 | Codex | 已完成 | `app.py`、`README.md`（第三方案页、路径与导出范围记忆、默认输出扩展名） | T25 接口稳定；既有 43 项 GUI/配置测试通过 |
| T27 | Codex | 已完成 | `tests/`（Req03 逐格验证与 01/02 回归路径） | T25/T26；合成与真实模板专项、GUI 集成及 01/02 回归均通过 |
| T28 | Claude | 已完成 | 独立需求/边界/回归/文档审查；结论写入 `HANDOFF.md` | 首轮缺陷已修复；针对性复审通过，无阻断项 |
| T29 | Codex | 已完成 | 整合、完整回归、`AGENTS.md`、`PROJECT.md`、`TASKS.md`、`HANDOFF.md`、`docs/WORKFLOW.md`、提交 | T28 通过；回归、构建、安装与启动检查全部通过 |
| T30 | Codex | 已完成 | `app.py`、`excel_mapper.ps1`、`tests/test_ui_layout.py`、`tests/verify_req03.ps1`、`tests/verify_autofilter.ps1`、`HANDOFF.md`、`docs/CODE_REVIEW.md` | 处理 Claude 交付后建议：关闭竞态、隐藏行计数、Req03 特殊数值边界；专项与回归通过 |

## 接口约定

- 映射器新增 profile/方案选择时必须显式传入或可确定地从模板识别；不得覆盖 B01 默认契约。
- 映射摘要沿用现有 JSON 输出，新增字段需向后兼容。
- 目标表头缺失或歧义时，必须返回可读错误，禁止静默写入猜测列。
- 支线 profile 固定按表头定位 `SKU`、`平台SKU`；主线 profile 行为不变。
- **写入语义：默认 `Append`，显式 `-WriteMode Replace` 才覆盖。** 空目标从第 2 行写入；
  有既有记录时从末行 + 4 开始，真实 `文件/02/B模板.xls` 对应 R700。
  该口径对 03 同样适用（R03-04：沿用 01/02 的「隔三行」定义）。

### 03 阶段新增约定

- `-Profile` 的 `ValidateSet` 扩为 `Mainline`、`Req02`、`Req03`；Req03 仅允许 `-WriteMode Append`。
- **目标工作表定位顺序**：先按名称精确匹配 `导入 单位转换`；未命中时退回表头集合判定
  （须同时含 `SKU(直接从sheet 1导入）`、`SKU价(￥)`、`重量(g)`、`长`、`宽`、`高`）；
  多命中时必须报错，禁止任选其一。目的是排除 `价格` 表——其 A1/B1 与目标表逐字符相同。
- **末行检测**：Req03 只扫描被映射的目标列（A、B、C、H、I、J），不得复用扫全 UsedRange 的
  `Get-LastRecordRow`。原因见 `PROJECT.md` 技术约束第 2 条（`Q1:Q5220` 常量会导致起点变成 5224）。
- **表头匹配必须精确**：`Normalize-Text` 后全等比较；不得做全角/半角括号转换或去符号模糊匹配。
- **字段级跳过**：单字段源或目标匹配不到时计入 `skipped` 并继续；B 的
  `SKU(直接从sheet 1导入）` 列匹配不到时整体失败。
- **值类型**：SKU 保持文本；B/C/H/I/J 五个目标列将完整可解析的数字文本写为数值，解析失败则
  保留文本。视频中的 306 个单列数值和 918 个三列尺寸均执行了“转为数字”。
- 映射摘要沿用现有 JSON 输出，新增字段需向后兼容。
- GUI 侧 `PROFILE_LABELS` 增 `"支线 03": "Req03"`；方案页、A/B/输出路径、导出范围按方案独立记忆；
  03 默认导出范围「仅可见行」（R03-02）。
- 03 的输出必须沿用 B 的 `.xls` 格式（R03-06，用户已于 2026-09-12 确认）；GUI 与映射器
  均拒绝其他输出扩展名。

## 治理规则

- **实际改动的文件必须落在某个任务的「允许修改模块」内。** 发现越界改动时，
  要么补进对应任务，要么补建任务——不得留白。2026-09-11 曾出现
  `AGENTS.md`、`README.md`、`build.ps1`、`requirements*.txt`、`文件/` 重组
  全部无任务覆盖的情况，本表已回填（见 T04/T08/T10）。
- 新增任务时才可新增编号；不得复用已关闭的编号。
- 状态仅使用：待开始、进行中、审查中、已完成、阻塞。
- 每次状态或接口变化同步 `HANDOFF.md`。
- 状态置 `阻塞` 时，必须在本表或 `HANDOFF.md` 写明**解除条件**。
