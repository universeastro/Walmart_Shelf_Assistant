# 全项目质量审查与缺陷修复报告（2026-12-17）

> 范围：`app.py`（5100 行）、`excel_mapper.ps1`（1881 行）、`excel_ean.ps1`（605 行）
> 与 `tests/` 全部用例/脚本。
> 方法：静态检查 → 逐段代码审查 → 行为探针实证 → 修复 → 逻辑链核对 →
> 全链路回归（单元 + 13 套 Excel COM 黑箱 + 界面集成 + 真实主循环 + 视觉核验 + 安装版）。

## 1. 结论

**当前代码库处于可交付状态。** 本轮发现并修复 2 处真实缺陷（状态丢失 1 处、拖放路由错误 1 处），
另同步了 1 处与契约不一致的 README 表述；未发现新的阻断性问题。修复后：

- 全量 unittest **195/195 通过**（164.0 s；192 例基线 + 3 例新回归）
- `ruff check .` **All checks passed**；`ps_static_check.ps1` **0 findings / 0 parseFailures**
- 13 个真实 Excel COM 黑箱脚本 **全部 exit 0**（共 816.3 s），全程 **Excel 崩溃事件 0**，结束后 `EXCEL.EXE=0`
- 界面真实集成 8/8、真实主循环 PASS、路径设置 9/9、完成弹窗冒烟 PASS、UI 探针 38/38、便携性 17/17
- 安装版图标核验 2 轮 PASS（198/200 个窗口图标采样一致）、冒烟启动/关闭正常、无 Excel 残留

## 2. 修复项

### D1 组合页（合并页 / 一键生成页）成功后的「上次输出」切页即丢（中）

**根因**：`_finish_parallel()` 只把合并页**各子任务**的成功输出写入 `last_output`，
没有写回组合页自身标签的 `_profile_last_outputs[组合页标签]`；`_run_parallel_mapping()` /
`_run_triple_mapping()` 开跑时也只清子任务标签。而 `_show_profile_page()` 切回某页时用
`_profile_last_outputs[label]` 覆盖 `last_output` 并据它启用/禁用「打开输出位置」按钮。
因此合并页或一键生成页跑完后，只要切到别的页面再切回来，`last_output` 变回 `None`，
按钮变灰——与上一轮 D2（双击输出框后切页丢失）是同一类状态缺陷。

**复现（修复前探针实测）**：
- 合并页两任务成功后切到「自定义SKU」再切回：`last_output` 为 `None`（期望输出文件路径），
  `open_output_button.state()` 含 `disabled`。
- 一键生成三任务（含链任务）成功后切到「商品基础数据」再切回：同样 `None` / `disabled`。

**修法**：
- `_run_parallel_mapping()` / `_run_triple_mapping()` 开跑清状态时同步清空
  `_profile_last_outputs[self._active_profile_label]`。
- `_finish_parallel()` 在结算完成后，若当前页是 `COMBO_LABEL` / `TRIPLE_LABEL`，把
  `self.last_output` 写回 `_profile_last_outputs[当前页标签]`。

**回归**：
- `tests/test_parallel_fill.py::test_combo_last_output_survives_page_trip`
- `tests/test_triple_page.py::test_triple_last_output_survives_page_trip`

### D2 链页 / 一键生成页拖入模板文件被错误建议「切换方案」并覆盖别的方案路径（中）

**根因**：`_handle_drop_paths()` 对 `kind == "target"` 几乎一律调用
`_resolve_target_profile(path, profile_label)`，只有「合并页 + 自定义SKU/物流数据」被豁免。
链页和一键生成页是多任务共用配置，其行绑定的变量分别复用其他方案的变量；拖入文件后
`_resolve_target_profile` 会按文件名猜归属，弹窗询问后切页，并把**被猜测方案**的
target 变量改成拖入路径——既把用户带离当前页，又写坏了另一个方案的路径。

**复现（修复前探针实测）**：
- 链页 D 行拖入 `\04\B模板.xlsx`（`variable=chain_template, kind="target"`）：
  弹出「切换方案：该目标文件看起来属于“上传价格数据”…」；确认后当前页变为「上传价格数据」，
  且「上传价格数据」的 B 路径被覆盖成 `…\04\B模板.xlsx`，链页 D 行原值反而没变。
- 一键生成页同理：其复用方案变量的拖放入口在文件名匹配时都会触发切页。

**修法**：将「切换方案」建议限定为**单方案页**（`self._active_profile_label in PROFILE_LABELS`）；
组合页 / 链页 / 一键生成页拖入任何行都只写回该行绑定的变量。派生输出仍由变量的
`_source_changed` / `_target_changed` / `_combo_source_changed` 等既有 trace 与同步链更新，
单方案页行为完全不变。

**回归**：
- `tests/test_chain_flow.py::test_drop_on_chain_template_row_stays_on_chain_page`
  （断言不弹「切换方案」、不弹警告、不切页、D 行变量写入、上传价格数据 target 不变）

### 文档同步

- `README.md` 3 处仍写 C43 之前的「与文件 B/D 同名」命名规则，与 `PROJECT.md` C37/C43
  的 `<模板主名>_已填充<扩展名>` 冲突：已改为当前规则，并补上幂等与手填名冲突校验说明。

## 3. 逻辑链梳理（GUI 调度 → 映射器 → EAN）

| 环节 | 审查要点 | 结论 |
|---|---|---|
| 单方案调度 `_run_mapping` | 校验 → 锁定控件 → 子进程参数 → 完成后写 `_profile_last_outputs` / `last_output` | 一致；三处入口（单方案、合并、链/一键生成）均正常 |
| 合并页 `_run_parallel_mapping` / `_finish_parallel` | 共用 A 同步、两个任务输出互斥、失败结算、`_profile_last_outputs` | D1 修复后一致；失败分支不写输出、按钮不误亮 |
| 链页 `_finish_chain` / `_finish_chain_job` | 四步产物、`CHAIN_LABEL` 的 `last_output` 与 `_profile_last_outputs`、EAN 不足分支 | 一致（T130 后已同时写两处） |
| 一键生成 `_run_triple_mapping` / `_finish_parallel` | 三任务并行、① 链任务与 ②③ 互斥、共用 A 同步 | D1 修复后一致 |
| 拖放路由 `_handle_drop_paths` | 扩展名约束、输出跟随模板扩展名、切换方案建议、trace 派生更新 | D2 修复后一致；组合页/链页/一键生成页不再切页或写错路径 |
| 路径记忆 `_commit_path_memories` | 切换记忆时重置所有 `_profile_last_outputs`、输出不落记忆 | 一致 |
| 输出命名 C43/C42/C37 | `filled_output_name` 幂等、`legacy_output_path` 兼容老配置、`_source_changed(force)` 与 `_target_changed` 只跟随派生值 | 一致；README 已同步 |
| `excel_mapper.ps1` | 五 profile（Mainline/Req02/Req03/Req04/Req05）表头定位、Visible/All、Replace/Append、公式保护、原文件哈希 | 黑箱 13 套全过；静态 0 发现 |
| `excel_mapper.ps1` COM 退出 | 释放引用 → `Quit` → GC 的顺序 | 13 套脚本期间 0 崩溃、0 残留 |
| `excel_ean.ps1`（第④步） | 只写本批新增行 Product ID、EAN 不足拒绝、红→黄→蓝填充与回滚、历史隔离、合并单元格拒绝 | 黑箱 `verify_ean` 全过；`Stop-ExcelApplication` 后 0 崩溃 |

**审查中确认不是缺陷的疑点**：
- 组合 / 链 / 一键生成页的拖放后输出默认值更新依赖变量 trace（`_target_changed` 等），
  不是 `_handle_drop_paths` 末尾的 `_set_default_output` 单点驱动；去掉切换方案后仍正确更新。
- 组合页拖入 A 后的 ② 共用 A 同步由 `_combo_source_changed` trace 完成，不依赖浏览按钮路径。
- 一键生成 ③ 物流数据输出扩展名在拖放/浏览时不即时拦截，但 `_collect_parallel_job` 开跑前
  强制校验 `.xlsx`；属既有交互设计，不产生错误输出（列为可选改进，非缺陷）。

## 4. 测试结果

### 4.1 静态与全量单元

| 项 | 结果 | 备注 |
|---|---|---|
| `ruff check .` | ✅ All checks passed | F/B/E9 规则集 |
| `tests/ps_static_check.ps1 excel_mapper.ps1,excel_ean.ps1` | ✅ 0 findings / 0 parseFailures | 2 文件、28 + 10 函数 |
| `python -m unittest discover -s tests -p "test_*.py"` | ✅ **195/195 OK** | 164.0 s；新增 3 条回归用例 |
| 新增 3 条回归用例 | ✅ 3/3 OK | 2.7 s |

### 4.2 黑箱功能验证（真实 Excel COM，13 个脚本串行，共 13 分 36 秒）

| 脚本 | 结果 | 耗时 | 关键断言 |
|---|---|---|---|
| `verify_mainline_constants.ps1` | ✅ exit 0 | 30.4 s | 22 列常量（5 数值 17 文本）、保修对齐、追加、去重表头、OOXML、原哈希 |
| `verify_multirow.ps1 -Rows 372` | ✅ exit 0 | 30.2 s | 12 映射 4464 格逐格比对 |
| `verify_req02.ps1` | ✅ exit 0 | 49.8 s | Visible/All、Replace/AppendExisting、公式保留、原哈希 |
| `verify_req03.ps1` | ✅ exit 0 | 59.8 s | 拒绝 Replace/非 .xls/合并单元格/歧义表头/数值转换边界 |
| `verify_req03_real.ps1` | ✅ exit 0 | 17.5 s | 真实模板 306 行、1836 格、数值类型、保护内容、原哈希 |
| `verify_req04.ps1` | ✅ exit 0 | 159.5 s | 306/305 行、`firstStart=10`、`appendStart=316`、6 负例 |
| `verify_req04_constants.ps1` | ✅ exit 0 | 56.6 s | AO/AQ/AS/AU 常量、保护列、部分填写、追加起点 |
| `verify_req05.ps1` | ✅ exit 0 | 115.8 s | 306/372 双范围、常量、重命名/歧义表、1224 格、隔离、原哈希 |
| `verify_alignment.ps1` | ✅ exit 0 | 12.1 s | 1022 格对齐：Color 左对齐、其余填充对齐、未写入区不动 |
| `verify_append.ps1` | ✅ exit 0 | 40.8 s | 追加位置、Visible/All、旧数据保留、模板哈希、公式保护 |
| `verify_autofilter.ps1` | ✅ exit 0 | 8.2 s | 自动筛选隐藏行跳过、唯一可见行正确落位 |
| `verify_ean.ps1` | ✅ exit 0 | 85.2 s | Product ID、消耗文件 C、富余顺序、不足/已占用拒绝、历史隔离、红黄蓝轮换 |
| `blackbox_boundary.ps1` | ✅ exit 0 | 124.7 s | **45/45** 参数边界、文件身份、数据边界、模式矩阵、常量、幂等 |

- 全程监控 `Application` 日志 Id=1000（消息匹配 `EXCEL`）：**0 条**；
- 每个脚本退出后等待 Excel 优雅关闭，`excelLeft=0` 全部成立；结束时 `EXCEL.EXE=0`。

### 4.3 GUI / 集成 / 其他

| 项 | 结果 | 耗时 | 备注 |
|---|---|---|---|
| `python -m unittest tests.verify_ui_integration -v` | ✅ 8/8 OK | 38.4 s | 真起 PowerShell + Excel；结束 `EXCEL.EXE=0` |
| `python tests/e2e_t101_floating_windows.py` | ✅ PASS | 6.8 s | 真实 mainloop 并行两任务；`EXCEL.EXE=0` |
| `python tests/verify_path_settings.py` | ✅ 9/9 OK | 4.9 s | 路径持久化边界、UTF-8 落盘、损坏配置不删 |
| `python tests/smoke_completion_dialog.py` | ✅ PASS | — | 完成弹窗展示/居中/关闭/不泄漏绑定 |
| `python tests/probe_ui_tier_a.py` | ✅ 38/38 | — | UI 功能/布局探针 |
| `python tests/portability_check.py` | ✅ 17/17 | — | 打包清单、路径解析、脚本独立性 |

GUI 集成 / 真实主循环期间同样无 Excel 崩溃事件，结束后无残留进程。

## 5. 视觉核验

以 1180×840 可见窗口截取全部 8 个页面（顶部 + 页面可滚动区域底部）与完成弹窗（`page_0`–`page_7`、
`completion_dialog`），逐张检查：

- 顶部方案下拉与「路径记忆管理」下拉对齐、无截断；8 个页面的方案标题与输入行左对齐一致。
- 所有页面的「文件 A / 文件 B（或各方案模板）/ 输出文件」行宽、间距一致，无控件重叠或文字截断；
  缺项橙框仅出现在未填写的路径行。
- 「一键生成」「上架全流程」「自定义SKU/物流数据」长页面的右侧滚动条正常，滚到底后页脚按钮
  （常量列 / 处理记录 / 开始填充 / 打开输出位置）完整可见且不被输入行遮挡。
- 合并页「物流数据 常量列」折叠按钮位于区块标题右侧、与「浏览…」列齐平；
  一键生成页底部计数条「商品基础数据 已填 0/22 · 上传价格数据 已填 0/4 · 物流数据 已填 0/3」完整。
- 完成弹窗 240×172：三行提示文本完整换行，确定按钮可见、无黑框溢出。
- 未发现布局异常、遮挡或乱码。

## 6. 打包与安装验证（22:34–22:36）

- `build.ps1` → exe **2,780,412 B** / 22:34:25 /
  SHA256 `7D91E1E73530DBF9C0A04DF921C0F9CB856BE4CCB44875058712FC42C5129EA8`。
- `install.ps1` 覆盖安装到 `%LOCALAPPDATA%\Programs\WalmartShelfAssistant\`；
  dist 与安装目录 exe SHA256 一致；安装目录 `_internal\excel_mapper.ps1`、`excel_ean.ps1`
  与源码 SHA256 一致。
- 图标核验 `tests/verify_app_icons.py`：2 轮 PASS（198 / 200 个采样与随包 ICO 一致）。
- 安装版冒烟（隔离 `LOCALAPPDATA` 临时目录，不读写用户设置）：
  PID 21888、41.6 MB、标题「沃尔玛上架助手」；`CloseMainWindow` 后 0.3 s 内退出、exit code 0；
  助手与 `EXCEL.EXE` 残留均 0；临时目录未生成任何设置文件。

## 7. 遗留观察（非阻断，未在本轮修改）

1. 若干 `.resolve()`（`_finish_chain` 成功/失败分支、`_collect_triple_chain_job`、
   `_triple_cross_checks`）仍未包 `try/except (OSError, ValueError)`。这些路径在进入前已通过
   存在性/合法性校验，正常输入下不会触发；极端异常文件名可能抛出未捕获异常。
   与 2026-12-11 报告「遗留观察 2」相同，保持记录。
2. 一键生成页 ②③ 的输出扩展名不做拖放/浏览即时拦截，而在开跑前校验统一拦截；
   不影响产物正确性，属既有交互取舍。
3. 输入框用橙色边框提示缺项是设计约定，视觉核验时各页空路径行均按预期显示。
