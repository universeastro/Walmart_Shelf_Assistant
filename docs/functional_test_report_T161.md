# 功能测试报告（T161 / C45 之后）

日期：2026-12-17 20:35–20:58
对象：取消应用侧 Excel 清扫后的源码与已安装版（exe 2,780,342 B，SHA256 `7DC01231…FF46`）
目标：各映射方案 + 通用写入/追加/EAN/边界黑箱 + GUI 集成 + 真实主循环，确认功能无回归且填充结束后无 Excel 残留。

## 结论

**全部通过，无失败。** 13 个黑箱功能验证脚本全部 exit 0；GUI 真实集成、端到端、路径设置、完成弹窗、UI 探针与全量 unittest 全部通过。纯映射与 GUI 流程结束后 `EXCEL.EXE` 计数 0、无崩溃事件；仅黑箱验证脚本自身直接操作 Excel COM 时出现 Excel 崩溃（属测试脚本侧现象，见「附注」）。

## 一、黑箱功能验证（真实 Excel COM，13 个脚本串行，共 16 分 33 秒）

| 脚本 | 结果 | 耗时 | 关键断言 |
|---|---|---|---|
| `verify_mainline_constants.ps1` | ✅ exit 0 | 59.0s | 22 列常量（5 数值 17 文本）、保修对齐、追加、去重表头、OOXML、原哈希 |
| `verify_multirow.ps1 -Rows 372` | ✅ exit 0 | 55.6s | 12 映射 4464 格逐格比对 |
| `verify_req02.ps1` | ✅ exit 0 | 69.9s | Visible/All、Replace/AppendExisting、公式保留、原哈希 |
| `verify_req03.ps1` | ✅ exit 0 | 69.9s | 拒绝 Replace/非 .xls/合并单元格/歧义表头/数值转换边界 |
| `verify_req03_real.ps1` | ✅ exit 0 | 16.1s | 真实模板 306 行、1836 格、数值类型、保护内容、原哈希 |
| `verify_req04.ps1` | ✅ exit 0 | 188.2s | 306 真实行/305 可见行、`firstStart=10`、`appendStart=316`（+1 紧贴）、6 负例、重排连接 |
| `verify_req04_constants.ps1` | ✅ exit 0 | 76.1s | AO/AQ/AS/AU 四列常量、保护列、部分填写、追加起点 |
| `verify_req05.ps1` | ✅ exit 0 | 137.3s | 306/372 双范围、常量、重命名/歧义表、1224 格、隔离、原哈希 |
| `verify_alignment.ps1` | ✅ exit 0 | 12.9s | 1022 格对齐：Color 左对齐、其余填充对齐、未写入区不动 |
| `verify_append.ps1` | ✅ exit 0 | 51.7s | 追加位置（紧贴末行）、Visible/All、旧数据保留、模板哈希、公式保护 |
| `verify_autofilter.ps1` | ✅ exit 0 | 11.2s | 自动筛选隐藏行跳过、唯一可见行正确落位 |
| `verify_ean.ps1` | ✅ exit 0 | 112.2s | 写 Product ID、消耗文件 C、富余顺序、不足/已占用拒绝、历史隔离、红黄蓝轮换 |
| `blackbox_boundary.ps1` | ✅ exit 0 | 128.9s | **45/45** 参数边界、文件身份、数据边界、模式矩阵、常量、幂等 |

## 二、GUI / 集成 / 真实主循环功能测试

| 项 | 结果 | 耗时 | 说明 |
|---|---|---|---|
| `python -m unittest tests.verify_ui_integration -v` | ✅ 8/8 OK | 35.8s | 真起 powershell + Excel：端到端填充、继续写入、Req02/03/05 真实落盘、运行中重复点击、校验失败无残留进度条 |
| `python tests/e2e_t101_floating_windows.py` | ✅ PASS | 5.1s | 真实 mainloop 并行（自定义SKU + 物流数据），两输出均生成、共用同一 A、状态「处理完成」 |
| `python tests/verify_path_settings.py` | ✅ 9/9 OK | 4.8s | 路径持久化边界、UTF-8 落盘、损坏配置不删 |
| `python tests/smoke_completion_dialog.py` | ✅ PASS | — | 完成弹窗展示/居中/关闭/不泄漏绑定 |
| `python tests/probe_ui_tier_a.py` | ✅ 38/38 | — | UI 功能探针 |
| 全量 `unittest`（T161 改动后） | ✅ 192/192 OK | 204.4s | 见 T161 记录 |

## 三、填充结束后的 Excel 观察

- 纯映射实测（20:23）：单次 + 3 路并发全部 rc=0；结束后连续观察 30 秒 `EXCEL.EXE=0`，无崩溃事件。
- GUI 集成 / 真实主循环 / 路径设置 / 弹窗 / UI 探针（20:53–20:58）：每项结束后 `EXCEL.EXE=0`，期间无 Excel 崩溃事件。
- 13 个黑箱验证脚本运行期间（20:35–20:52）：这些脚本**自身**直接用 `New-Object -ComObject Excel.Application` 操作工作簿，出现多次 Excel 崩溃事件（`ntdll.dll` 0xc0000409、`combase.dll` 0xc0000005、`VBE7.DLL` 0xc0000005），并于 20:38:41 由 Office 恢复机制拉起一个 `/restore` 的可见开始屏幕（PID 33264）。
  - 该现象不属于应用/映射脚本路径（纯映射与 GUI 路径均为 0 崩溃、0 残留）；
  - 已关闭该测试残留进程，当前 `EXCEL.EXE=0`；
  - 也印证了 C45 记录的残留风险：一旦 Excel 崩溃，Office 仍会自动重启一个可见开始屏幕，应用不再兜底清理。

## 四、附注与后续建议

- 黑箱验证脚本（`tests/verify_*.ps1`）直接创建 Excel COM 对象且多脚本并行实例较多，是上述崩溃的唯一来源；不影响本次「应用内填充」功能结论。若后续要彻底消除测试时的开始屏幕，可单独治理这些脚本的 COM 释放/退出顺序（每次 `Quit()` 前先释放 RCW，并避免脚本内 Excel 与映射器 Excel 同时操作同一模板）。
- 本次未重新构建（自打包后无代码改动）；安装版与当前源码一致。

## 五、T162 补测：治理后重跑（2026-12-17 21:00–21:52）

根因已定位并修复（见 `PROJECT.md` C46 / `TASKS.md` T162）：

- 崩溃来源：`excel_ean.ps1` 的 `finally` 只释放 `$outputWb/$eanWb/$excel`，仍持有 `$targetWs/$eanWs/$lastCell` 等已 Close 的引用；verify 脚本同样在 `Quit()` 前保留 Worksheet/Workbook 引用。实测「只 Close 不释放 → 必崩；释放子对象后再 Quit → 0 崩」。
- 修复：`tests/_excel_test_session.ps1`（`New-TestExcel` / `Stop-TestExcel` / `Release-TestComObject`）统一接入 24 个测试脚本；`excel_ean.ps1` 新增 `Stop-ExcelApplication`。

重跑结果：

| 项 | 结果 |
|---|---|
| 13 个黑箱脚本（真实 Excel COM） | 全部 exit 0；**全程 Excel 崩溃事件 0**；结束后 `EXCEL.EXE=0` |
| `verify_req02` / `verify_ean` / `verify_req04` / `verify_req05` / `blackbox_boundary` | 0 崩溃；`verify_req04` `firstStart=10 appendStart=316`；`blackbox_boundary` 45/45 |
| `excel_ean.ps1` 单跑（隔离探针） | 修复前 1 次崩溃/次；修复后 0 崩溃、0 残留 |
| 全量 `unittest` | 192/192 OK（149.3s） |
| `verify_ui_integration` / `e2e_t101_floating_windows.py` | 8/8 OK / PASS；0 崩溃、`EXCEL.EXE=0` |
| `ps_static_check.ps1 excel_mapper.ps1,excel_ean.ps1` | 0 findings；全部 ps1 解析通过 |
| 其他探针（`compare_outputs` / `probe_visible_areas`） | 正常 exit 0、0 崩溃、0 残留 |
