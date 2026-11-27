# 测试报告：5000 行压力测试 + 黑箱测试 + 全过程软件测试

- 日期：2026-11-26（报告生成 2026-11-27 00:47）
- 范围：`excel_mapper.ps1` 全 5 个 profile（上架选品信息 / 自定义SKU / 代入价格计算 / 上架价格信息 / 填充物流信息）的黑箱接口、5000 行规模压测、全量回归。
- 背景：承接「上架全流程」回退（已清除串联实现，`app.py` 净减约 590 行，`excel_mapper.ps1` 零改动），对回退后的代码做一次完整软件测试。
- 环境：Windows 11 + Microsoft Office 2016（Excel COM）、PowerShell 5.1、Python 3.14.7（带 tkinter，用于 UI 类测试）。

---

## 一、5000 行压力测试（`tests/probe_performance_5000.py`）

**判据**：5 个 profile 各自写入 5000 行，墙钟耗时 < 60s 上限；并与 3000 行基线做线性比值质控（比值 < 2.0 视为正常）。

| Profile | 写入行数 | 墙钟耗时 | 60s 上限 | 3000 行基线 | 线性比值 |
|---|---|---|---|---|---|
| 上架选品信息（Mainline） | 5000 | 14.04s | ✅ | 28.39s | 0.49x |
| 自定义SKU（Req02） | 5000 | 5.00s | ✅ | 未测 | — |
| 代入价格计算（Req03） | 5000 | 8.06s | ✅ | 未测 | — |
| 上架价格信息（Req04） | 5000 | 11.84s | ✅ | 15.94s | 0.74x |
| 填充物流信息（Req05） | 5000 | 5.14s | ✅ | 10.19s | 0.50x |

**结论：20/20 项通过。** 所有 profile 均写入 5000 行、耗时远低于 60s 上限；三组可比比值（0.49x / 0.74x / 0.50x）均远小于线性质控阈值 2.0，**无超线性退化**。

> 5000 行夹具采用「循环填充 + 主键列唯一后缀」方案，规避了 UsedRange 混空行、循环重复 SKU、Req04 双表同后缀、模板隐藏行四类陷阱（详见脚本注释）。

---

## 二、黑箱边界测试（`tests/blackbox_boundary.ps1`）

只经 `excel_mapper.ps1` 命令行接口，覆盖 6 节：

| 节 | 覆盖点 | 结果 |
|---|---|---|
| 1. 参数边界 | 缺 SourcePath/TargetPath/OutputPath、非法 `-Profile`/`-RowMode`/`-OutputMode` 枚举、源路径不存在/是文件夹、输出覆盖 A/B | 通过（负向用例均退出码非 0 且无输出残留） |
| 2. 文件身份 | 空源（0 行 → 成功且 rowsWritten=0）、Req04 缺关键工作表 | 通过 |
| 3. 数据边界 | 重复 SKU fail-closed（见下方修正） | 通过 |
| 4. 模式矩阵 | 5 profile × (Visible/All) × Replace | 通过（10 组合全跑通、rowsWritten > 0） |
| 5. 常量边界 | Mainline/Req04 非法 Base64 JSON 失败、Req05 空参数仍跑通（映射器不强制，GUI 层才校验）、Req05 B 非 .xlsx 失败 | 通过 |
| 6. 幂等/追加 | Replace 后 AppendExisting 按「末行+4」追加 | 通过 |

**结论：45/45 项通过，退出码 0。**

**关键修正（本节调试中发现并修复）**：重复 SKU 的 fail-closed 检测只存在于 **Req04** 的 `Get-Req04SourceRows`（`excel_mapper.ps1:864-865`），主线/Req02/Req03 的读取路径不做去重。首版误用 Mainline 触发，改为 Req04 A 模板在「导入 单位转换」表（SKU 列 A）第 2/3 行写相同 SKU 后正确触发。这是**既有契约的正确描述**，非产品缺陷。

---

## 三、全过程软件测试（全量回归）

### 3.1 单元测试（UI 层）

`python -m unittest discover -s tests -p "test_*.py"`（Python 3.14.7）：

**116/116 OK**（72.480s）。

### 3.2 映射契约与功能专项（PowerShell）

| 脚本 | 结果 |
|---|---|
| `.claude/skills/.../verify_mapping.ps1`（`A_sample.xls` → `B模板01.xlsx`） | **match=12 mismatch=0，EXIT=0** |
| `verify_mainline_constants.ps1` | PASS（22 列常量、数值/文本、追加、旧重复表头回落、OOXML、原哈希不变），EXIT=0 |
| `verify_req02.ps1` | 7 条 PASS（Visible/All、Append/Replace、AppendExisting、公式保留、原哈希不变），EXIT=0 |
| `verify_req03.ps1` | 11 条 PASS（含拒绝 Replace、拒绝非 .xls 输出、歧义表头、合并单元格、数值转换），EXIT=0 |
| `verify_req03_real.ps1` | PASS（真实模板 306 行、1836 格、数值类型、原哈希），EXIT=0 |
| `verify_req04.ps1` | `realRows=306 appendStart=322 hiddenEdge=2 warningsEdge=2 reorderedJoin=true negativeCases=6 errorValueRejected=true`，EXIT=0 |
| `verify_req04_constants.ps1` | PASS（AO/AQ/AS/AU 四列、AC/AD/AE 保护、追加起点、原哈希），EXIT=0 |
| `verify_req05.ps1` | `visible=306 all=372 cells=1224 normalized-cells=2448 ooxml=true original-hash=true`，EXIT=0 |
| `verify_multirow.ps1 -Rows 372` | 12 映射 4464 格，PASS，EXIT=0 |
| `verify_multirow.ps1 -Rows 5 -BlankAt 3` | 12 映射 48 格，PASS，EXIT=0 |
| `verify_autofilter.ps1` | AutoFilter 隐藏行跳过，PASS，EXIT=0 |
| `verify_alignment.ps1` | Color 左对齐、其余 Fill 对齐、表头 564 格/写入区外 1022 格逐格不变，PASS，EXIT=0 |
| `verify_append.ps1` | 追加起点、双行模式、旧数据、间隙、公式保护，PASS，EXIT=0 |
| `verify_visible_rows.ps1` | 12 格比对、连续输出自第 7 行，PASS，EXIT=0 |

### 3.3 独立探针（Python，Python 3.14.7）

| 脚本 | 结果 |
|---|---|
| `probe_performance_3000.py` | **12/12**（主线 12.70s / Req04 10.33s / Req05 5.67s，均 < 40s） |
| `probe_performance_5000.py` | **20/20**（见第一节） |
| `probe_profile_equivalence.py` | **27/27**（五方案逐格 0 差异 + OOXML 部件集合相等 + 摘要逐值相等） |
| `probe_req05_sheet_fallback.py` | **15/15** |
| `probe_b01_letter_guard.py` | **11/11**（字母错位防护 + C06-05） |
| `probe_warranty_alignment.py` | **18/18** |
| `probe_ui_tier_a.py` | **38/38** |
| `smoke_completion_dialog.py` | PASS（对话框显示/居中/关闭/不泄漏绑定） |
| `verify_path_settings.py` | 9/9 OK |
| `measure_ui_budget.py` | PASS（720x620 page_h=186、Combo 1100x800 内容 459px 不需滚动） |
| `probe_t101_screens.py` | PASS（5 张截图，主窗/处理记录浮窗/常量列浮窗/合并页） |
| `e2e_t101_floating_windows.py` | PASS（`shared_source_ok: True`，日志含两方案标记） |
| `probe_c10_startup_view.py` | **已作废（预期失败，非回归）**——见下方说明 |

> `probe_c10_startup_view.py` 在其文件头（第 3–5 行）已明确标注「已作废（T101/C14）」：常量列与处理记录已改为独立浮窗，`_*_detail_mode` 字段与方法均已删除，脚本现会抛 `AttributeError`。它仅作历史证据保留，**不属于现行回归套件**；现行契约由 `tests/test_detail_window.py`（已纳入 116 项 unittest）覆盖。

### 3.4 进程稳定性

全量回归结束后 `EXCEL.EXE` 残留进程数：**0**。

> 说明：测试前发现 5 个 `automation -Embedding` 无窗口孤儿进程（StartTime 均为 2026-11-26 早前时段，系历史测试会话遗留），已清理；本轮完整回归跑完后复核为 0，确认本轮测试套件不泄漏 Excel 实例。

---

## 四、总结论

| 项 | 结果 |
|---|---|
| 单元测试 | **116/116 OK** |
| 5000 行压力测试 | **20/20，最高 14.04s（< 60s），无超线性退化** |
| 黑箱边界测试 | **45/45，退出码 0** |
| 映射契约 + 功能专项 | **全 EXIT=0 / 全 PASS** |
| 独立探针 | **全过（唯一「失败」项为已作废的历史证据脚本）** |
| 进程稳定性 | **残留 EXCEL.EXE = 0** |

**未发现产品缺陷。** `excel_mapper.ps1` 在「上架全流程」回退后行为与回退前基线完全一致；`app.py` 回退后 UI 回归 116/116 全绿，无回归。

**已知事实（非本轮引入，供记录）**：`文件/01/B模板02.xlsx` 的目标表列布局与 `verify_mapping.ps1` 的 `$Pairs` 不匹配（`U4='Key Features 3 (+)'`、`Y4='Multipack Quantity'`、`BM4='Size'`），用它跑主线验证会得 `match=6 mismatch=6`；正确夹具是 `tests/fixtures/A_sample.xls` + `文件/01/B模板01.xlsx`（HANDOFF.md:5739-5742 已记录）。
