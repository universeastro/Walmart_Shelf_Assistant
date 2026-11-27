# 全过程测试与超载抗压报告

| | |
|---|---|
| 日期 | 2026-11-27 |
| 被测版本 | 工作区未提交版本（含 T108–T118） |
| 环境 | Windows 10/11 + Microsoft Excel 16（COM 自动化）、Python 3.14（探针）/ 3.8（交付运行时） |
| 测试范围 | 静态检查 → 单元测试 → 配置 → UI 预算 → Excel 黑盒验收 → GUI/E2E → 性能契约 → 超载抗压 |
| 复跑入口 | 见文末「如何复跑」 |

---

## 结论摘要

| 阶段 | 规模 | 结果 |
|---|---|---|
| 静态检查 | 1 个 `app.py` + 41 个测试 py；32 个 PowerShell 脚本 | ✅ `py_compile` 全过；`Parser::ParseFile` 32/32 无语法错误 |
| 单元测试 | `unittest discover` 144 项 | ✅ **144/144 OK**（54.0s） |
| 配置与记忆 | `verify_path_settings.py` | ✅ 9/9 OK |
| UI 尺寸预算 | `measure_ui_budget.py` | ✅ PASS（720×620 page_h=186 ≥ 120；Combo 1100×800 内容 459 / 视口 459） |
| Excel 黑盒验收 | 12 个 PS 脚本（真实 Excel COM） | ✅ 全绿（其中 3 个脚本的期望值滞后于 C17 ⑦，已修正，见第 4 节） |
| GUI / E2E | 6 个探针 | ✅ 全绿（含 38/38 UI tier A 断言、七方案 A 行标签一致） |
| 性能契约 | 3000 行 / 5000 行五个方案 | ✅ 见第 6 节 |
| 超载抗压 | 行数阶梯至 20000、EAN 文件至 50000 条、边界拒绝、并发 | ✅ **35/35 断言通过**（见第 7 节） |

**无阻塞性缺陷。** 本轮发现 3 处「测试脚本与产品契约不同步」（产品代码正确、脚本期望是旧的「隔三行」语义），已按 `PROJECT.md` C17 ⑦「紧贴末行」修正；另有 1 处低风险观察项（超长单元格被 Excel 静默截断）与 2 处测试支架缺陷（Excel COM 单例、夹具取行边界）已修复。

---

## 1. 静态检查

| 项 | 命令 | 结果 |
|---|---|---|
| Python 编译 | `.venv/win7-python38/python.exe -m py_compile app.py tests/*.py` | OK |
| PowerShell 解析 | `[Parser]::ParseFile` 扫全部 `.ps1`（排除 `dist/`、`releases/`） | 32 个脚本全部 OK |

扫描覆盖 `excel_mapper.ps1`、`excel_ean.ps1`、`build*.ps1` 与 `tests/*.ps1`。解析只证明语法合法，语义正确性由第 4 节的真实 Excel 用例覆盖。

---

## 2. 单元测试（144 项）

`./.venv/win7-python38/python.exe -m unittest discover -s tests -p "test_*.py"` → **144/144 OK，54.0s**。

覆盖面（按主题）：

- **UI 布局与交互**（`test_ui_layout.py`，49 项）：720×620 / 880×680 / 1100×800 三档尺寸下控件不出界、常量面板栅格、浮窗、忙碌态与失败恢复、输出文件动作、拖拽、页面切换守卫、七个方案 A 行标签一致。
- **链页**（`test_chain_flow.py`）：A→B→C→D→输出文件的行序、单条分隔线、常量列弹窗几何（560 高、只露第一组）、EAN 相关前置判定。
- **合并页 / 并行**（`test_parallel_fill.py`，19 项）：共用文件 A 的三时刻同步、五行同栅格、输出冲突拒绝、两个任务各自成功。
- **路径记忆与配置**（`test_path_settings.py`、`test_path_memories.py`、`test_manual_paths.py`）：迁移、坏值容错、手工路径、记忆切换。
- **浮窗与对话框**（`test_detail_window.py`、`test_message_dialog.py`）：居中、跟随、不泄漏绑定。

---

## 3. 配置与 UI 预算

- `tests/verify_path_settings.py`：**9/9 OK**（2.3s），含未知 profile、类型错误、缺键等边界。
- `tests/measure_ui_budget.py`：**PASS**。门限为「720×620 页面区 ≥ 120px」与「常量面板可见比值 ≥ 0.727」，七个方案全部达标；合并页 1100×800 内容高 459px = 视口 459px，恰好不需滚动。

---

## 4. Excel 黑盒验收（真实 COM）

全部脚本单独启动子进程、用真实 Excel 打开真实模板，断言落在单元格内容、格式、文件哈希与 OOXML 规则上，不采信脚本自报的 JSON。

| 脚本 | 耗时 | 结果 | 覆盖点 |
|---|---|---|---|
| `verify_alignment` | 18.7s | ✅ exit 0 | 12 字段落列、对齐/填充不变、写入区外 1022 个单元格未动 |
| `verify_append` | 71.0s | ✅ exit 0 | 追加位置、Visible/All 两种范围、旧数据保留、模板哈希、公式保护 |
| `verify_autofilter` | 16.1s | ✅ exit 0 | 自动筛选隐藏行跳过、可见行落位 |
| `verify_mainline_constants` | 60.9s | ✅ exit 0 | 22 项常量、5 数值 17 文本、首尾保修对齐、空值保留、重复表头、OOXML、原文件哈希 |
| `verify_multirow` | 12.0s | ✅ exit 0 | 多行写入 12 映射 60 单元格 |
| `verify_req02` | 51.6s | ✅ exit 0（**修正期望**） | 支线追加/替换、隐藏行、公式保留、继续写入 |
| `verify_req03` | 68.1s | ✅ exit 0 | 合并单元格拒绝、Replace 拒绝、非 `.xls` 拒绝、原文件哈希 |
| `verify_req04` | 165.0s | ✅ exit 0 | 306 真实行 + 305 可见行、追加起点、重排连接、隐藏一致性、6 个负例 |
| `verify_req04_constants` | 59.2s | ✅ exit 0（**修正期望**） | 4 个 Unit 常量列 AO/AQ/AS/AU、全文本、保护列、部分填写、OOXML |
| `verify_req05` | 119.8s | ✅ exit 0 | 306/372 双范围、常量、重命名表、表名歧义、1224 单元格、隔离缺陷 |
| `blackbox_boundary` | 147.6s | ✅ 45/45 | 参数边界、文件身份、数据边界（重复/空/特殊字符）、模式矩阵、常量、幂等 |
| `verify_ean` | 约 90s | ✅ PASSED | 写 Product ID、消耗文件 C、富余顺序、不足拒绝、已占用拒绝、历史批次隔离；全程无备份目录 |

### 4.1 三处「测试脚本滞后」及其修正

首次批量执行时三个脚本失败，逐个定位后确认**产品代码符合契约、脚本期望值仍是旧语义**。根因是 C17 ⑦「取消隔三行追加，改为紧贴末行（`existingLastRow + 1`）」：`excel_mapper.ps1` 已从 `+4` 改为 `+1`，三个脚本仍按 `+4` 写断言。

| 脚本 | 旧期望 | 契约值 | 修正 |
|---|---|---|---|
| `verify_req02` | Append 起点 12、间隔行 9–11 为空 | 起点 9 | 三个用例起点改 9；「间隔行为空」改为「写入块之后无数据」；继续写入 13/14 → 10/11；公式冲突 A22 → A13 |
| `verify_append` | 公式冲突落在 H20 | 追加位置是 17 | 冲突公式 H20 → H17，报错区间 `H17:H17` |
| `verify_req04_constants` | 校验 13..318、抽查 13/318 | 写入 10..315 | 区间改 10..315，抽查改 10/315 |

修正后三者全部 exit 0。`excel_mapper.ps1` 一行未改——这是**测试与契约对齐**，不是产品缺陷。

### 4.2 观察项：`blackbox_boundary` 的输出乱码

该脚本 45/45 全过，但控制台输出是「黑箱边界测试」被 GBK/UTF-8 混读的乱码（`榛戠洅...`）。原因是脚本内部 `[Console]::OutputEncoding` 设为 UTF-8，而调用方 PowerShell 5.1 按 OEM 代码页解读子进程字节流。只影响观感，不影响断言与退出码；未修改（改编码会牵动所有调用方的显示）。

---

## 5. GUI / 端到端

| 探针 | 耗时 | 结果 |
|---|---|---|
| `e2e_t101_floating_windows` | 9.7s | ✅ PASS（两个子进程拿到同一份共用 A；处理记录行数符合） |
| `verify_ui_integration` | 42.0s | ✅ exit 0 |
| `probe_ui_tier_a` | 0.9s | ✅ **38/38** |
| `probe_chain_constants` | 2.2s | ✅ 截图 `%TEMP%\t115_*.png`：链页 760、常量窗 560 只露第一组 |
| `smoke_completion_dialog` | 0.9s | ✅ 完成对话框不叠加、居中、关闭后不残留绑定 |
| `probe_source_label` | 1.4s | ✅ 七个方案各一行「文件 A（初始数据）」 |
| `probe_t101_screens` | 6.0s | ✅ 五张图：主页、处理记录（440）、主+记录、常量窗（900×486）、合并页 |

**已知作废探针**：`tests/probe_c10_startup_view.py` 的文档头已注明「已作废（T101 / C14）」——它引用的 `_*_detail_mode` 属性早已随浮窗改造删除，运行必抛 `AttributeError`。本轮**不计入**通过率，也不修改（保留作历史证据，现行契约由 `test_detail_window.py` 覆盖）。

---

## 6. 性能契约（既有口径）

| 探针 | 规模 | 结果 |
|---|---|---|
| `probe_performance_3000.py` | 3000 行 × 3 个方案 | ✅ **12/12**，全部 < 40s 门槛 |
| `probe_performance_5000.py` | 5000 行 × 5 个方案 | ✅ **20/20**，全部 < 60s 上限，线性质控无告警 |

### 6.1 3000 行（门槛 40s）

| 方案 | 墙钟耗时 | 判定 |
|---|---|---|
| 商品基础数据 | 13.04s | ✅ |
| 上传价格数据（含四项 Unit 常量） | 10.28s | ✅ |
| 物流数据 | 6.97s | ✅ |

### 6.2 5000 行（上限 60s）

| 方案 | 墙钟耗时 | 3000 行基线 | 比值 | 判定 |
|---|---|---|---|---|
| 商品基础数据 | 14.91s | 28.39s | 0.53× | ✅ |
| 自定义SKU | 4.65s | — | 基线未测 | ✅ |
| 获取价格数据 | 9.07s | — | 基线未测 | ✅ |
| 上传价格数据（含常量） | 12.67s | 15.94s | 0.80× | ✅ |
| 物流数据 | 5.35s | 10.19s | 0.52× | ✅ |

比值全部小于 1.0：3000 行基线是更早版本记录的，当前实现比基线更快，所以 5000 行也不比历史上的 3000 行慢。这与第 7 节超载探针的「每千行约 1s 增量」互相印证——瓶颈是 Excel 启停与打开模板的固定开销，不是数据量。

---

## 7. 超载抗压测试

新增探针 `tests/probe_stress_overload.py`（`py -3`，需 `psutil` 采样内存）。与性能契约的分工：性能探针管「3000/5000 行是否达标」，本探针管「**远超契约规模、异常数据、并发**下是否还能跑通、拒绝得是否干净、资源是否失控」。

### 7.1 用例与结果（35/35 断言通过）

```
用例                    行数        秒     ps峰值MB    excel峰值MB  备注
A-1000              1000    14.66        102          198  out=0.3MB
A-5000              5000    25.10        124          208  out=0.6MB
A-10000            10000    24.55        108          214  out=1.0MB
A-20000            20000    32.78        116          229  out=1.7MB
B-EAN-20000        20000    11.19         98          192  本批 5000
B-EAN-50000        50000     9.62         95          205  本批 5000
C1-越界                  -     0.51          0          156  0.51s 拒绝
C2-重复              50000     8.20         94          335  8.20s 拒绝
C3-空行               2000    10.95         89          351  10.95s 拒绝
D-长文本3000             20    11.46        116          195  成功
D-长文本32767            20    11.75        116          195  成功
D-长文本40000            20    11.03        120          202  成功
E-并发                6000     6.45          0          374  两任务同时
```

**A 行数阶梯（商品基础数据）**：1000 → 20000 行耗时 14.66s → 32.78s，20000/10000 比值 1.34（近线性约 2.0）。固定开销约 10s（Excel 启动 + 打开模板 + 保存），每千行增量约 1s。20 个 profile 批次（20000 行）产物 1.7MB，PowerShell 峰值 116MB、Excel 进程峰值 229MB。
关于 5000 行比 10000 行还慢：两者相差 0.5s，属 Excel 进程复用的噪声量级，不作为规模结论。

**B EAN 文件超量**：文件 C 2 万条 / 5 万条，本批只需 5000 条。两种情况都只消耗前 5000 条，剩余 15000 / 45000 条按原顺序保留（末行 15001 / 45001 与「第一条富余编码接在第 N+1 条」均校验通过）。5 万条的耗时反而更低（9.62s vs 11.19s），因为删除 5000 行的工作量相同、读取整列的成本被 Excel 批量读取摊薄。

**C 边界拒绝（fail-closed）**：
- C1 写入区间越过 Excel 行上限（1048570 + 5000）：**0.51s** 内在打开 Excel 之前就拒绝，输出文件 mtime 未变。
- C2 5 万条里第 43212 行重复：8.20s 报出精确行号，文件 C 未被消耗。
- C3 第 1001 行为空：10.95s 报出该行，未写入任何单元格。

**D 超长单元格**（观察项）：3000 / 32767 / 40000 字符的 SKU 都能跑通，落盘长度分别为 3000 / 32767 / **32767**。Excel 单元格上限 32767，超限部分被 Excel **静默截断**，映射器不报错也不告警。业务上 Walmart 标题/描述远低于该上限，风险低，但属已知边界行为。

**E 并发**：合并页的两个方案（自定义SKU 3000 行 + 物流数据 3000 行）同时跑，总耗时 6.45s，两个输出都成功且各写 3000 行，Excel 峰值 374MB（两个实例并行）。

### 7.2 压测过程中修掉的测试支架缺陷

| 现象 | 根因 | 处理 |
|---|---|---|
| 20000 行夹具 15 分钟造不完 | `make_multirow_fixture.ps1` 逐格写入 + 逐格复核，20000 行约 78 万次 COM 调用 | 改为整块 `Range.Value` 写入，秒级完成 |
| 第一轮 B/C 全失败：「输出第 7 行 Product ID 已有值」 | 直接复用映射产物做 EAN 目标，而商品基础数据会把源表 Product ID 一并带过来 | 单独造「Product ID 全空、SKU 全非空」的目标输出 |
| 第二轮 B 全崩：`RPC 服务器不可用` | 子进程映射器退出时 `$excel.Quit()` 把父进程持有的自动化实例一起关了 | 探针改用自愈式 `ExcelProxy`，每次访问前 ping `Version` |
| A 系列夹具全是表头重复 | 末行取 `Cells(Rows.Count, A).End(xlUp)`，而选品表 A 列常空 → 取到第 1 行，`Range(Cells(2,1),Cells(1,n))` 反向归一成表头 | 改用 `UsedRange` 行边界；判空从「只看 A 列」改为「整行有无值」；唯一后缀写到 SKU 所在的 D 列 |

### 7.3 内存口径说明

`excel峰值MB` 是**当前所有 `EXCEL.EXE` 进程 RSS 之和**，采样间隔 0.2s。若上一轮残留了自动化实例，这个数会偏高（同一用例在不同轮次出现过 197MB 与 392MB）。`ps峰值MB` 是映射器 PowerShell 子进程自身，口径干净。两组数字只用于看量级，不能当精确内存账。

---

## 8. 缺陷与风险清单

| # | 类型 | 描述 | 状态 |
|---|---|---|---|
| 1 | 测试滞后 | `verify_req02` / `verify_append` / `verify_req04_constants` 仍按「隔三行追加」写期望 | ✅ 已按 C17 ⑦ 修正，产品代码未动 |
| 2 | 观察 / 低风险 | 单元格字符串超过 32767 字符时被 Excel 静默截断，映射器报成功 | ⚠️ 记录，建议将来在 `excel_mapper.ps1` 写入前做过长检查并 warning |
| 3 | 测试支架 | Excel 自动化实例近似单例，子进程 `Quit()` 会让父进程 RCW 失效 | ✅ 探针已自愈 |
| 4 | 显示 | `blackbox_boundary` 控制台输出乱码（UTF-8 子进程 + OEM 控制台） | ⚠️ 不影响断言，未改 |
| 5 | 覆盖缺口 | 第④步 EAN 的**回滚分支**（保存输出失败 → 就地插回）仍无自动化用例 | ⚠️ 仅代码审查 + 离线 COM 手法验证 |
| 6 | 覆盖缺口 | 打包/安装（`build.ps1` → PyInstaller → `dist\`）本轮未执行 | ⚠️ 需单独一轮构建冒烟 |
| 7 | 覆盖缺口 | 真实业务文件（生产选品表）未测，仍是合成夹具 | ⚠️ 与历史口径一致 |
| 8 | 覆盖缺口 | 未做长时间浸泡（连续跑几十批）与多显示器/缩放 150% 的 GUI 复核 | ⚠️ 建议下次补 |
| 9 | 死代码 | `tests/probe_c10_startup_view.py` 已作废（引用已删除的 `_*_detail_mode`），运行必失败 | ⚠️ 文件头已标注，未纳入统计；可考虑归档到 `docs/` |

---

## 9. 如何复跑

```bat
:: 单元测试（交付解释器）
.venv\win7-python38\python.exe -m unittest discover -s tests -p "test_*.py"

:: 配置与 UI 预算
.venv\win7-python38\python.exe tests\verify_path_settings.py
.venv\win7-python38\python.exe tests\measure_ui_budget.py

:: Excel 黑盒（逐个，必须真装 Excel）
powershell -NoProfile -ExecutionPolicy Bypass -File tests\verify_req02.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File tests\verify_req04_constants.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File tests\blackbox_boundary.ps1

:: GUI / E2E（需要 pywin32 + Pillow 的 py -3）
py -3 tests\e2e_t101_floating_windows.py
py -3 tests\probe_ui_tier_a.py

:: 性能契约与超载抗压
py -3 tests\probe_performance_3000.py
py -3 tests\probe_performance_5000.py
py -3 tests\probe_stress_overload.py            :: 全量，约 6 分钟
py -3 tests\probe_stress_overload.py --quick    :: 跳过 20000 行与 50000 条
py -3 tests\probe_stress_overload.py --sizes 1000,20000 --ean 50000 --batch 5000
```

压测产物默认保留在 `%TEMP%\wsa-stress-*`，需要复核时按日志末尾路径进入。
