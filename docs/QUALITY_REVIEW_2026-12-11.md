# 质量审查与缺陷修复报告（2026-12-11）

审查对象：工作区当前状态（含尚未提交的 C42「输出跟随」重构，`git diff` 12 个文件 / +703 −298）。

## 一、结论摘要

| 项目 | 结果 |
|---|---|
| 静态检查 `ruff`（F/B/E9） | 通过，0 发现 |
| 静态检查 `ps_static_check.ps1` | 0 findings / 0 parseFailures |
| GUI 单元测试 | **185/185 通过**（211 s） |
| Excel 黑箱验证（映射 / EAN / Req02–05 / 常量 / 界面全流程） | 全部 exit 0 |
| 本轮修复缺陷 | **3 处**（1 高 / 1 中 / 1 低） |
| 诊断后留待决策的风险 | 3 处（见第四节） |

审查前状态：C42 这批改动**有 4 个测试挂死/失败**，`verify_ui_integration` 失败 1 例。修复后全部转绿。

## 二、已修复缺陷

### D1（高）程序性「共用 A 同步」被当成用户换 A，输出名被静默改写，开跑直接被拒

**现象**：合并页 / 一键生成页有多个用例在 `run_mapping()` 处**永久挂起**（进程 CPU 34 s 后不再增长，窗口停在主界面）。用 `faulthandler` 抓到栈：

```
tkinter.wait_window  ← MessageDialog._show ← _run_parallel_mapping (app.py:3752)
```

即弹出了模态框「无法开始并行任务：物流数据：输出文件不能覆盖文件 A 或文件 B。」

**根因链**（两段叠加）：

1. C42 把 `_source_changed` 改成 `force=True`：**任何**写文件 A 都会把输出重算成「A 目录 + B 文件名」，覆盖用户手选的名字。
2. `_sync_combo_shared_source` / `_sync_triple_shared_source` 会把共用 A **程序性**写进另外两个方案（进页、开跑前各一次）。该写入触发了第 1 条的强制跟随 —— 而 `_sync_*` 自己的 `_set_default_output` 又补了一刀。

结果：仅切到合并页，② 的输出就从用户选的 `out05.xlsx` 变成 `b5.xlsx`；若 A 与模板同目录，派生值恰好等于模板本身 → 开跑前被「输出不能覆盖输入」拒绝，且**用户没有任何操作能触发，只看得到结果被改**。

**证据**（修复前实测）：

```
before page: …\out02.xlsx | …\out05.xlsx
after page : …\out02.xlsx | …\b5.xlsx     ← 只是切页
warn: 物流数据：输出文件不能覆盖文件 A 或文件 B
```

**修复**（`app.py`）：

1. 新增 `_syncing_shared_source` 闸门：连带写入期间 `_source_changed` 直接返回，不再当作用户换 A。
2. `_sync_*` 增加 `follow_output` 参数：**用户主动改 A**（键入 / 浏览 / 拖放）→ 跟随；**进页 / 开跑**这类程序性同步 → 只补空值与派生值。
3. 新增 `_next_output_value()` 统一派生规则，并区分两种强制：
   - `force=True, dir_only=False`：用户直接改**本方案**的 A → 完全覆盖（保持 C42 原裁决）；
   - `force=True, dir_only=True`：共用 A **连带**同步到另一方案 → **只挪目录、保留用户为该方案起的名字**。

第 3 条是必要的：连带写入不是用户改那个方案的 A，冲掉名字没有依据；而且同目录布局下派生名会等于模板，必然被自身校验拦住。两组既有用例（C42 的「换 A 完全跟随」与合并页的「切页不得改输出」）对 `.set()` 的期望相反，唯一能同时满足的判据就是**写入来源**。

**验证**：`test_parallel_fill` 22/22、`test_chain_flow` 29/29、`test_triple_page` 14/14、`test_ui_layout` 56/56、`test_path_memories` 16/16，全套 185/185。

### D2（中）`verify_ui_integration` 仍断言 C42 已废止的「输出从记忆恢复」

**现象**：`AssertionError: '…\tests\fixtures\B模板01.xlsx' != '…\Temp\…\out.xlsx'`。

**根因**：C42 明确「输出不存入路径记忆，切店铺/切记忆后按 A/B 重算」，`MEMORY_KEYS` 也已收窄为 `("source","target")`；但该用例第 122 行仍在断言「切回记忆后恢复原输出」。这是**测试与现行契约不一致**，不是产品缺陷。

**修复**：用例改为断言「另一套记忆里填的输出不会被带回来」，再显式指定本次输出（夹具里 A 与 B 同目录，派生值就是模板，属 C37 §5 的既定拦截，不是该用例的测试目标）。

**验证**：`verify_ui_integration` 8/8 通过（含真起子进程跑完整映射）。

### D3（低）拖放解析：被 Tcl 包成 `{...}` 的单条路径，大括号残留导致扩展名变 `.xls}`

**根因**：`_parse_drop_paths` 为防止 Tcl 把 `\t` 当转义符，对含反斜杠的文本直接按单条处理，但没脱外层大括号；`Path("{C:\My Files\a.xls}").suffix == ".xls}"`，随后被「文件类型不支持」拒掉，报错不指向真正原因。

**修复**：仅当**恰好一对**大括号且首尾包裹时脱一层（多文件形态 `{a} {b}` 不受影响），并补两条断言。

**影响面**：真实拖放走 `windnd`（传 Python 列表），此路径主要用于 `event.data` 兜底与测试；仍属解析函数的健壮性缺口。

## 三、验证记录

```text
py -3.14 -m ruff check                              → All checks passed
tests/ps_static_check.ps1 -Path excel_mapper,excel_ean → 0 findings / 0 parseFailures
py -3.14 -m unittest discover -s tests               → 185 tests, OK
verify_mapping.ps1（A_sample → B模板01）             → match=12 mismatch=0, exit 0
verify_ean.ps1 -Rows 3 -Extra 2                      → PASSED, case A–G, exit 0
probe_ean_colors.ps1                                 → PASSED（红→黄→蓝→红→黄）, exit 0
verify_req02.ps1                                     → PASS（5 组语义 + 原模板哈希不变）
verify_req03.ps1                                     → PASS（8 项，含歧义表头/合并单元格拒绝）
verify_req04.ps1                                     → success=true, realRows=306
verify_req05.ps1                                     → PASS（306 可见 / 372 全部）
verify_mainline_constants.ps1                        → PASS（22 列常量）
verify_path_settings.py                              → 9/9
verify_ui_integration.py                             → 8/8
```

## 四、诊断出、但**未**改动的问题（需业务/用户决策）

### R1（高价值）A 与 B/D 同目录时，默认输出 = 模板本身，开跑必被自身校验拒绝

实测（A、B 同目录）：

```
derived output = B模板.xlsx
equals template? True
blocked: 输出路径无效 | 输出文件不能覆盖文件 A 或文件 B。
```

这不是新问题：`_default_output_for` = 「A 目录 + B 文件名」，C37 已把该冲突列为**开跑前必须拦截**的情形。但它意味着仓库自带的 `文件/01/`（A、D 同目录）布局下，用户**每次都要手工改名**才能跑。C42 之后更容易撞上（输出不再从记忆恢复，A 一变就重算）。

建议（未实施，因涉及 C37 的显式裁决）：当派生值恰好等于某个输入文件时，自动改为 `<模板名>_已填充<扩展名>`。改动只在「同名即非法」这一分支，不影响「A 在批次目录、模板在别处」的正常布局。

### R2（中）`_source_changed` 逐键强制跟随，键入过程中间值会短暂写坏输出

Entry 的变量 trace 每敲一个字符触发一次。输入 `D:\batch\1128\选品.xls` 时，中途会派生出 `选品.xls`（相对路径）这类无效值，最终态正确。风险是「用户改到一半放弃」或此时关窗保存，配置里会留下相对路径。

建议：只在 `<FocusOut>` / 浏览 / 拖放时强制跟随，键入期间不跟随；或对「父目录不存在」的中间值跳过重算。

### R3（低）主方案的源列歧义由「取第一列」改为「直接报错」

`Find-SourceColumn` 对多候选源表头现在抛错（`fallback-column` 调用方不受影响）。这是与目标列歧义一致的安全化改动，但**真实选品表若存在重复表头会从「静默取第一列」变成硬失败**。当前夹具与 `文件/03/` 素材未触发；上线前建议用真实选品表跑一次 `verify_mapping`。

### R4（观察）`test_path_memories` 曾出现 1 次失败，未能复现

4 次单独重跑 + 2 次整套重跑均通过；发生时机器上残留着被强制终止的挂死测试进程。判断为环境性偶发，未定位到代码路径，记录备查。

## 五、本轮改动清单

| 文件 | 改动 |
|---|---|
| `app.py` | `_syncing_shared_source` 闸门；`_sync_combo/_sync_triple_shared_source` 增 `follow_output`；新增 `_next_output_value`，`_set_default_output` / `_update_chain_final_output` 改用它；`_parse_drop_paths` 脱单层大括号 |
| `tests/verify_ui_integration.py` | 按 C42 契约修正「输出不随记忆恢复」的断言 |
| `tests/test_ui_layout.py` | 补 2 条拖放解析断言（`{..}` 包裹的带空格/反斜杠路径） |

未提交任何 git commit：C42 这批改动属用户在建工作，本轮只在其上修缺陷，提交时机由用户决定。
