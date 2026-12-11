# 全项目质量审查与缺陷修复报告（2026-12-11 第二轮）

> 范围：`app.py`（4996 行）、`excel_mapper.ps1`（1875 行）、`excel_ean.ps1`（555 行）
> 与 `tests/` 全量用例。方法：静态检查 → 逐段代码审查 → 行为探针实证 → 修复 →
> 全链路回归（单元 + Excel COM 黑箱 + 界面集成 + 便携性）。

## 1. 结论

当前代码库处于**可交付状态**。本轮新发现并修复 3 处缺陷（1 处交互缺陷、2 处状态缺陷），
另按用户裁决明确了 1 处设计边界并改进其提示文案。修复后：

- 单元测试 **188/188 通过**（240.9 s，较上轮 185 例新增 3 个回归用例）
- ruff（F/B/E9）**0 发现**；`ps_static_check` **0 findings / 0 parseFailures**
- Excel COM 黑箱验证 **10 套全部 exit 0**
- 界面全流程集成 8/8、配置读写集成 9/9、便携性 17/17

## 2. 修复项

### D1 路径记忆：只改大小写的重命名被自己判成「名称无效」（中）

**根因**：`_valid_memory_name()` 的重复判定把**当前这一条记忆本身**也算进集合。
Windows 文件名习惯大小写不敏感，用户把 `ShopA` 改成 `shopa` 时，
`name.casefold()` 与自身的 `casefold()` 相等 → 直接弹「名称无效」，改名被无理由拒绝。

**复现**（修复前实测）：新增记忆 `ShopA` → 调用重命名 `shopa` → 返回 `False`，
弹出「名称无效」，记忆仍叫 `ShopA`。该弹窗是模态框，行为探针在此处永久挂起
（RC=124），说明它不只是一个返回值问题。

**修法**：`_valid_memory_name(name, *, ignore=None)` 增加 `ignore` 参数，
重命名时传入当前名称，重复判定排除自身。**不放宽校验**：撞到别的记忆仍拦。

**回归**：`tests/test_path_memories.py`
- `test_rename_to_case_only_variant_is_accepted`
- `test_rename_to_another_existing_memory_is_still_rejected`

### D2 双击输出框打开位置后，状态没有落到本方案（低）

**根因**：`_open_output_from_entry()` 只写 `self.last_output`，既没写
`self._profile_last_outputs[当前方案]`，也没放行 `open_output_button`。
后果：双击确实打开了文件夹，但「打开输出位置」按钮仍是灰的；切页再回来时
`_show_profile_page` 用 `_profile_last_outputs[label]` 覆盖 `last_output`，
值被清空，按钮继续灰着——用户看到的是「刚才打开过的文件像是丢了」。

**修法**：写入本方案的上次输出并放行按钮，与 `_finish` / `_finish_parallel`
的成功分支保持同一口径。

**回归**：`tests/test_ui_layout.py::test_double_click_output_keeps_open_button_usable_after_page_trip`

### D3 「输出不能覆盖输入」的报错没给出处置办法（低，文案）

**背景**：默认输出名 = 模板文件名 + 文件 A 目录（C42）。当 A 与模板在同一个文件夹时，
派生值**正好等于模板本身**，开跑必被自己的校验拦下——仓库自带的 `文件/01/` 就是这种
布局（`A模板01.xls` 与 `B模板01.xlsx` 同目录）。

**用户裁决（2026-12-11）**：这种情况**一律报错，不自动改名**。理由成立：静默换一个
文件名会让用户拿不到自己预期的产物名，错误必须显式暴露。

**本轮处理**：不改命名规则，只把文案补成可执行的处置办法——原文案「输出文件不能
覆盖文件 A 或文件 B。」没有告诉用户该做什么，现在明确写出「默认输出名与模板同名
（文件 A 与模板在同一个文件夹时会这样），请把『输出文件』改成另一个文件名后重试」。
三处入口同步：单方案页、合并页/一键生成的并行任务、链页与一键生成的 ①。

**验证**：既有用例断言的是子串 `不能覆盖`，改后仍全部通过。

## 3. 审查中确认**不是**缺陷的三处（避免误改）

| 疑点 | 实证结论 |
|---|---|
| 用 `Path.resolve()` 比较输出与输入，Windows 大小写不敏感会不会漏拦 | `resolve()` 对**已存在**文件会规范化大小写（实测 `b模板.xlsx` 与 `B模板.xlsx` 解析结果相同）。输出等于输入时该文件必然存在，故比较成立 |
| 连续两次创建完成对话框，旧窗口未销毁 | `_finish` / `_finish_chain` / `_show_parallel_summary` 三个入口都是「先 destroy 再 new」，只有绕过它们的直接构造才会残留 |
| 配置文件结构错乱（JSON 列表、`path_memories` 非 dict、`profiles` 值类型错误） | 全部被类型守卫挡下，实测均能正常启动，坏记忆被丢弃、坏字段读成空串 |

## 4. 尚未处理、需要业务或后续排期

1. **链页中间产物同目录冲突**：中间产物名固定取「文件 B（价格模板）」的文件名、
   落在文件 A 目录。A 与价格模板同目录时它等于价格模板本身，第②步会写坏模板，
   当前是**开跑前拦下并提示「请把价格模板移到其他文件夹」**。与 D3 同一类问题，
   但改的是内部产物命名规则，未擅自改动。
2. **`_finish_chain` 的 `final_output.resolve()` 无异常保护**：其余同类调用都包了
   `try/except (OSError, ValueError)`，这两处（成功分支与 EAN 不足分支）没包。
   只有在路径含非法字符时才可能抛，且入口校验已先拦，实际不可达。
3. **源表多行表头未覆盖**：`Find-SourceColumn` 以 `UsedRange.Row` 作为表头行，
   源表若有两行表头，只会读第一行。属已知缺口，非回归。
4. **模板容量上限 372 行**：源行数超过模板可用行时未做前置提示，靠
   `Assert-WriteRegion` 在写入阶段兜底。

## 5. 测试矩阵（本轮实测）

| 类别 | 项目 | 结果 |
|---|---|---|
| 静态 | ruff（F/B/E9） | 0 发现 |
| 静态 | `ps_static_check.ps1` | 0 findings / 0 parseFailures |
| 单元 | `unittest discover` | **188/188**（240.9 s） |
| 黑箱 | `verify_mapping.ps1`（主映射 12 字段） | match=12 mismatch=0 |
| 黑箱 | `verify_ean.ps1 -Rows 3 -Extra 2`（A–G） | PASSED |
| 黑箱 | `probe_ean_colors.ps1`（红→黄→蓝→红→黄） | PASSED |
| 黑箱 | `verify_req02/03/04/05` | 全部 exit 0 |
| 黑箱 | `verify_mainline_constants` / `verify_autofilter` / `verify_append` | 全部 exit 0 |
| 集成 | `verify_ui_integration.py`（真起 Excel 走完整流程） | 8/8 |
| 集成 | `verify_path_settings.py` | 9/9 |
| 落地 | `portability_check.py`（Win7/打包产物/脚本调用方式） | 17/17 |

## 6. 改动清单

- `app.py`：`_valid_memory_name` 增加 `ignore`；`_rename_path_memory` 传入自身；
  `_open_output_from_entry` 写入本方案上次输出并放行按钮；三处「不能覆盖输入」
  文案补充处置办法。
- `tests/test_path_memories.py`：+2 用例。
- `tests/test_ui_layout.py`：+1 用例。

未做 git 提交：工作区里另有 C42 的在建改动，提交时机由用户决定。
