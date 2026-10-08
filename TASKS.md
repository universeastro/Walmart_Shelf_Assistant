# 任务清单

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
