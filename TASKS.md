# 任务清单

> 当前阶段：**优化 01（主线 01 常量列填充）方案草案，待用户裁决 C06-01–C06-05**（集成分支 `main`；T61 文档复核已完成，T60 归档提交 `b66f12e`；方案见 `PROJECT.md` 顶部节）。
> Req05 实现分支为 `feature/req05-parallel`，已合并并推送。T40–T55 用于 Req05；T01–T39 为既有阶段记录，编号不复用。

## 优化 01 任务（主线 01 常量列填充，方案草案）

> 需求来源 `文件/优化/项目功能优化01.docx`（用户 2026-09-16 放入，**未入库**——用户裁决「保持未跟踪」）。
> **方案为草案：`PROJECT.md` 顶部「项目功能优化 01」节的 C06-01–C06-05 未裁决前不得开始实现。**
> **实现范围：仅「方案主线 01」**（用户 2026-09-16 明确确认）；支线 02/03/04/05、`-Profile` 取值、其余方案页均不动。
> 编号自 T62 起；**T61 已被 Codex 同日（11:05）的「T59/T60 交付复核」占用**（见上方 Req05 任务表）。

| 编号 | 负责人 | 状态 | 允许修改模块 | 依赖 |
|---|---|---|---|---|
| T62 | Codex | 待开始 | `PROJECT.md`、`TASKS.md`、`HANDOFF.md` | 等用户裁决 C06-01–C06-05；把裁决原文回填 `PROJECT.md` 的 C06 表，冻结界面字段名、参数名、列定位口径与写入规则 |
| T63 | Codex | 待开始 | `app.py`、`excel_mapper.ps1`、`README.md`、`tests/`、`PROJECT.md`、`TASKS.md`、`HANDOFF.md` | T62；实现「方案主线 01」22 列输入、settings 持久化、参数透传与映射器常量列写入。**硬约束：范围仅主线 01（四个支线不得改动）；不得改变既有 12 组映射的写入结果；常量列不得参与「最后记录行」探测（见 `PROJECT.md` 技术约束 1）** |
| T64 | Claude | 待开始 | 只读实现与回归；`tests/`（新增夹具与断言脚本）、`PROJECT.md`、`TASKS.md`、`HANDOFF.md` | T63；按 `PROJECT.md` 验收标准 1–6 独立复跑，含 `B模板01` 字母错位防护、追加起点对比、整表 A/B 回归，以及**四个支线方案的输出逐格不变** |

> 与既有阶段的区别：优化 01 **不新增支线**、不改 `-Profile` 取值，只扩展主线 01 的界面参数与写入列。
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

> T60 是一次性存档，**不是规则变更**：`文件/` 各阶段的输出/结果文件默认仍不提交（惯例见 HANDOFF 2026-09-13 记录），
> 只有 T60 明确列出的这 7 个文件入库。新增结果文件照旧排除。

> T58 遗留的「未覆盖：`SpecialCells` 抛异常、`Area` 数超 200 的回退分支」已由 T59 的夹具与探针覆盖（见 HANDOFF T59 第三节）。

> T57/T58 为跨方案性能优化任务（源于 T55 记录的 3000 行线性耗时观察），编号沿用当前阶段序列，不在 Req05 交付范围内。

## Req05 冻结接口

- profile：`Req05`；默认 profile 仍为 `Mainline`。
- 映射器参数：`-ShippingTemplateId`、`-FulfillmentCenterId`、`-ActionType`；三个参数只对 `Req05` 生效，缺失/空白直接失败。
- JSON 成功摘要字段：`success`、`output`、`profile`、`targetSheet`、`rowMode`、`writeMode`、`outputMode`、`rowsRead`、`rowsWritten`、`writeStartRow`、`existingLastRow`、`rowsHiddenSkipped`、`mappings[]`、`skipped[]`、`warnings[]`；失败摘要另含 `stage`、`errorLine`、`errorType`，既有字段保持兼容。
- GUI 必须将 Req05 的三项输入、路径和导出范围与其他 profile 隔离；测试使用 `ShelfAssistant(settings_path=...)` 注入临时设置。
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
