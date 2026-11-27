# 映射验证报告

> 历史证据说明（2026-09-18）：各节结论仅适用于所列版本，不是当前待办清单。批量 COM 与 3000 行性能现状见 `docs/CODE_REVIEW.md` 末节 T58/T59；后续功能与交付以 `HANDOFF.md` 和 `TASKS.md` 当前工作为准。

| | |
|---|---|
| 日期 | 2026-09-10 |
| 验证者 | Claude |
| 被验证版本 | `8cfafc5`（第一轮）、`e7b1fcc`（第二轮，见第 7 节） |
| 验证方式 | 独立复跑，**未采信 Codex 自产的 `B_filled.xlsx`** |
| 复跑命令 | 见文末「如何复跑」 |

---

## 结论摘要

| 项 | 结果 |
|---|---|
| 映射正确性 | ✅ 12/12 字段落在正确列 |
| 数据验证保留 | ✅ 30/30 |
| 条件格式保留 | ✅ 覆盖等价（48 条合并为 43 条，非丢失） |
| 工作表 / table / drawing | ✅ 无部件丢失 |
| **公式保留** | ✅ **已验证 5/5 存活并重算**（含 CSE 数组公式、跨表引用），见第 8 节 |
| **多行输入** | ✅ **已验证 372 行**：行序、行数、无溢出，见第 9 节 |
| 真实业务文件 | ❌ 未测，仅跑了合成样本 |

**无阻塞性缺陷。** 待办集中在「没测到」而非「测出错」：见第 4 节。

---

## 1. 映射正确性

输入 `tests/fixtures/A_sample.xls` → 输出由 `文件/B模板.xlsx` 生成。

数据写入**第 7 行**（表头 2-4 行，第 6 行是字段描述行，数据从第 7 行开始），位置正确。逐字段核对：

| 源列 | 目标列 | 源值 | 目标值 | 判定 |
|---|---|---|---|---|
| D | D | CUST-001 | CUST-001 | ✅ |
| N | H | Sample product | Sample product | ✅ |
| O | Q | Long description | Long description | ✅ |
| P | R | Feature one | Feature one | ✅ |
| Q | S | Feature two | Feature two | ✅ |
| R | T | Feature three | Feature three | ✅ |
| AI | U | https://img.example/main... | 同左 | ✅ |
| L | Y | Red | Red | ✅ |
| AG | AD | https://img.example/one... | 同左 | ✅ |
| AI | AE | https://img.example/main... | 同左 | ✅ |
| E | BM | GROUP-001 | GROUP-001 | ✅ |
| AX | BQ | https://img.example/swatch... | 同左 | ✅ |

`excel_mapper.ps1` 输出的 `rowsRead: 1, rowsWritten: 1`。

> **注意**：对空模板 `文件/A模板.xls` 跑映射会返回 `rowsRead: 0`，这是**正确行为**
> （该文件是纯表头模板，没有数据行），不是缺陷。验证时必须用带数据的文件。

---

## 2. 格式保留（需求第 15 条）

### 2.1 无部件丢失

对比模板与输出的 OOXML 包内部结构：33 个 table、4 个工作表、drawing、theme 全部存在，
无部件丢失。

但**几乎所有部件的内容都变了**（`styles.xml`、`theme1.xml`、全部 table、所有 worksheet、
`docProps` 等）。这说明输出是让 **Excel 把整个包重新序列化**了一遍，而非定向打补丁。
结构无损，但字节级全变。

### 2.2 ⚠️ 一个必须说明的误报

初测发现条件格式「48 条 → 43 条」，一度判定为格式丢失。**深挖后确认是误报**：

Excel 把**条件相同的相邻列规则合并**了：

| 模板（分离） | 输出（合并后） |
|---|---|
| `AA7:AA10000` + `AB7:AB10000` | `AA7:AB10000` |
| `AF7:AF10000` + `AG7:AG10000` | `AF7:AG10000` |
| `AH7:AH10000` + `AI7:AI10000` | `AH7:AI10000` |
| `AJ7:AJ10000` + `AK7:AK10000` | `AJ7:AK10000` |
| `AL7:AL10000` + `AM7:AM10000` | `AL7:AM10000` |

覆盖范围完全等价（`AA7:AA10000 + AB7:AB10000` ≡ `AA7:AB10000`），**语义无变化**。

**请勿把规则数变少当成 bug 去「修复」。** 判断依据应该是 sqref 覆盖范围是否相等，
不是块数或规则数是否相等。详见第 5 节的坑位说明。

### 2.3 数据验证

30 条 `dataValidation` 与 30 条 `formula1` 全部保留，覆盖范围一致。

---

## 3. 待确认问题（需要人工决策，不是代码缺陷）

### 3.1 AI 列的归属自相矛盾

需求文档内部冲突：

- 第 8 条：A 的 AI 列（小平台专用链接2）→ B 的 **Main Image URL**
- 第 10 条：A 的 AI 列（小平台专用链接2）→ B 的 **Additional Image URL 1 (+)**

当前实现是**两处都写**（`AI → U` 和 `AI → AE`）。

**需要确认**：AI 列到底应该只进其中一个，还是确实两处都要。同一张图片同时作为主图和附加图
是否是有意为之，请业务侧确认。

### 3.2 需求文档的列字母已失效

文档第 8~12 条写明的 B 表目标列，与 `文件/B模板.xlsx` 实际布局**系统性不符**：

| 文档写的 | 实测所在列 | 偏差 |
|---|---|---|
| Main Image URL → W | U | −2 |
| Color → AA | Y | −2 |
| Additional Image URL (+) → AF | AD | −2 |
| Additional Image URL 1 (+) → AG | AE | −2 |
| Variant Group ID → BU | BM | −8 |
| Swatch Image URL → BZ | BQ | −9 |

文档对应的是一个**更宽的模板版本**。映射器按表头名匹配，结果是对的——文档第 13 条
本来就规定表头名优先，所以这不影响当前正确性。

**但它推翻了列字母的权威性。** 凡是走 `fallback-column` 的映射，其正确性都建立在
同一个已失效的坐标系上。当前有一处：

```
父SKU => variant group id   sourceColumn=E   sourceMethod=fallback-column
```

这处在 `8cfafc5` 中把名称匹配去掉了（`Names = @()`），改为**强制走 E 列兜底**。
理由是 A 模板 E 列表头为空，而 B 列是 `父SKU` 辅助列，按名称匹配会取错。

这个决定本身合理，但**它意味着该映射不再有任何名称校验**：一旦源表列序变动，
会静默写错列且不报错。建议至少加一条断言（例如校验 E 列在数据行有值时才写）。

---

## 4. 未覆盖的测试（当前最大的风险敞口）

### 4.1 公式保留 —— ✅ 已补齐（2026-09-10，见第 8 节）

原来 `文件/B模板.xlsx` 的公式数是 0，`_docx_qa/B_sample.xlsx` 也是 0，
所以「公式等自带格式不能被破坏」这条**完全没有被验证**——而这是需求第 15 条里
风险最高的部分：Excel 重新序列化整个包时会丢弃它不理解的内容，公式（尤其
跨表引用、数组公式）正是常见 casualty。

**已造出含公式的夹具 `tests/fixtures/B_formula.xlsx` 并完成验证：5/5 存活。**
详见第 8 节。

**仍未覆盖的公式类型**：外部工作簿引用（跨文件链接）、定义名称（named range）、
易失函数（`NOW()` / `RAND()`）、以及跨工作表的三维引用。

### 4.2 真实业务文件

现有全部验证跑在合成样本（`tests/fixtures/A_sample.xls`，一行数据）上。
真实选品表动辄数百行，且列的实际情况可能更复杂。

**建议**：上线前用一份真实 A/B 跑一遍完整验证。

---

## 8. 公式保留验证（2026-09-10）

**这是需求第 15 条里风险最高、且长期完全未被验证的部分。**

### 8.1 夹具

`tests/fixtures/B_formula.xlsx` —— 由 `tests/make_formula_fixture.ps1` 从
`文件/B模板.xlsx` 生成，在映射器**不会写入**的区域（CA/CC 列）植入 5 条公式：

| 单元格 | 类型 | 公式 |
|---|---|---|
| 目标表 CA3 | 普通公式 | `=COUNTA(D7:D500)` |
| 目标表 CB3 | 跨表引用 | `='Data Definitions'!A1` |
| 目标表 CC1 | **CSE 数组公式** | `=SUM(LEN(D7:D9))` |
| 目标表 CC3 | 引用被写入的单元格 | `=D7&"-suffix"` |
| Data Definitions CA1 | 跨表回指 | `='Product Content And Site Exp'!D7` |

### 8.2 结果：5/5 存活，且重算正确

用该夹具跑映射（`success=true`，映射本身仍是 12/12），输出文件中：

| 单元格 | 公式 | 输出文件中的值 | 判定 |
|---|---|---|---|
| CA3 | `=COUNTA(D7:D500)` | `1` | ✅ 对写入的数据重算 |
| CB3 | `='Data Definitions'!A1` | `Attribute Name` | ✅ 跨表引用有效 |
| CC1 | `=SUM(LEN(D7:D9))`（数组） | `8` = LEN("CUST-001") | ✅ **数组公式存活并重算** |
| CC3 | `=D7&"-suffix"` | `CUST-001-suffix` | ✅ 引用了映射写入的值 |
| DataDefs CA1 | `='…'!D7` | `CUST-001` | ✅ 回指有效 |

对比脚本输出 `template: 5  output: 5`、`LOST (0)`；数组公式的 `t="array"`
标记也保留（对比脚本标为 `ARRAY`）。

> **结论：Excel COM「打开 → 写入 → SaveAs」这条路径不破坏公式。**
> 需求第 15 条中风险最高的一条至此有了执行证据。

### 8.3 造这个夹具时踩到的三个坑（**都是夹具自身的坑，不是映射器的缺陷**）

**1. 文本格式（`@`）的单元格会把公式存成纯文本。**
赋给它的公式读回来长得像公式，但 `HasFormula=False`、`Value2` 是字面字符串。
**这会造出一个「看起来有公式、实际一条都没有」的夹具**，且下游断言全部静默通过。
生成脚本现在每写完一条立即断言 `HasFormula`。

**2. 合并单元格的非锚点格写入静默失效。**（本项目反复出现的老坑）
模板在这些列散布着合并区域，硬编码地址会正好选中非锚点格，写入无声无息地丢掉。
生成脚本改为**探测**非合并、非空、无公式、非文本格式的格子，不硬编码地址。

**3. PowerShell 把单元素数组解包成标量。**
`Get-FreeAddresses $dd 1` 只返回一个元素时，返回值退化成字符串，
于是 `$otherCells[0]` 取到的是首字符 `'C'`，`Range("C")` 抛 `0x800A03EC`。
四元素的调用不解包，所以前 4 条正常、第 5 条炸——排查时极具迷惑性。
调用处已改为 `@(...)` 强制成数组。

### 8.4 仍未覆盖的公式类型

外部工作簿引用（跨文件链接）、定义名称（named range）、易失函数
（`NOW()` / `RAND()`）、跨工作表的三维引用。前两项在真实模板中较常见，
若要进一步降低风险应补测。

### 8.5 复跑方式

```bash
py tests/compare_ooxml.py tests/fixtures/B_formula.xlsx <输出文件>
```

对比脚本按**工作表名**对齐（不按 `sheetN` 编号），按 **sqref 覆盖范围**判断
条件格式。另注意：脚本会先剥掉自闭合的 `<c …/>`，否则正则会把空单元格与
下一个单元格的内容吞在一起，**把公式报到错误的地址上**（这个 bug 实际发生过，
现象是写在 CA3 的公式被报成 BS3）。

---

## 5. 工程问题

### 5.1 测试夹具未纳入版本控制 —— ✅ 已修复（2026-09-10）

**原问题**：`_docx_qa/` 被 `.gitignore` 整体忽略，而 `A_sample.xls`（唯一的测试夹具）
就在里面。夹具是判断代码对错的唯一客观依据，不入库则**校验无法复现**——
`AGENTS.md` 里那条「改完必须验证」的命令，引用的是一个 clone 下来根本不存在的路径。

**已修复**：夹具移到 `tests/fixtures/A_sample.xls` 并入库，全部 7 处引用同步更新。

夹具内容经确认是**纯合成数据**（`docProps` 创建者为 `Apache POI`，值全是
`CUST-001` / `GROUP-001` / `Sample product` / `img.example` 占位符），
表头是 A 表的字段名（属 schema，非业务数据），**不含真实商品信息**。

> ⚠️ 该文件扩展名是 `.xls`，**实际内容是 xlsx**（ZIP 包）。Excel COM 能正常读取，
> 但按扩展名判断类型的工具会误判。写脚本处理它时注意这一点。

### 5.2 `.ps1` 必须带 UTF-8 BOM

PowerShell 5.1 读无 BOM 的 `.ps1` 会按 GBK 解码，中文字面量全部乱码，中文路径直接
报「路径不存在」。`8cfafc5` 已给 `excel_mapper.ps1` 加 BOM，**新增任何 `.ps1` 都要注意**。

在 Bash 里用 heredoc 生成 `.ps1` 时尤其容易踩到（本报告作者踩过两次）。

---

## 7. 第二轮验证（`e7b1fcc`，2026-09-10）

Codex 把 B 模板的写入方式改为「复制到输出目录的 GUID 临时文件 → 可写打开 →
`SaveAs` → `finally` 删除」，并补充了错误路径信息与 stdout 的 UTF-8 编码。
基线哈希在校验前后**逐字节一致**，确认校验期间 Codex 未再写入。

| 检查项 | 结果 |
|---|---|
| 映射正确性 | 12/12，数据行仍为第 7 行，退出码 0 |
| 原模板完整性 | md5 前后同为 `4ec60063`，**逐字节未变** |
| 临时文件清理 | 跑入空目录后其中仅有 `out.xlsx`，全仓库无 `~$` 与 `.walmart_shelf_assistant_*` |
| 失败后清理 | 构造 `SaveAs` 之后的失败路径，仍无残留 |
| 错误路径 JSON | 源/目标不存在时均输出合法 JSON（`errorLine` 指向 235/238 行、`errorType=ItemNotFoundException`），退出码 1 |
| 输出目录自动创建 | 多级不存在的路径可自动创建 |
| 格式保留 | 57/57 部件；数据验证 30/30；条件格式 48→43 为已知的相邻列合并误报，覆盖等价 |
| 子进程编码 | `app.py` 以 `utf-8` 解码，与 mapper 新设的 stdout UTF-8 配套 |

**一个被实测证伪的怀疑（记录下来以免后人重走）**：切换 `SaveCopyAs → SaveAs` 时
怀疑会丢格式——因为 `SaveAs` 会按扩展名推断文件格式（`.csv` 会退化成 CSV，
丢掉全部格式和多张工作表），而 `SaveCopyAs` 不会。实测把输出命名为 `out.csv`，
落盘文件头是 `PK..`（ZIP）、268KB 完整工作簿，**格式并未被转换**。
该风险不成立。但若将来换用带 `FileFormat` 参数的重载，需要重新评估。

**本轮新增发现**：`output` 字段可能指向一个不存在的路径，见
`CODE_REVIEW.md` 第 8 项。

**未覆盖**：公式保留（模板公式数仍为 0）、真实业务文件、多行输入——
三项缺口与第一轮完全相同，**本轮没有缩小任何一项**。

---

## 6. 如何复跑验证

已固化为项目 skill，可直接调用：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass `
  -File .claude/skills/verify-mapping/scripts/verify_mapping.ps1 `
  -SourcePath tests/fixtures/A_sample.xls `
  -TargetPath 文件/B模板.xlsx
```

退出码：`0` 全对 / `1` 有字段不一致 / `2` 源数据压根没写入。

**改动映射表后，必须同步更新该脚本里的 `$Pairs`**，否则会拿旧契约校验新实现，
得出假阳性。

详细踩坑记录见 `.claude/skills/verify-mapping/SKILL.md`。

---

## 9. 多行输入验证（2026-09-10）

### 9.1 为什么必须做

此前唯一的夹具 `A_sample.xls` **只有 1 行数据**。单行夹具能验证「字段有没有落到正确的列」，
但完全覆盖不到**行与行之间的对应关系**——行序是否保持、行数是否相等、会不会溢出到
下一行。而这正是真实选品表（数百行）必然走的路径。

### 9.2 工具

- `tests/make_multirow_fixture.ps1` —— 从 `A_sample.xls` 复制并展开成 N 行，
  每行的值带行号后缀（`CUST-001`…`CUST-372`），**行序错误必然导致值错配**。
  支持 `-BlankAt n` 制造空行。列由**表头名**定位，不硬编码列字母。
- `tests/verify_multirow.ps1` —— 生成夹具 → 跑映射器 → 逐格比对。

> 校验断言**由映射器自己输出的 JSON 契约驱动**（读 `mappings[].sourceColumn` /
> `targetColumn`），目标列不硬编码。这样改映射表时校验不会退化成假阳性。
> 另注意 `父SKU` 在夹具里写入 **E 列**而非它自己的表头 B 列——映射器对这一项走
> `fallback-column`，写进 B 列会让测试通过而真实源表仍是空的。

### 9.3 结果：全部通过

| 场景 | rowsRead / rowsWritten | 逐格比对 | 判定 |
|---|---|---|---|
| 5 行密集 | 5 / 5 | 12 映射 × 5 行 = 60 格 | ✅ 全对，末行之后无溢出 |
| 5 行，第 3 行空 | 4 / 4 | 48 格 | ✅ |
| 5 行，第 5 行（末行）空 | 4 / 4 | 48 格 | ✅ |
| **372 行（真实规模）** | **372 / 372** | **12 × 372 = 4464 格** | ✅ 全对，无溢出 |

**行序、行数与目标行的对应关系正确**，且没有写到最后一行之后。

### 9.4 实测确认的一个语义行为：空行被丢弃（压缩）

源表中间的空行**不会被复制成空行，而是被跳过，其后的行整体上移**。
实测：5 行中第 3 行留空 → `rowsRead=4`，源第 4 行落到目标第 9 行。

这是**合理**的（输出里留空行没有意义），但**它意味着源行号与目标行号会错位**。
若业务上需要「A 表第 N 行必须对应 B 表第 N 行」，当前实现不满足。**需业务确认。**

### 9.5 性能实测（对应 `CODE_REVIEW.md` 第 5 项）

**372 行映射耗时 20 秒**（12 个字段 → 约 4464 次 COM 写入 + 一轮同量级读取）。

参照：夹具生成脚本写 372 行 × 13 列（4836 次写入）耗时 27 秒，
即逐格 COM 写入约 **180 次/秒**。第 5 项建议的批量写入能把这段压到近乎为零，
但**20 秒尚未构成阻塞**，属于「值得做但不紧急」。

### 9.6 本轮发现：模板比需求文档窄，2 条五点描述无处可写

映射器在 372 行运行时报告 **8 个目标字段未找到**：

```
Key Features 3 (+)、Key Features 4 (+)
Additional Image URL 2 (+) … Additional Image URL 7 (+)
```

实测扫描 `文件/B模板.xlsx` 表头确认**这些列确实不存在**——该模板只有
`Key Features (+)` / `1 (+)` / `2 (+)` 三列，以及 `Additional Image URL (+)` / `1 (+)` 两列。
与第 3.2 节「文档描述的是一个更宽的模板版本」一致。

**影响**：选品表的「五点4」「五点5」**会被丢弃**。GUI 会把跳过项写进日志面板
（`app.py` 第 171-172 行），**不是静默丢弃**；但成功弹窗只说「映射完成」，
不读日志的用户不会察觉五点描述少了 2 条。

**这是业务侧需要拍板的事**，不是代码缺陷：要么模板确实只支持 3 条五点、
要么需要换用更宽的模板。**不要擅自改映射去「凑」这些字段。**

### 9.7 造夹具时踩到的坑：`$null` 赋值导致后续写入静默失效

清空夹具数据区时，若用 `$ws.Cells.Item($r,$c).Value2 = $null`，
**该脚本之后的所有写入都会静默失效**（不报错、读回为空）：

| 清空写法 | 结果（连跑多次） |
|---|---|
| `.Value2 = $null` | ❌ 3/3 次运行，13/13 列全部读回为空 |
| `.Value2 = ''` | ✅ 2/2 次通过 |
| `.ClearContents()` | ✅ 3/3 次通过 |

**是 `$null` 本身，不是属性赋值语法。** 但同一循环写成最小复现脚本却**无法重现**，
机制未能定位，因此**如实记为「已观测到的陷阱」而非「已解释的行为」**。

---

## 10. 导出范围：隐藏行跳过（2026-09-10）

### 10.1 功能

`excel_mapper.ps1` 新增 `-RowMode Visible|All`（默认 `Visible`），GUI 增加
「导出范围」单选组。`Visible` 下源表中被隐藏的行（用户在 Excel 里筛选掉的）
**不写入目标**，并计入 JSON 的 `rowsHiddenSkipped`。

需求文档未提及此行为，属于实现方主动补的可用性特性。**默认值 `Visible` 与原行为
不一致**（原行为等价于 `All`），这一点值得注意——但它符合「筛选后导出可见行」
的常见预期。

### 10.2 工具

- `tests/make_multirow_fixture.ps1` 新增 `-HideAt '3,5'`——写入后把指定数据行
  `Hidden = $true`。**先写后藏**，藏起来的行仍持有值，因此映射器只能靠可见性
  而非「内容为空」来跳过它。生成后单独复读 `.Hidden` 断言确实藏上了。
- `tests/verify_multirow.ps1` 新增 `-HideAt` / `-RowMode`，期望行数由
  `$included` 列表推导（空行去掉，`Visible` 模式下隐藏行再去掉），
  隐藏行的原始行号仍锚定到生成器写入的值，所以**行序错位无法藏在期望值后面**。
- `tests/verify_visible_rows.ps1`（Codex 提供）——独立实现，用
  `UsedRange.Value2` 一次性读入二维数组比对，12 组硬编码列对。

两套工具**实现路径不同**（逐格 COM vs 整块数组），结论一致，互为交叉验证。

### 10.3 结果：全部通过

| 场景 | rowsRead / rowsWritten | rowsHiddenSkipped | 逐格比对 |
|---|---|---|---|
| 5 行，藏第 3、5 行，`Visible` | 3 / 3 | 2 | 12 × 3 = 36 格 ✅ |
| 5 行，藏第 3、5 行，`All` | 5 / 5 | 0 | 12 × 5 = 60 格 ✅ |
| 5 行，藏第 3、5 行 + 第 4 行空，`Visible` | 2 / 2 | 2 | 12 × 2 = 24 格 ✅ |

目标行从第 7 行起**连续排布、无空洞**，末行之后无溢出。
`visible` 模式跳过的行数与 `rowsHiddenSkipped` 完全吻合。

### 10.4 边界：全部行都被隐藏

源表 3 行全部隐藏 + `Visible` 模式 → `rowsRead=0 rowsWritten=0 hiddenSkipped=3`，
**仍生成合法的输出文件，退出码 0**。行为与空源表一致，不是崩溃也不是报错。

### 10.5 性能：无回归

隐藏行判定给每行增加一次 `Rows.Item($row).Hidden` 的 COM 调用。
372 行实测 **19 秒 vs 改造前的 20 秒**——差异在噪声范围内，**无性能回归**。

### 10.6 格式保留

数据验证 **30/30 持平**，公式 **0/0**（该模板无公式）。条件格式
**48 → 43**，`lost=[AA7:AA10000, AB7:AB10000] gained=[AA7:AB10000]`——
正是第 2.2 节记录的**相邻同条件规则合并**，覆盖范围等价，非缺陷。

### 10.7 参数校验

`-RowMode Bogus` 被 `ValidateSet` 拒绝，**退出码 1**，不产生输出文件。
GUI 只会从单选按钮传合法值；即便传错，`app.py` 解析不到 JSON 会回退到
`stderr` 文本，不会静默显示「处理完成」。

### 10.8 本轮一个被证伪的怀疑（如实记录）

审查 Codex 的 `tests/verify_visible_rows.ps1` 时，我判断第 38 行
`if ($y.GetLength(0) -ne $dest-1)` 会误报——理由是模板的条件格式一直延伸到
第 10000 行，`UsedRange` 的行数应远大于实际数据行。

**实测证伪**：该脚本实际输出 `PASS: ... data rows=1; compared cells=12`，
在隐藏行夹具上也通过。`UsedRange` 并未被条件格式撑大。

这是本轮我**第二次先猜机制、后被实验推翻**。记录在此，作为「先验后说」的提醒。

### 10.9 README 的主要使用场景：AutoFilter 筛选（已补测）

README 让用户「先在 Excel/WPS 中保存筛选或隐藏状态，再导入文件」——
**筛选才是这个功能的主要路径**，而 10.3 测的是手工隐藏（`Rows.Item(r).Hidden = $true`）。
两者在 Excel 对象模型里是否走同一条路，必须取证，不能推测。

**结论：走的是同一条路——AutoFilter 筛掉的行同样报告 `Hidden = $true`。**

实测工具 `tests/verify_autofilter.ps1`（已入库，可重复运行）。5 行夹具，
对标题列施加 `AutoFilter(title, "Sample product 3")`：

| 源行 | 标题值 | `.Hidden` |
|---|---|---|
| 1（表头） | 标题 | False |
| 2 | Sample product 1 | True |
| 3 | Sample product 2 | True |
| **4** | **Sample product 3** | **False** |
| 5 | Sample product 4 | True |

映射器 `Visible` 模式：`rowsRead=1 rowsWritten=1`，目标 `H7 = Sample product 3`，其后无溢出。

> 该测试同时断言「筛选确实藏了行」——否则一个没生效的筛选会让整个断言变成空转。

### 10.10 一个计数瑕疵：`rowsHiddenSkipped` 把隐藏的空行也算进去了

同一实测中 `rowsHiddenSkipped=6`，但夹具只有 5 行数据、只筛掉 4 行。多出的 2 行是
**UsedRange 内的空行**——源表 `UsedRange` 为 `$A$1:$BC$8`，第 7、8 行无值、仅有格式，
AutoFilter 把这两行一并隐藏，于是被计入。

**这不是数据缺陷**：这两行本就没有内容，旧行为下同样会当空行跳过，
输出结果完全正确（只写 1 行）。**受影响的只有日志里的那个数字**：
用户筛掉 4 行，界面却显示「跳过 6 行」。

若要精确，应在计数前先判定该行是否真的有数据。**优先级低**，已记入 `CODE_REVIEW.md` 第 9 项。
`tests/verify_autofilter.ps1` 因此**故意不对 `rowsHiddenSkipped` 取值做断言**——
断言一个已知不准的数字只会把瑕疵固化成契约。

---

## 11. 写入单元格水平对齐 + 完成弹窗重写（2026-09-10）

### 11.1 本轮改动

- `excel_mapper.ps1`：`Set-CellValue` 新增 `$cell.HorizontalAlignment = 5`
  （`xlHAlignFill`，界面上的「水平对齐：填充」）
- `app.py`：`messagebox.showinfo("处理完成", ...)` 换成自绘 `CompletionDialog`
  （`Toplevel` + ctypes 调 Win32 `SetWindowPos` 居中）
- `README.md`：说明对齐行为

### 11.2 为什么这轮必须新写工具

`tests/compare_ooxml.py` 只看 **dataValidation / conditionalFormatting sqref / 公式**，
**完全看不到对齐与样式**——而本轮的核心改动恰好整个落在它视野之外。
只跑它然后说「格式保留通过」，是一句没有依据的话。

因此新增两个工具：`tests/verify_alignment.ps1`、`tests/smoke_completion_dialog.py`。

### 11.3 对齐改动确实生效（含证伪）

用**上一版**映射器（`git show HEAD:excel_mapper.ps1`）产出对照文件，
逐格读取 `HorizontalAlignment`（1 = 常规，5 = 填充）：

| 第 7 行的映射列 | 模板 | 旧映射器 | 新映射器 |
|---|---|---|---|
| D, H, Q, R, S, T, U, Y, AD, AE, BM, BQ | 1 | 1 | **5** |
| 合计 | — | **0/12** 填充满 | **12/12** 填充 |

模板数据格原本是 `1`（常规）。**证伪成功**——旧版 0/12、新版 12/12，
说明断言 1 有区分力，不是空转。

### 11.4 对齐没有波及其他单元格（本轮真正的风险）

在 Excel 里改一个单元格的对齐，通常会给它分配新的 `cellXfs` 项而不动别人——
但这是**要验的假设**。三条断言全过：

| 断言 | 覆盖 | 结果 |
|---|---|---|
| 1. 写入的数据格对齐为 5 | 12 格 | ✅ |
| 2. 表头区与模板逐格一致 | 564 格（第 1-6 行 × 94 列） | ✅ |
| 3. 写入区之外与模板逐格一致 | 1022 格（第 7-17 行 × 94 列） | ✅ |

**第 2 条是关键**：564 个表头单元格的水平对齐与模板完全相同，
说明对齐写入没有连带修改共享样式。

> 断言 3 的第一版只覆盖 **2 格**——模板 `UsedRange` 只到第 6 行，
> 「溢出行」根本不在范围内，那段比对被整段跳过。已改为扫描数据区 10 行 × 全列。
> 记在这里是因为：**覆盖 2 格的断言和覆盖 1022 格的断言，打印出来都是「OK」。**

### 11.5 一个副作用：空值单元格也会被设为「填充」

`Set-CellValue` 对**每个映射字段**都调用，源值为空时也一样
（`if ($null -eq $value) { $value = '' }` 之后照常调用）。
所以源表某字段为空时，目标单元格被清空、但其水平对齐仍被强制为 5。

**影响**：这些单元格本来就没有内容，看不出差别，属洁净度问题而非缺陷。
若要「空值不碰格式」，需在调用前判空——但**先确认这是否是期望行为**，
不要擅自改。已记入 `CODE_REVIEW.md` 第 10 项。

### 11.6 对齐不影响上架数据

**不影响。** `HorizontalAlignment` 是纯显示属性，不进入 `Value2`；
沃尔玛模板上传读的是单元格值。已核实：`verify_mapping.ps1` **12/12 通过**，值未变。

### 11.7 完成弹窗

风险不在视觉，而在一条**静默失败路径**：`__init__` 里 `self._center()` 在
`self.deiconify()` **之前**调用，而 `_center()` 会走进 ctypes/Win32 分支——
只要那里抛一次异常，`deiconify()` 就被跳过，弹窗永久停在 withdraw 状态，
**用户看不到「处理完成」，且不报任何错**。

`tests/smoke_completion_dialog.py` 六节全部通过：

| 检查 | 结果 |
|---|---|
| 构造后 `winfo_viewable() == 1`（deiconify 没被跳过） | ✅ |
| 相对父窗口居中 | ✅ 偏差 `dx=-1, dy=0` |
| Escape / Return 关闭 | ✅ |
| 连续两次运行不堆叠弹窗 | ✅ |
| 关闭后父窗口 `<Configure>` 绑定被摘除，无泄漏 | ✅ |
| 走真实 `_finish` 路径（含 `completion_dialog` 复用守卫） | ✅ |

**线程安全**：`_run_worker` 用 `self.after(0, self._finish, ...)` 把回调
marshal 回 Tk 主线程，弹窗在主线程创建，不存在跨线程建控件的问题。

### 11.8 本轮我自己的两次测试失误（如实记录）

1. **第 5 节断言写反了。** `before` 在弹窗存活时取（此时有绑定），
   `after` 在销毁后取（绑定位空）——两者本来就**应当**不同，我却断言它们相等。
   打印出的 `after-close=''` 恰恰证明绑定被正确摘除、没有泄漏。
   改成「存活时有绑定、关闭后为空」，两边都断言。
2. **第 6 节用了 `win.withdraw()`**，导致 transient 子窗口的 `winfo_viewable()`
   必然为 0，凭空造出一个 FAIL。改为移出屏幕但保持映射。

两次都是先看到 FAIL。**两次都先确认了「这是测试的问题还是代码的问题」再去改**，
没有为了让测试变绿而直接放松断言——第 5 节最终是**加强**（两边都断言）而非削弱。

### 11.9 其余回归

- 映射正确性 12/12，退出码 0
- 372 行 / 4464 格全对；含空行、隐藏行（`Visible`/`All`）、AutoFilter 全部通过
- `compare_ooxml.py`：dataValidation **30/30**、公式 **0/0**、
  条件格式 **48→43**（第 2.2 节已记录的相邻同条件规则合并，覆盖等价）

---

## 12. 路径持久化设置（2026-09-10）

### 12.1 改动

`app.py` 新增：

- `SETTINGS_PATH` = `%LOCALAPPDATA%\WalmartShelfAssistant\settings.json`
  （`LOCALAPPDATA` 缺失时回退 `~/.config`）
- `ShelfAssistant(settings_path=None)` 可注入配置路径——
  **这是本次能被独立验证的前提**，否则测试只能去动用户真实配置
- `_load_paths()` / `_save_paths()`：临时文件 + `os.replace` 原子替换
- `_save_paths()` 在 `destroy()` 与 `run_mapping()` 开头各调用一次
- 启动时 source/target 指向的文件不存在则清空该路径；
  **output 无论是否存在都保留**（README 已承诺）

`README.md` 补充了用户可见的行为说明。
`excel_mapper.ps1` **未改动**（哈希与已提交版本一致），映射侧全部是回归。

### 12.2 结果

| 层面 | 结果 |
|---|---|
| Codex 自带单元测试 `tests/test_path_settings.py` | **6/6** 通过 |
| **独立验证** `tests/verify_path_settings.py`（本报告作者所写，7 项） | **7/7** 通过 |
| `CompletionDialog` 冒烟回归 | **6/6** 通过 |
| 映射正确性 | **12/12**，退出码 0 |
| 边界回归 | 372 行 / 4464 格、AutoFilter 全过 |
| 对齐回归 | 12 + 564 + 1022 格全过 |
| 格式抽查 | dataValidation 30/30、公式 0/0 |

### 12.3 独立验证补了 Codex 没覆盖的五件事

Codex 的 6 个用例**全部走 `destroy()`**。我从不同角度补的 7 项里，这几项是它没有的：

1. **什么都没改时不在用户磁盘上生成配置**——避免每开一次程序就留一个文件
2. **`run_mapping()` 里新增的 `_save_paths()` 调用点**——利用「保存在校验之前」
   这一点，用不存在的源文件让它提前返回，**不启动 Excel 也能测到这个入口**
3. **落盘的中文是 UTF-8 字节而非 `\uXXXX` 转义**（`ensure_ascii=False` 要真落到盘上）
4. **损坏的配置文件被忽略，但不会被删除**（那是用户的文件）
5. **类型检查分支被单独隔离**（见 12.5）

### 12.4 `isinstance` 守卫是承重的（证伪验证）

把 `app.py` 复制一份、将 `if isinstance(value, str):` 改成 `if True:`，
喂入 `{"target": 12}`：

```
RAISED: AttributeError 'int' object has no attribute 'strip'
```

**没有这个守卫，一个被手工改坏或由外部写入的 `settings.json` 会让程序在
`__init__` 期间崩溃、窗口根本不出现。** 它是一道防线，不是装饰。

> 顺带说明：`_load_paths` 的 `try` 只包住了读文件与 `json.loads`，
> 逐项赋值不在其中——所以类型检查**必须**留在那个位置。

### 12.5 Codex 一个用例的强度问题（已在我的测试里补上）

`tests/test_path_settings.py::test_missing_corrupt_and_wrong_type_settings`
中的 `{"source": 12, "target": "valid.xlsx"}`：`target` 是**合法字符串**，
它被清空是因为 `valid.xlsx` 不存在（走的是**存在性检查**），
**不是**因为类型检查。该用例名为「wrong type」，却没有隔离类型分支。

我的 `test_wrong_type_is_rejected_by_the_type_check_not_by_existence`
用同一个**真实存在**的文件做对照：非字符串 → 拒绝；同一文件用字符串给出 → 接受。
只有这样才能证明被拒绝的是「类型」而不是「文件不存在」。

> 这不是缺陷，是测试强度问题。
> **但一个永远不会失败的断言和一个会失败的断言，执行时都打印「ok」。**

### 12.6 测试卫生：不要碰用户的真实配置

本轮改动让 `ShelfAssistant()` 无参构造开始读写
`%LOCALAPPDATA%\WalmartShelfAssistant\settings.json`。
而上一轮写的 `tests/smoke_completion_dialog.py` 正是无参构造——
**改动之后，它一跑就会去动用户真实配置**。已改为显式注入临时 `settings_path`。

实测确认：全部测试跑完后，`%LOCALAPPDATA%\WalmartShelfAssistant\` **仍然不存在**。

### 12.7 一个可议之处（非缺陷，未改动）

`destroy()` → `_save_paths()` 失败时会弹 `messagebox.showwarning(parent=self)`。
保存发生在 `super().destroy()` **之前**，父窗口仍在，所以不会出错；
但「关闭窗口时弹出一个模态警告」的观感值得留意。**仅记录，未改动。**

### 12.8 未覆盖

- 未经真实业务 A/B 文件验证
- 源表多行表头、源行数超模板容量（实测上限 372 行）
- **配置文件写入过程中进程被强杀**：原子性由 `os.replace` 自身保证，
  但我没有真正制造出「写一半被杀」的场景；Codex 的用例模拟的是
  `os.replace` 抛异常，不是真崩溃

> **映射器不受影响**：`excel_mapper.ps1` 第 329 行显式做了
> `if ($null -eq $value) { $value = '' }`，从不把 `$null` 赋给 Excel 单元格。
> 这一行现在看是**必要的保险**，不要删。

### 9.8 仍未覆盖

- **真实业务文件**（列更复杂、含合并单元格与真实脏数据）
- 源表**多行表头**（见 `CODE_REVIEW.md` 第 4 项，需求未明确）
- 源行数**超过模板可容纳行数**时的行为（本轮最大只测到 372 行，模板有上万行）

### 9.9 复跑方式

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File tests/verify_multirow.ps1 -Rows 5
powershell -NoProfile -ExecutionPolicy Bypass -File tests/verify_multirow.ps1 -Rows 5 -BlankAt 3
powershell -NoProfile -ExecutionPolicy Bypass -File tests/verify_multirow.ps1 -Rows 372
```

退出码 `0` 全部断言成立 / `1` 有失败（逐条打印期望值与实际值）。

## 13. 界面重构：浅色工作台 + 进度/锁定/提示（2026-09-10）

改动 `app.py`（+177/−39），`excel_mapper.ps1` **未动**（哈希 `630dbd14` 不变）。
本轮改动集中在界面层：可滚动日志、不定进度条、处理期间锁定控件、路径悬停提示、
浏览窗口记忆上次目录、日志加时间戳、摘要行、「打开输出位置」按钮。

### 13.1 功能验证

| 项目 | 结果 |
|---|---|
| `tests/test_ui_layout.py`（Codex 侧，5 例） | **5/5 通过** |
| `tests/verify_path_settings.py`（Claude 侧，7 例） | **7/7 通过** |
| `tests/test_path_settings.py`（Codex 侧，6 例） | **6/6 通过** |
| `tests/smoke_completion_dialog.py`（6 节） | **PASS** |
| `verify_mapping.ps1` 契约校验 | **match=12 mismatch=0**，退出码 0 |

### 13.2 补的缺口：GUI 从没真跑过一次映射

`tests/test_ui_layout.py` 里每一例都用了
`with patch("app.threading.Thread")`，把工作线程换成 Mock。于是
`run_mapping()` 里真正拼命令行、起 `powershell.exe`、解析 JSON、回填摘要那段
**一行都没被执行过**。5 个用例全绿，与「这程序能不能填出一份表」无关。

新增 `tests/verify_ui_integration.py`（Claude 侧，4 例）补这条缝：

1. **真实端到端**——用 `tests/fixtures/A_sample.xls` + `文件/B模板.xlsx` 跑完整流程，
   断言输出文件真的生成且非空、`last_output` 指向它、摘要数字与映射器返回一致、
   控件与按钮可用性正确恢复、状态栏为「处理完成」。
2. **校验失败不留转圈**——钉住 `progress.start()` 排在所有 early return **之后**
   这个顺序；将来有人把它上移会被抓住。
3. **运行中重复点击被忽略**——否则两个 Excel 进程抢同一个输出文件。
4. **状态栏随路径编辑刷新**。

实测：端到端 **12.5 秒**完成，输出文件生成，摘要「读取 1 行 写入 1 行 跳过隐藏 0 行」。

### 13.3 证伪（证明测试不是空转）

把 `app.MAPPER` 指向不存在的脚本再跑端到端，**必须失败**：

```
AssertionError: False is not true : 未生成输出文件: ...\tmp1exnbocq\out.xlsx
TEETH CONFIRMED: the end-to-end test fails when the mapper cannot run.
```

即：断言确实挂在「映射真的跑过」这件事上。

### 13.4 一次假失败——记下来，因为它很容易再踩

`verify_ui_integration.py` 第一版用 `while ...: window.update()` 泵事件等待，
结果端到端**超时 180 秒**。差点报成「子进程挂死」。

拆开查证后：
- 直接计时跑同一条命令行 → **12 秒**，退出码 0。映射器不慢。
- `subprocess.run` 在 GUI 进程里跑 → 8.5 秒正常。调用本身没问题。
- `self.after(0, cb)` 从工作线程调用 → `RuntimeError('main thread is not in main loop')`。

根因在 `_tkinter`：**只有当主线程阻塞在 `mainloop()` 里**（`dispatching` 已置位）
跨线程 Tcl 调用才会被排队投递；主线程若只是循环调 `update()`，跨线程调用直接抛错。
换成真实 `mainloop()` 后一切正常（12.5 秒跑完，见 13.1）。

**结论：这是测试脚手架的问题，不是产品缺陷。** 写 Tk 多线程测试必须用
`mainloop()` + `after` 轮询 + `quit()`，不能用 `update()` 忙等。

### 13.5 格式抽查

`compare_ooxml.py` 比对 `文件/B模板.xlsx` 与新生成的输出：

- dataValidation **30/30 一致**
- conditionalFormatting **48 → 43**，丢失 `AA7:AA10000`/`AB7:AB10000`/… 共 10 条，
  新增 `AA7:AB10000`/`AF7:AG10000`/… 共 5 条——**恰好是丢失区间两两的并集**，
  覆盖范围等价。即 2.2 节记录的已知合并现象，非缺陷。
- 公式 0 / 0（模板本身无公式）

### 13.6 未覆盖

- 仍全部跑在合成夹具上，**未经真实业务 A/B 文件验证**
- 「填充」对齐、`clam` 主题在真实宽列 / 长文本下的观感，只能人眼看
- 高 DPI 缩放（125% / 150%）下的布局——`test_controls_fit_at_supported_sizes`
  只在 100% 缩放的 720×620 / 880×680 / 1100×800 三种尺寸下断言
- 关闭窗口时正在处理（见 `CODE_REVIEW.md` 第 11 项）

### 13.7 复跑方式

```bash
py -m unittest tests.test_ui_layout -v
py -m unittest tests.verify_ui_integration -v   # 需 Excel，约 16 秒
py tests/smoke_completion_dialog.py
```

## 14. 打包与迁移验证（2026-09-10）

目标：把程序打包成免安装版本，拷到其他 Windows 电脑上直接运行。
入口脚本 `build.ps1`，产物 `dist\WalmartShelfAssistant\`（onedir，约 26 MB）。

### 14.1 唯一的硬门槛

**目标电脑必须安装 Microsoft Excel。** `excel_mapper.ps1` 第 249 行走
`New-Object -ComObject Excel.Application`，这是需求第 15 条「不破坏模板格式」
的代价——换 openpyxl 就不用装 Excel，但会丢图表与条件格式。
**没有任何打包手段能绕过这一条。**

除此之外目标机不需要任何安装：Python 打进包里，PowerShell 是系统自带。

### 14.2 实测结论

| 验证项 | 方法 | 结果 |
|---|---|---|
| 打包是否可行 | PyInstaller 6.22.2 + Python 3.14.7 + Tk 9.0 | 成功 |
| 冻结后 `APP_DIR` 指向哪 | 最小探针 exe（同样 `--add-data` 机制） | `_internal`，脚本就在那 → **`app.py` 零改动** |
| 冻结版能否跑完整映射 | 把真实 `app.py` 打包成控制台 exe，驱动 `run_mapping()` | **20.8 秒跑通**，状态「处理完成」，输出 268920 字节 |
| 是否依赖目标机的 Python | 查运行中进程的已加载模块 | 加载 `_internal\python314.dll` / `tcl90.dll`，**与系统 Python 无关** |
| 包内 mapper 与源码是否一致 | md5 | `630dbd14` == `630dbd14`，逐字节一致 |
| 最终 exe 能否启动 | 双击运行 | 正常存活 |

**为什么 `app.py` 不用改**：`MAPPER = APP_DIR / "excel_mapper.ps1"`，
而 `APP_DIR = Path(__file__).resolve().parent`；冻结后 `__file__` 被
PyInstaller 设为 `_internal\app.py`，`--add-data "excel_mapper.ps1;."`
又正好把脚本放进 `_internal\`，两边自然对上。
**不要**为此加 `sys._MEIPASS` 判断，那是多余的。

### 14.3 构建脚本的断言与证伪

`build.ps1` 末尾断言 `_internal\excel_mapper.ps1` 存在。这条不是装饰——
少了它程序**能正常启动**，直到用户点「开始填充」才报错，属于最难排查的一类失败。

证伪：把 `--add-data` 那一行删掉再跑，脚本如期抛错、退出码 1：

```
OperationStopped: (excel_mps...into _internal\:String) [], RuntimeException
FullyQualifiedErrorId : excel_mapper.ps1 was not bundled into _internal\
```

### 14.4 打包形态的取舍

选 **onedir** 而非 onefile：

- onefile 每次启动要把 26 MB 解压到临时目录，慢 3-5 秒；杀软误报率也更高
- onedir 里 `excel_mapper.ps1` 是**明文文件**，改映射规则直接编辑即可，无需重新打包
- 分发时压缩成 zip，便利性与单文件无异

`.spec` 不入库（已加进 `.gitignore`）：构建参数写在 `build.ps1` 里，
`.spec` 只是它每次重新生成的中间产物，入库反而会与脚本参数漂移。

### 14.5 未覆盖（重要）

- **没有第二台电脑，全部验证在本机完成。** 「拷过去能用」是由
  「不依赖系统 Python + 不依赖绝对路径 + 包内 mapper 与源码一致」推出的，
  **没有在干净机器上真跑过**。这是本轮最大的敞口。
- **目标机的 Excel 版本与位数未验证**，只在本机 Excel 上测过。
- **32 位 / ARM64 Windows 未测**，当前产物是 x64。
- **未签名 exe 的 SmartScreen 拦截与杀软误报未实测**（行为可预期，但没验）。
- **界面在高 DPI 缩放下的表现未测**（沿用第 13.6 节）。

### 14.6 复跑方式

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File build.ps1
```
退出码 0 打包成功 / 非 0 失败（含 mapper 未打入包的断言）。

## 15. 消除 PowerShell 黑框（2026-09-10，`3ffc56d1`）

用户报告：每次处理都弹出 PowerShell 黑框，作为面向用户的 app 不可接受。
诊断与修法见 `CODE_REVIEW.md` 第 12 项，此处只记复验。

### 15.1 复验方式：走真实代码路径，不看 diff

把 `app.MAPPER` 指向一个会自报控制台可见性的探针脚本
（`GetConsoleWindow()` + `IsWindowVisible()`），让 `_run_worker` 用**它真实的**
`subprocess.run` 去调用。父进程同样以 `--windowed` 打包——**这一步是关键**，
只有父进程自身无控制台，才会复现「Windows 给子进程新分配控制台」的条件；
若从带控制台的 `py` 直接跑，得到的结论是假的。

同一进程内跑两组对照，两组都指向同一个探针：

| 分支 | 探针经日志面板自报 |
|---|---|
| 修复前（wrapper 把 `creationflags` 摘掉） | `CONSOLEVISIBLE=True HWND=22550994` |
| 当前代码 | `CONSOLEVISIBLE=False HWND=0` |

两组完整走过 `_run_worker` → `subprocess.run` → `_finish` → 日志面板。
探针消息带时间戳出现在日志里，**这同时证明加了标志后 stdout→JSON 解析照常工作**
——这一点很要紧，因为 `app.py` 正是靠 stdout 拿映射脚本的 JSON 结果。

### 15.2 回归

| 项目 | 结果 |
|---|---|
| `test_ui_layout` | 5/5 |
| `test_path_settings` | 6/6 |
| `verify_path_settings` | 7/7 |
| `verify_ui_integration`（真起 Excel） | 4/4 |
| `smoke_completion_dialog` | PASS |
| `verify_mapping` 契约 | match=12 mismatch=0 |
| `compare_ooxml` | dataValidation 30/30；条件格式 48→43 为已知合并；公式 0/0 |

**格式与契约结果与改动前完全一致**——本次只动了子进程的启动标志。

### 15.3 未覆盖

- **桌面上的已安装副本需要重跑 `build.ps1` + `install.ps1` 才会更新**，
  源码改动不会自动生效。已代为执行，见提交信息。
- 黑框消失这件事**最终仍需人眼确认**：本轮的自动化断言证明的是
  「子进程的控制台窗口不可见」，无法替用户确认屏幕上确实没有闪过任何窗口。
- 未在第二台电脑验证。

## 16. 支线 03 映射（Req03，2026-09-12）

### 16.1 复核对象

本轮复核覆盖两个状态，**结论只对下列字节成立**：

| 状态 | 提交 | 说明 |
|---|---|---|
| 交付 | `5e61098`（实现+测试+`文件/03` 资产）、`f8ac818`（HANDOFF 归档） | 支线 03 首次交付 |
| 修复 | `83169ac`（15:01:31） | 处理第 16.6 节的两条复核建议 |

- 复核时点：HEAD = `83169ac`，`app.py` = `e044fcfb44a8b09239f97059128c0b13`，
  `excel_mapper.ps1` = `8905f72349b5557ccdcda6f478398db6`（起止两次取样一致）。
- `83169ac` **已推送**：`git ls-remote origin main` = `83169ac10c5291c457ca61f5e37198b697e20229`。
  本节的结论对应当前 GitHub 上的 `main`。
- 输入逐字节固定：`文件/03/A模板02.xls` = blob `cad4c1dd…`、
  `文件/03/XPY沃尔玛价格计算.xls` = blob `b788bd30…`（md5 `7422f104cd1332d7ca99ca005f08bf78`）。
- 复核脚本写在 `%TEMP%\req03v\`（未入库），不复用 `tests/verify_req03*.ps1` 的断言。
  源与目标先复制成 ASCII 路径，以避开中文命令行参数的编码问题。

### 16.2 映射正确性（真实 A/B）

26/26 通过。首批 `writeStartRow=2`、`rowsWritten=306`、`existingLastRow=0`、`skipped` 为空、
`rowsHiddenSkipped=66`；六字段 306×6 = 1836 格与源列 D/AA/AE/AY/AZ/BA 逐格比对无错位。
SKU 列为文本，其余五列 `Value2` 为数值。第二批 `existingLastRow=307`、`writeStartRow=311`，
308–310 三行六个目标列全空，1836 格再次一致。

`Q1:Q5220`、`R2:R5220`、`K2:N16601`、`D2:E16601` 公式逐格不变；`价格` 与
`运费表（公式数据，不动）` 的 UsedRange 地址与内容哈希不变；写入区未产生公式；
运行前后原始 B 的 md5 不变。

### 16.3 表头优先 / 列字母兜底

9/9 通过（改造 `tests/fixtures/B_req03_sample.xls` 得到的四份副本）：

- 六个表头搬到 U:Z → 六条映射全部 `targetMethod=header`，数据落在 U:Z，A/B/C/H/I/J 保持空。
- 六个表头改成不可识别文本 → 六条全部 `targetMethod=fallback-column`，数据落在 A/B/C/H/I/J。
- 把目标表改名，使其与 `价格` 表同时含六个表头 → 报错拒绝、未产出文件、未任选其一。

### 16.4 格式保留

26/26 通过。`A1:J1`、`A2:J307`、`A308:J600` 三段的 `NumberFormat`、`Font.Name/Size/Bold`、
`Interior.ColorIndex`、水平/垂直对齐、`WrapText`，以及 `ColumnWidth`/`RowHeight`，
与 B 逐项哈希一致。

### 16.5 `83169ac` 三条改动的定向复核

**隐藏行计数（9/9 通过）。** 夹具源表：第 2 行 `111`、第 3 行 `222`（隐藏）、第 4 行空（隐藏）、
第 5 行 `555`。

| 模式 | rowsRead | rowsHiddenSkipped | rowsWritten | 写入顺序 |
|---|---|---|---|---|
| Visible | 2 | 1 | 2 | 源第 2 行 → 目标 2，源第 5 行 → 目标 3 |
| All | 3 | 0 | 3 | 源 2、3、5 → 目标 2、3、4 |

即：**有数据的隐藏行计入 `rowsHiddenSkipped` 并被跳过；空的隐藏行既不计数也不写入；
写入行集合与顺序未变**（改动只影响计数口径）。

**特殊数值（48 格中 47 格符合文档口径）。** 把每个样例以**文本**写入源表 A..BA 全列
（故不依赖映射器对源列的判断）：`47`、`1E5`、`3.5` → 数值（`1E5` → 100000）；
`0x10`、`NaN`、`Infinity`、`-Infinity` → 保留文本。唯一例外见第 16.6 节第 1 条。

**关闭竞态（未独立复核）。** `app.py` 的 `_closing` / `_schedule_finish` 只由 Codex 自己的
`tests.test_ui_layout` 用例覆盖；我复跑了该套件（51/51 通过），但**没有独立构造竞态**。

### 16.6 非阻断观察

1. **`1,234` 这类字符串会被 Excel 重新解析为数字，并改写目标单元格格式。**
   源表以文本存 `1,234` 时，映射器判定「解析失败、保留文本」也确实是按文本写出的，
   但**赋值给 General 格式的单元格时 Excel 会像手工输入一样再解析一遍**：结果存成数值 `1234`，
   且该单元格的 `NumberFormat` 从 `G/通用格式` 被改成 `#,##0`。同类的还有 `$5` → `5`
   （格式变成 `¥#,##0;[红色]¥-#,##0`）、`12%` → `0.12`（格式变成 `0%`）。
   定向实验（标量赋值与 `Range.Value2 = <数组>` 两种写法结果相同）：同样的 .NET 字符串写进
   `@`（文本）格式的单元格则保持文本、格式不变。

   - **这是写入路径的既有行为，`83169ac` 未引入也未改变它**；五个数值目标列在模板里是
     General 格式，所以任何被 Excel 认作数字的字符串都会走这条路。
   - **现有真实文件未触发**：`fmt.ps1` 的 26 项格式哈希在 306 行真实运行后全部一致，
     说明本轮真实数据里没有这类字符串。
   - **修正我自己在第 16.1 节所述交付复核中的一处说法。** 那份记录（`fbe6de1` 的 HANDOFF）
     写的是「`1,234` 与 `0x10` 被正确拒绝」。该说法对**判定函数**成立，但对**落盘结果**不成立
     ——`1,234` 最终仍是数值。`0x10` 无此问题。
   - 影响面：价格/重量/尺寸列里若出现带千分位、货币符号或百分号的**文本**，数值会被
     重新解释（`12%` 语义改变），并覆盖单元格格式。现有业务文件不产生这种输入。

2. `app.py` 的 `_profile_label_for_target` 按业务文件名 `xpy沃尔玛价格计算.xls` 提示支线 03。
   只驱动「是否切换方案页」，不影响映射结果；文件名变动时是静默降级，不会写错数据。
   与「按工作表名/表头名反查、不按文件名猜」的既定口径以及 `\01\`、`\02\` 两条按目录判定的
   规则风格不一致。Codex 在 `83169ac` 中决定暂不改（改需引入 Excel COM 探测成本），复核认可。

3. 映射摘要的 `targetField` 在两种命中方式下取的不是同一个来源：按表头命中时报告工作表里的
   实际文本（如小写的 `sku(直接从sheet 1导入）`），回退到列字母时报告配置里的字段名
   （如 `SKU(直接从sheet 1导入）`）。只影响摘要展示，不影响写入；`targetMethod` 已能区分二者。

### 16.7 未覆盖

- **未独立复核 `app.py` 的关闭竞态**，只复跑了 Codex 的用例（见 16.5）。
- 未复跑 `build.ps1` / `install.ps1`，未复核打包版与安装版。
- 未覆盖高 DPI、第二台电脑、其他 Excel 版本与位数。
- 未做用户对最终业务产物的人工验收。
- 未穷举真实 B 的全部样式、对象、名称与外部引用；只覆盖写入块、保护区域与非目标工作表。
- 未覆盖主线/Req02 的批量 COM 写入改造（Codex 已列为本轮未处理项）。

### 16.8 复跑方式

```powershell
# 本节 16.2 / 16.3 / 16.4 / 16.5 的独立脚本（未入库，位于 %TEMP%\req03v\）
powershell -NoProfile -ExecutionPolicy Bypass -File verify.ps1     # 26 项，真实 A/B
powershell -NoProfile -ExecutionPolicy Bypass -File boundary.ps1   # 9 项，表头/兜底/歧义
powershell -NoProfile -ExecutionPolicy Bypass -File fmt.ps1        # 26 项，格式保留
powershell -NoProfile -ExecutionPolicy Bypass -File hidden.ps1     # 9 项，隐藏行计数
powershell -NoProfile -ExecutionPolicy Bypass -File edge.ps1       # 特殊数值
powershell -NoProfile -ExecutionPolicy Bypass -File mech.ps1       # 16.6 第 1 条的机制实验
```

仓库内既有套件（回归，全部退出码 0）：`tests/verify_req03.ps1`、`tests/verify_req02.ps1`、
`tests/verify_autofilter.ps1`（`rowsHiddenSkipped=4`）、`verify_mapping.ps1`（match=12 mismatch=0）、
`tests/verify_multirow.ps1 -Rows 372`（4464 格）、`tests/verify_multirow.ps1 -Rows 5 -BlankAt 3`、
`py -m unittest tests.test_path_settings tests.test_ui_layout tests.verify_path_settings`（51/51）。

---

## 17. 上架全流程第④步：EAN 分配（2026-11-27）

### 17.1 被测对象

`excel_ean.ps1`（新增）与 `app.py` 的链页第④步编排。契约见 `PROJECT.md` 顶部 C18。

### 17.2 运行方式与结果

```
tests/verify_ean.ps1 -Rows 3  -Extra 2    29/29，EXIT=0
tests/verify_ean.ps1 -Rows 50 -Extra 5    29/29，EXIT=0
py -m unittest discover -s tests -p "test_*.py"    131/131
```

两档规模各 29 项断言全部通过；全量 unittest 131 项通过。

### 17.3 覆盖的四个场景

| 场景 | 断言要点 | 结果 |
|---|---|---|
| A 正常分配（富余 2 条） | `eanUsed=N`、`eanRemaining=2`；`G7:G(6+N)` 逐格等于前 N 条且为文本；`G4` 表头未变；C 只剩 2 条且顺序不变；备份恰好 1 份且仍含全部 N+2 条 | 通过 |
| B 文件 C 少一条 | 退出码 1、`errorCode=EAN_INSUFFICIENT`、`message` 逐字等于需求文案；`G` 区间全空；C 行数未变；**未生成备份** | 通过 |
| C 目标区间已有值 | 退出码 1、错误信息含「已有值」；原 `Product ID` 未被覆盖；C 未被消耗 | 通过 |
| D 同一输出里有更早批次 | 第二批从第 10 行（N=3）追加；第④步只填 7..9 行；第二批 `Product ID` 全空、SKU 完好 | 通过 |

### 17.4 界面

链页 5 行路径框（A / 上架模板 B / 文件 C / 价格计算模板 B / 输出文件），900×760 实拍无重叠；
缺省状态栏「请补全文件 A、文件 B、文件 C 和价格计算模板 B」，三个未填项显示红框。

### 17.5 未覆盖

- 回滚分支（C 已保存、输出保存失败 → 用备份恢复 C）无法在不注入故障的前提下稳定复现；
  代码路径为 `rollback=restored|failed`，故障时会在会话日志与 JSON 中显式出现。
- 文件 C 为 `.xls` 的实机验证（脚本按 `Save()` 兼容，实测只在 `.xlsx` 上做过）。
- 真实 306 行业务产物的用户人工验收。

---

## 18. 方案改名与下拉重排（T110，2026-11-27）

### 18.1 被测对象

`app.py` 的方案标签常量与下拉顺序、`excel_mapper.ps1` 的方案名文案、`ParallelOutputModeDialog` 的追加说明。契约见 `PROJECT.md` 顶部 C19。

本次是**显示名变更**，不涉及映射逻辑、写入范围或 Excel 交互，因此验证重点在「无一遗漏、无副作用」，而不是产物逐格比对。

### 18.2 改名与顺序

| 位置 | 名称 | 内部 code |
|---|---|---|
| 1 | 上架全流程 | `Chain01_03_04` |
| 2 | 自定义SKU/物流数据 | `Combo02_05` |
| 3 | 商品基础数据 | `Mainline` |
| 4 | 获取价格数据 | `Req03` |
| 5 | 上传价格数据 | `Req04` |
| 6 | 自定义SKU | `Req02` |
| 7 | 物流数据 | `Req05` |

### 18.3 运行方式与结果

```powershell
py -m unittest discover -s tests -p "test_*.py"     # 131/131
py tests/verify_path_settings.py                    # 9/9
py tests/verify_ui_integration.py                   # 8/8（真实 Excel）
tests/verify_ean.ps1 -Rows 3 -Extra 2               # PASSED
tests/verify_req04.ps1                              # EXIT=0
tests/verify_req05.ps1                              # EXIT=0
```

### 18.4 覆盖点

| 项 | 断言方式 | 结果 |
|---|---|---|
| 下拉七项顺序 | `test_parallel_fill` 断言 `profile_combo["values"]` 与约定列表**逐项相等** | 通过 |
| 默认页 | 无有效 `last_profile` 时 `profile_var` 为首项；`verify_path_settings` 的无效 code 回退用例同步改为「上架全流程」 | 通过 |
| 旧配置兼容 | 131 项单测中的路径/常量/店铺记忆用例全部按内部 code 读取，改名前后的 `settings.json` 互通 | 通过 |
| 文案无旧名残留 | 遍历主窗口全部控件 `text`，旧名命中数为 **0**；合并页标题为「① 自定义SKU」「② 物流数据」 | 通过 |
| 下拉不截断 | 实测「自定义SKU/物流数据」113px，`width=24` 容量约 184px | 通过 |
| 说明文案 | 弹窗改为「紧接已有数据末行追加」，与 `existingLastRow + 1` 实现一致 | 通过 |

### 18.5 顺带发现并修复的既有缺陷

`tests/verify_req04.ps1` 在本次改动**之前**即为 EXIT=1：它仍按 T108 之前的「隔三行」写期望（首次起点 13、追加起点 319、目标行 `index + 13`、空档 319–321 应为空），而实现已改为 `existingLastRow + 1`。已按现行契约同步为 10 / 315 / 316 / `index + 10` / `index + 316`，并把「空档为空」反向改成「追加首行必须紧贴末行」。修复后 EXIT=0，`firstStart=10`、`appendStart=316`。

### 18.6 未覆盖

- 高 DPI（125%/150%）下的下拉宽度与文字截断仍只有 100% 实测。
- 用户对改名后界面文案的人工验收（「商品基础数据」「获取价格数据」等业务叫法是否符合习惯）。
