# Walmart XLSX 自动化工作流

本项目把选品表转换为 Walmart 商品上架模板、物流模板和自定义 SKU 表。它采用确定性规则处理 SKU、EAN、价格、尺寸、重量和模板坐标，并把 ERP 敏感词扫描设为正式输出前的强制关卡。

底层 Excel MCP 源码固定在 `third_party/excel-mcp-server-upstream`，业务代码位于 `src/walmart_xlsx_automation`。当前业务工作流不修改上游源码。

## 安全边界

- 原始输入和母版只读，所有工作簿先复制后修改。
- 商品模板仅允许修改 `Product Content And Site Exp` 登记列。
- 物流模板仅允许修改 `Precise Delivery` 的 D:G。
- 使用 OOXML 定向补丁，不通过 openpyxl 保存 Walmart 模板。
- 敏感词结果未通过时，`build` 命令直接阻断。
- 每个输出重新打开并逐字段回读。
- 除目标工作表外，所有 ZIP/XML 部件必须与母版内容哈希一致。
- EAN 分配使用 SQLite 事务，重复运行不会为同一 SKU 更换号码。

## 目录

```text
config/                         商家参数、模板注册表、ERP选择器
src/walmart_xlsx_automation/    工作流源码
scripts/                        安装、运行、价格重算、测试脚本
templates/                      从原目录复制的只读母版
tests/                          单元测试和黄金回归
fixtures/private/               私有黄金样本，已被 Git 忽略
jobs/                           每次运行的中间结果和审计记录
third_party/                    固定版本的 Excel MCP 上游源码
```

## 安装

普通离线功能：

```powershell
Set-Location D:\codex
.\scripts\setup.ps1
```

同时安装 ERP 浏览器自动化：

```powershell
.\scripts\setup.ps1 -WithErp
```

`scripts\run.ps1` 会优先使用项目的 `.venv`，若不存在则使用系统 `python`。

## 第一步：只读预检

程序将商家参数、模板坐标和模板目录绑定为一个用户档案，避免不同用户的文件被混用。
先列出并校验当前三位用户档案：

```powershell
.\scripts\run.ps1 profiles --validate
```

可用档案为 `xpy`、`bhf0907` 和 `mzz_home`。日常运行优先使用 `--profile`：

```powershell
.\scripts\run.ps1 preview `
  --input 'C:\path\选品.xls' `
  --job-dir 'jobs\20260907-001' `
  --profile xpy
```

原有的 `--settings`、`--registry` 和 `--template-dir` 参数仍然支持自定义用户，但不能与
`--profile` 混用。使用档案创建的任务目录会锁定档案，后续阶段若换成其他用户档案会直接停止。

输出 `preview.csv` 和 `audit.json`。所有排除记录都会显示原因，例如父级占位、内容不完整、价格缺失、重量无效或图片缺失。默认还会拦截少于 3 张图片、非法图片链接、非英文标题/描述/五点，以及同父级重复颜色。

## 第二步：生成扫描文件和价格输入

如果选品表已经包含标题、长描述和五点：

```powershell
.\scripts\run.ps1 prepare `
  --input 'C:\path\选品.xls' `
  --job-dir 'jobs\20260907-001' `
  --profile xpy
```

如果需要自动生成文案，先设置 `OPENAI_API_KEY`，然后增加：

```text
--content-provider openai --model gpt-5-mini
```

`prepare` 输出：

- `scan_rounds\round_01\违规词排查.xlsx`
- `scan_rounds\round_01\content.json` 与 `scan_manifest.json`
- `working\content.json`，作为构建时的受检文案快照
- `working\price_input.csv`
- `working\自定义.xls`
- `preview.csv`
- `audit.json`

`scan_manifest.json` 记录轮次、扫描文件 SHA-256、文案 SHA-256 和每行 SKU。ERP
命令只接受名为 `违规词排查.xlsx` 且哈希与该清单一致的文件。

## 第三步：价格表重算

此步骤必须在普通 Windows 桌面 PowerShell 中执行，以便 Excel COM 获得交互式登录会话：

```powershell
.\scripts\recalculate_price.ps1 `
  -TemplatePath '.\templates\XPY沃尔玛价格计算.xls' `
  -InputCsv '.\jobs\20260907-001\working\price_input.csv' `
  -OutputPath '.\jobs\20260907-001\working\XPY沃尔玛价格计算-重算.xls'
```

脚本只清理并填写价格表副本的输入列，然后调用 Excel 完整重算。原价格模板不会被覆盖。

## 第四步：ERP 敏感词扫描

第一次使用需要在持久浏览器配置中人工完成 SSO 登录和验证码。之后运行：

```powershell
.\scripts\run.ps1 erp-scan `
  --file '.\jobs\20260907-001\scan_rounds\round_01\违规词排查.xlsx' `
  --profile xpy `
  --round 1 `
  --profile-dir '.\jobs\erp-profile' `
  --output-dir '.\jobs\20260907-001\scan_rounds\round_01'
```

适配器上传指定扫描文件，保存结果截图、页面原始结果和 `scan_result.json`。风险等级顺序与阈值在 `config/default.json` 中配置。大于 C 的记录会阻断最终输出；最多自动处理轮数为 3，超过后进入人工复核。

由于 ERP 登录页存在验证码，首次登录不能由程序绕过。登录后需要根据实际结果表确认一次 `config/erp_selectors.json` 中的选择器。

如果结果中存在风险等级大于 C 的内容，先执行定向改写：

```powershell
.\scripts\run.ps1 rewrite `
  --scan-result '.\jobs\20260907-001\scan_rounds\round_01\scan_result.json' `
  --content-source '.\jobs\20260907-001\working\content.json' `
  --job-dir '.\jobs\20260907-001' `
  --profile xpy `
  --model gpt-5-mini
```

此命令只允许修改 `product_name`、`description` 和 `bullet_1` 至 `bullet_5`，输出
`working\content_round_02.json`。如果 ERP 页面结果不能唯一定位 SKU 和字段，命令会停止，
需要在 `scan_result.json` 对应记录中补充 `sku` 和 `field`，不会猜测或误改。

使用改写内容生成第 2 轮扫描文件：

```powershell
.\scripts\run.ps1 prepare `
  --input 'C:\path\选品.xls' `
  --job-dir 'jobs\20260907-001' `
  --profile xpy `
  --content-source '.\jobs\20260907-001\working\content_round_02.json' `
  --content-format json `
  --scan-round 2
```

然后使用 `erp-scan --round 2` 再扫。最多 3 轮：第 1、2 轮不通过可改写；第 3 轮仍有
大于 C 的内容会进入 `MANUAL_REVIEW`，程序不再自动改写，也不会生成正式模板。

## 第五步：正式生成

```powershell
.\scripts\run.ps1 build `
  --input 'C:\path\选品.xls' `
  --job-dir 'jobs\20260907-001' `
  --profile xpy `
  --scan-result '.\jobs\20260907-001\scan_rounds\round_01\scan_result.json' `
  --content-source '.\jobs\20260907-001\working\content.json' `
  --content-format json `
  --ean-pool '.\templates\WAL_EAN_50_1765753870741_44438888.xlsx' `
  --price-source '.\jobs\20260907-001\working\XPY沃尔玛价格计算-重算.xls' `
  --price-format price-workbook `
  --output-prefix '9.7'
```

`--output-prefix` 可省略，默认使用当天的 `MM.DD`。需要复现历史日期时，可使用
`--run-date 2026-09-08`；显式的 `--output-prefix` 优先级更高。

构建命令会同时校验扫描工作簿哈希和文案哈希。只有当前文案与 ERP 实际送检版本一致且
扫描状态为 `APPROVED` 且扫描文件、扫描文案和对应 SHA-256 证据完整匹配时，才会写正式文件。成功后，`jobs\20260907-001\output` 包含
商品模板、物流模板、自定义 SKU 表、EAN 分配表、标记已占用 EAN 的副本和 `manifest.json`。原始 EAN 池不会被修改。根目录的
`audit.json` 记录所有输入/输出哈希、数量和关卡事件。测试目录中的空风险 JSON 只用于
黄金回归，不能作为生产审批证据。

## 检查

```powershell
.\scripts\check.ps1
```

当前真实 9.7 黄金回归覆盖 372 条输入、61 条父级占位和 306 条最终商品。详细状态见 `docs/IMPLEMENTATION_STATUS.md`。

另一位用户的 BHF0907 手工样本已登记为独立档案 `bhf0907`：`config/bhf0907.json`、
`config/templates_bhf0907.json` 和 `templates/bhf0907`。只读检查结果及当前缺失输入见
`docs/USER_TEST_BHF0907.md`。

MZZ 家居用户的 8.20、8.28、9.4 三批手工样本也已登记为档案 `mzz_home`：`config/mzz_home.json`、
`config/templates_mzz_home.json` 和 `templates/mzz`。运行时使用 `--batch-prefix MZZ0820`、
`MZZ0828` 或 `MZZ0904`。三批验收结果见 `docs/USER_TEST_MZZ_HOME.md`。
