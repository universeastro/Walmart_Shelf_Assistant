# 程序可移植性检测报告（T128）

日期：2026-11-27
目标：检查打包移植到其他主机后程序能否正常运行。

## 一、检测结论

**可移植性通过**。检测出 2 处真实缺陷并已修复；修复后静态检测 17/17 通过，打包产物重新构建并冒烟启动成功。

## 二、发现并修复的缺陷

### 缺陷 1：残留过时的 `WalmartShelfAssistant.spec` 漏打包 `excel_ean.ps1`

- **现象**：工作目录残留一个 Sep 21 生成的 `WalmartShelfAssistant.spec`，其 `datas` 只含 `excel_mapper.ps1`，**没有 `excel_ean.ps1`**。若有人直接 `pyinstaller WalmartShelfAssistant.spec` 打包，会漏掉 EAN 脚本，导致「上架全流程」第④步（EAN 分配）在目标机上报「脚本不存在」。
- **本质**：`.gitignore` 已把 `*.spec` 排除（注释明确它是 build.ps1 每次重新生成的中间产物），但这个旧文件残留在工作目录，与 build.ps1 的正确参数发生了漂移。
- **修复**：删除残留 spec 文件。`build.ps1` 与 `build-win7.ps1` 都通过 `--add-data "excel_ean.ps1;."` 命令行参数打包，每次会重新生成正确 spec，统一走脚本即可。

### 缺陷 2：`install.ps1` 漏了 `excel_ean.ps1` 的存在性校验

- **现象**：install.ps1 只校验 `excel_mapper.ps1` 和 `app_icon.ico` 是否在产物里，**没校验 `excel_ean.ps1`**。若产物缺 EAN 脚本，install 会照常安装，程序装好后跑到链任务最后一步才报错。
- **修复**：在 install.ps1 补上 `_internal\excel_ean.ps1` 的存在性检查，缺失时 fail-fast 提示重跑 build.ps1。

## 三、静态检测结果（`tests/portability_check.py`）

**17/17 通过**：

| 检查项 | 结果 |
|---|---|
| build.ps1 / build-win7.ps1 都打包两个 ps1 | ok |
| build.ps1 校验产物含 excel_ean.ps1 | ok |
| spec 一致性（无漂移） | ok（删除残留后） |
| APP_DIR 用 `__file__` 相对解析 | ok |
| SETTINGS_PATH 用 LOCALAPPDATA 环境变量 | ok |
| app.py 无硬编码绝对路径 | ok |
| excel_mapper.ps1 / excel_ean.ps1 无硬编码路径 | ok |
| requirements.txt 仅 windnd（唯一第三方依赖） | ok |
| check-win7.ps1 / cmd / docs/WIN7.md 就位 | ok |
| app.py 通过 powershell.exe -File 调用 | ok |
| dist 产物含 excel_ean.ps1 | ok |

## 四、运行时验证

### 1. 两个 PowerShell 脚本独立运行（真实 Excel COM 调用）

通过绝对路径传参、不依赖项目上下文，模拟目标机环境：

| 脚本 | 结果 |
|---|---|
| excel_mapper.ps1（Req02 映射） | code=0 success=True rows=2 |
| excel_ean.ps1（EAN 分配） | code=0 success=True eanUsed=10 remaining=10 |

证明脚本本身具备可移植性——只依赖目标机的 Excel COM + PowerShell，路径全走 `-File` 参数。

### 2. 重新打包并冒烟启动

- `build.ps1` 完整运行成功，产物 `dist/WalmartShelfAssistant/` 含 `excel_mapper.ps1`、`excel_ean.ps1`、`assets/app_icon.ico`、`python314.dll`；
- 冒烟启动 `WalmartShelfAssistant.exe`：**6 秒后进程存活，GUI 正常启动，无启动即崩**。

## 五、目标机运行前提（打包已内置，无需额外安装）

| 依赖 | 说明 |
|---|---|
| Python | 已内置（onedir 打包，`python314.dll` 在 `_internal`） |
| windnd（拖放） | 已内置（唯一第三方依赖） |
| Tcl/Tk（GUI） | 已内置 |
| **Microsoft Excel** | **目标机必须安装**（COM 自动化，WPS 不行） |
| **PowerShell** | 目标机需有（调用映射脚本；Win7 需 PowerShell 5.1） |
| 配置/数据 | 首启自动在 `%LOCALAPPDATA%\WalmartShelfAssistant\settings.json` 创建 |

Win7 兼容：另有 `build-win7.ps1`（Python 3.8.10 x64 + PyInstaller 5.13.2 平铺 onedir）+ `check-win7.ps1`（检查 64 位、UCRT、PowerShell 5.1、Excel COM 注册）。

## 六、遗留提示（如实）

1. **SmartScreen 警告**：exe 未签名，首次在其他主机运行会弹 SmartScreen 警告（build.ps1 已提示），属预期。
2. **Win7 版产物未重新构建**：本次只重跑了现代版 `build.ps1`；`releases/win7-x64/` 仍是 Sep 21 旧产物（同样缺 `excel_ean.ps1`）。若需交付 Win7 版，须重跑 `build-win7.ps1`。
3. **目标机仍需实测**：本机检测验证了脚本独立性与打包产物完整性，但「全新主机首次安装 + 真实 Excel 跑一次全流程」仍需在真实目标机做最终确认（build-win7.ps1 注释也明确写了这一点）。
