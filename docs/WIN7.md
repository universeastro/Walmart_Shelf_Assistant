# Windows 7 SP1 64 位专用包

此包使用 Python 3.8.10 x64、Tcl/Tk 8.6 和 PyInstaller 5.13.2，替代普通版的 Python 3.14。
用于解决旧系统启动时缺少 api-ms-win-core-path-l1-1-0.dll 的兼容问题。
目标电脑无需安装 Python。此包在开发电脑验证后仍需在实际 Win7 电脑验收。

## 使用

1. 解压 WalmartShelfAssistant-Win7-x64.zip，将里面的 WalmartShelfAssistant 整个文件夹保留。
2. 双击 check-win7.cmd 查看环境检查结果。
3. 双击 WalmartShelfAssistant.exe；首次使用重新选择 A、B 和输出路径。
4. 先用样本运行一次，检查生成的 Excel 内容，再处理正式数据。

此旧版打包工具采用平铺目录：python38.dll、excel_mapper.ps1 与 exe 在同一目录，
没有普通版的 _internal 文件夹。这是正常结构。请勿把两个版本混在同一文件夹。

## 目标电脑要求

- Windows 7 SP1 64 位。
- Microsoft Excel 桌面版，能够正常打开工作簿；只有 WPS 不够。
- Windows PowerShell 5.1。Win7 自带 2.0，通常需要安装 Windows Management Framework 5.1，
  按微软说明先安装所需 .NET Framework（4.5.2 或更新），安装后重启。
- Universal C Runtime（KB2999226 或包含该组件的后续更新）。
- Python 3.8 在 Win7 上需要系统更新 KB2533623 或包含该修复的后续更新；
  若提示其他系统运行库缺失，按具体错误检查 Windows 更新，
  不要从第三方 DLL 网站单独下载 DLL。

check-win7.cmd 只检查系统位数、UCRT 文件存在性、PowerShell 版本和 Excel COM 注册，不检查所有系统补丁，
也不替代实际启动和填表测试。旧 Python 已结束支持，此包仅用于现有旧电脑兼容。

微软 WMF 5.1 安装说明：
https://learn.microsoft.com/en-us/powershell/scripting/windows-powershell/wmf/setup/install-configure

Python 3.8 Windows 使用说明：
https://docs.python.org/3.8/using/windows.html

## 开发端重建

安装官方 Python 3.8.10 x64（包含 tkinter 和 pip），使用该解释器执行：

    <Python38路径>\python.exe -m pip install -r requirements-build-win7.txt
    powershell -NoProfile -ExecutionPolicy Bypass -File build-win7.ps1 -PythonPath <Python38路径>\python.exe

产物为 releases/WalmartShelfAssistant-Win7-x64.zip，与普通版 dist 分开。
build-win7.ps1 默认解释器路径为 .venv/win7-python38/python.exe。
普通版 install.ps1 仍安装 dist 中的普通版，不用于安装本兼容包。

## 本地验证（2026-09-21）

- Windows 10 开发机、Python 3.8.10 下运行 README 核心回归：96/96 通过，包含真实 Excel GUI 集成。
- 独立 verify_mapping.ps1：12/12 字段一致。
- 打包后的 exe 已显示主窗口，进程响应正常；使用临时 LOCALAPPDATA 隔离用户配置。
- 检查包内所有 exe/dll/pyd：均为 x64，没有直接导入 api-ms-win-core-path DLL。
- Python 3.8 / Tk 8.6 批量界面测试时出现窗口销毁后的 ThemeChanged 提示，测试结果仍为 OK。
- 未在 Windows 7 实机测试。PyInstaller 5.13.2 的说明为 Win7 应可运行、官方支持范围为 Win8+；
  本包应作为 Win7 兼容候选，在目标电脑完成启动与填表验收后再用于正式任务。
