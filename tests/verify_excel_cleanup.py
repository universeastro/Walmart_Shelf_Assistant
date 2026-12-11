"""C44 黑箱验证：清扫脚本只清「本批之后」出现的 Excel，且能真正清掉自动化实例。

用一次真实的 Excel COM 启动来验证两件事：
1. 起始时间晚于该实例时，清扫不得动它（用户自己开的表格必须原样保留）；
2. 起始时间早于该实例时，清扫必须把它结束（填充留下的自动化实例不能过夜）。

用法：py -3.14 tests/verify_excel_cleanup.py   → 退出码 0 表示通过。
注意：会真实启动并结束一个隐藏 Excel，需本机安装 Microsoft Excel。
"""

import subprocess
import sys
import time
from datetime import datetime, timedelta
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from app import build_excel_sweep_command  # noqa: E402

POWERSHELL = ["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command"]
EXCEL_COUNT = POWERSHELL + [
    "@(Get-CimInstance Win32_Process -Filter \"Name='EXCEL.EXE'\").Count"
]
START_HIDDEN_EXCEL = POWERSHELL + [
    "$excel = New-Object -ComObject Excel.Application; "
    "$excel.Visible = $false; Start-Sleep -Seconds 25"
]


def run(args, timeout=30):
    return subprocess.run(
        args,
        capture_output=True,
        text=True,
        timeout=timeout,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
    )


def excel_count():
    result = run(EXCEL_COUNT)
    lines = (result.stdout or "").strip().splitlines()
    try:
        return int(lines[-1].strip())
    except (IndexError, ValueError):
        return -1


def main():
    before = excel_count()
    if before < 0:
        print("FAIL 无法读取 EXCEL 进程数")
        return 1

    starter = subprocess.Popen(
        START_HIDDEN_EXCEL, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0)
    )
    try:
        deadline = time.time() + 20
        while time.time() < deadline and excel_count() <= before:
            time.sleep(0.4)
        started_at = datetime.now()
        if excel_count() <= before:
            print("FAIL 未能启动隐藏 Excel 实例（本机可能未安装 Excel）")
            return 1

        # 1) since 晚于该实例：必须原样保留
        run(build_excel_sweep_command(started_at + timedelta(seconds=5)))
        time.sleep(0.5)
        kept = excel_count()
        keep_ok = kept > before

        # 2) since 早于该实例：必须清掉
        run(build_excel_sweep_command(started_at - timedelta(minutes=1)))
        time.sleep(1.0)
        cleaned = excel_count()

        print(f"起始实例数={before}  保留检查={kept}  清理后={cleaned}")
        print(("PASS" if keep_ok else "FAIL") + " 早于本批的 Excel 不被清扫")
        print(("PASS" if cleaned == before else "FAIL") + " 本批之后的 Excel 实例被清扫")
        return 0 if keep_ok and cleaned == before else 1
    finally:
        try:
            starter.kill()
        except Exception:
            pass


if __name__ == "__main__":
    sys.exit(main())
