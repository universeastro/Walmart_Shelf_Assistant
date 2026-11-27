"""可移植性检测（T128）：验证打包移植到其他主机后能正常运行。

检查维度：
1. 打包清单完整性：build.ps1 / build-win7.ps1 是否都打包了 excel_mapper.ps1 与 excel_ean.ps1；
2. spec 一致性：WalmartShelfAssistant.spec 若存在，是否与 build.ps1 的 --add-data 一致（历史漂移检测）；
3. 路径解析：app.py 的 APP_DIR/MAPPER/EAN_MAPPER/SETTINGS_PATH 是否用相对/环境路径而非硬编码；
4. 外部依赖：运行时是否只依赖 windnd + 标准库 + 系统 Excel/PowerShell（无绝对路径、无第三方运行时文件）；
5. 脚本独立性：excel_mapper.ps1 / excel_ean.ps1 是否无硬编码路径（路径全走 -File 参数）；
6. 环境兼容检查脚本存在：check-win7.ps1 / check-win7.cmd 是否就位。

本脚本只做静态检查（不启动 GUI、不跑 Excel），真实映射验证由 verify_*.ps1 与 probe_* 覆盖。
用法：py -3 tests/portability_check.py   退出码 0 = 全部通过。
"""

from __future__ import annotations

import re
import subprocess
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

ROOT = Path(__file__).resolve().parent.parent
RESULTS: list[tuple[str, bool, object]] = []


def check(name: str, cond: bool, detail=None) -> bool:
    RESULTS.append((name, bool(cond), detail))
    return bool(cond)


def read(p: Path) -> str:
    return p.read_text(encoding="utf-8-sig", errors="replace")


def main() -> int:
    # ── 1. 打包脚本是否都打包了两个 ps1 ────────────────────────────────
    build = read(ROOT / "build.ps1")
    build7 = read(ROOT / "build-win7.ps1")
    check("build.ps1 打包 excel_mapper.ps1",
          "excel_mapper.ps1;." in build, None)
    check("build.ps1 打包 excel_ean.ps1",
          "excel_ean.ps1;." in build, None)
    check("build-win7.ps1 打包 excel_mapper.ps1",
          "excel_mapper.ps1;." in build7, None)
    check("build-win7.ps1 打包 excel_ean.ps1",
          "excel_ean.ps1;." in build7, None)
    check("build.ps1 校验产物里含 excel_ean.ps1",
          "_internal\\excel_ean.ps1" in build or "_internal/excel_ean.ps1" in build, None)

    # ── 2. spec 一致性（若被 .gitignore 排除，属中间产物，不判失败，只提示）──
    spec = ROOT / "WalmartShelfAssistant.spec"
    if spec.is_file():
        spec_text = read(spec)
        has_ean = "excel_ean.ps1" in spec_text
        check("spec 文件包含 excel_ean.ps1（若直接 pyinstaller *.spec 打包）", has_ean,
              "spec 存在但缺 excel_ean.ps1——这是历史漂移，建议删除残留 spec，统一走 build.ps1" if not has_ean else None)
    else:
        check("无残留 spec 文件（统一走 build.ps1）", True, None)

    # ── 3. app.py 路径解析 ─────────────────────────────────────────────
    app = read(ROOT / "app.py")
    check("APP_DIR 用 __file__ 相对解析（非硬编码）",
          "APP_DIR = Path(__file__).resolve().parent" in app, None)
    check("SETTINGS_PATH 用 LOCALAPPDATA 环境变量（非硬编码）",
          'os.environ.get("LOCALAPPDATA")' in app, None)
    # 硬编码盘符路径检测（绝对路径写死到 D:\ / C:\ 等）
    hardcoded = re.findall(r'["\']([A-Za-z]:\\\\[^"\']{3,})["\']', app)
    # 过滤掉正常的注释/文档字符串里的示例
    check("app.py 无硬编码绝对路径", not hardcoded,
          hardcoded[:5] if hardcoded else None)

    # ── 4. 两个 ps1 无硬编码路径 ───────────────────────────────────────
    mapper = read(ROOT / "excel_mapper.ps1")
    ean = read(ROOT / "excel_ean.ps1")
    m_hard = re.findall(r'["\']([A-Za-z]:\\\\[^"\']{3,})["\']', mapper)
    e_hard = re.findall(r'["\']([A-Za-z]:\\\\[^"\']{3,})["\']', ean)
    check("excel_mapper.ps1 无硬编码绝对路径", not m_hard, m_hard[:5] if m_hard else None)
    check("excel_ean.ps1 无硬编码绝对路径", not e_hard, e_hard[:5] if e_hard else None)

    # ── 5. 运行时依赖清单 ──────────────────────────────────────────────
    req = read(ROOT / "requirements.txt")
    check("requirements.txt 仅 windnd（唯一第三方运行时依赖）",
          "windnd" in req and len([l for l in req.splitlines() if l.strip() and not l.startswith("#")]) == 1,
          req.strip())

    # ── 6. 环境检查脚本就位 ────────────────────────────────────────────
    check("check-win7.ps1 存在", (ROOT / "check-win7.ps1").is_file(), None)
    check("check-win7.cmd 存在", (ROOT / "check-win7.cmd").is_file(), None)
    check("docs/WIN7.md 存在（build-win7 引用的 README）", (ROOT / "docs" / "WIN7.md").is_file(), None)

    # ── 7. 目标机系统依赖说明（app 需要 Excel COM + PowerShell）────────
    # 只做静态确认：app.py 用 subprocess 调 powershell.exe，靠 COM 调 Excel。
    check("app.py 调用 powershell.exe（-File 方式）",
          '"powershell.exe"' in app and "-File" in app, None)

    # ── 8. 已构建产物现状（如实报告，不判失败——产物可随时重建）────────
    dist_internal = ROOT / "dist" / "WalmartShelfAssistant" / "_internal"
    if dist_internal.is_dir():
        has_ean_in_dist = (dist_internal / "excel_ean.ps1").is_file()
        check("现有 dist 产物含 excel_ean.ps1（否则需重跑 build.ps1）",
              has_ean_in_dist,
              "dist 产物缺 excel_ean.ps1（Sep 21 旧构建，重跑 build.ps1 即可）" if not has_ean_in_dist else None)
    else:
        check("dist 未构建（首次运行 build.ps1 会生成）", True, None)

    passed = sum(1 for _, ok, _ in RESULTS if ok)
    print("=" * 72)
    for name, ok, detail in RESULTS:
        flag = "  ok  " if ok else " FAIL "
        print(f"{flag} {name}")
        if detail is not None:
            print(f"        -> {detail}")
    print("=" * 72)
    print(f"{passed}/{len(RESULTS)} 项通过")
    return 0 if passed == len(RESULTS) else 1


if __name__ == "__main__":
    raise SystemExit(main())
