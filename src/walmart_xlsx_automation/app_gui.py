"""GUI entry point (Gooey) for the Walmart listing automation app.

Wraps the practical commands as a Chinese desktop GUI:
  - 一键运行  (run: identify inputs by worksheet format and generate outputs)
  - 校验批次  (verify a completed batch folder)
  - 识别格式  (identify every workbook's role in a directory)

All three delegate to the shared CLI (cli.main), so behavior stays identical
to the console version.  Advanced console commands (prepare/build/erp-scan/
rewrite) remain available via `py -m walmart_xlsx_automation`.

GUI-specific behavior (only when Gooey relaunches us as its worker, i.e.
GOOEY=1 in the environment):
  - when several workbooks in the input directory match the selection role,
    a picker dialog lets the user choose the batch's selection table;
  - a failed run shows a dialog with the real error output instead of
    Gooey's empty "Uh oh" modal.
"""
from __future__ import annotations

import argparse
import contextlib
import io
import json
import multiprocessing
import os
import sys
from pathlib import Path

from gooey import Gooey, GooeyParser

from walmart_xlsx_automation import cli

_LAST_OUTPUT = ""


def _base_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parents[2]


def _dbg(msg: str) -> None:
    """Diagnostic breadcrumbs for the frozen Gooey completion chain."""
    try:
        base = (
            Path(sys.executable).resolve().parent
            if getattr(sys, "frozen", False)
            else Path(__file__).resolve().parents[2]
        )
        (base / "logs").mkdir(exist_ok=True)
        with (base / "logs" / "gooey_debug.log").open("a", encoding="utf-8") as handle:
            handle.write(msg + "\n")
    except Exception:
        pass


def _patch_gooey_launcher() -> None:
    """Gooey 1.0.8.1 relaunches its worker with
    ``Popen(command.encode(fsencoding), shell=True)``.  Python 3.14 forbids
    bytes args on Windows (and older Pythons would hand CreateProcessA
    UTF-8 bytes that garble Chinese paths on GBK systems).  Pass the Unicode
    command string directly instead.
    """
    try:
        import subprocess
        from threading import Thread

        from gooey.gui.processor import ProcessController

        def _run(self, command):
            self.wasForcefullyStopped = False
            env = os.environ.copy()
            env["GOOEY"] = "1"
            env["PYTHONIOENCODING"] = self.encoding
            _dbg(f"run_called shell={self.shell_execution} cmd={command!r}")
            self._process = subprocess.Popen(
                command,
                stdout=subprocess.PIPE,
                stdin=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                shell=self.shell_execution,
                env=env,
            )
            Thread(target=self._forward_stdout, args=(self._process,)).start()

        ProcessController.run = _run

        _orig_forward = ProcessController._forward_stdout

        def _forward_stdout(self, process):
            _dbg("fwd_start")
            try:
                _orig_forward(self, process)
                _dbg("fwd_end")
            except Exception as exc:
                _dbg(f"fwd_exc {exc!r}")

        ProcessController._forward_stdout = _forward_stdout
    except Exception:
        pass


_patch_gooey_launcher()


def _profile_choices() -> list[str]:
    path = _base_dir() / "config" / "profiles.json"
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        return [""] + sorted(data.get("profiles", {}).keys())
    except Exception:
        return [""]


def _pick_selection(input_dir: Path) -> Path | None:
    """GUI picker when several workbooks in the input directory match the
    selection role.  Returns the chosen file, or None when there is nothing
    to disambiguate.  Cancelling the dialog aborts the run.
    """
    try:
        from walmart_xlsx_automation.identification import identify, load_roles
        from walmart_xlsx_automation.io.workbooks import OLE_MAGIC

        roles = load_roles(_base_dir() / "config" / "workbook_roles.json")
        candidates = []
        for path in sorted(input_dir.iterdir()):
            # Per-file identification: one unrecognizable workbook must not
            # hide the picker from the real selection candidates.
            if not path.is_file() or ".tmp." in path.name:
                continue
            try:
                with path.open("rb") as handle:
                    magic = handle.read(8)
                if magic[:2] != b"PK" and magic != OLE_MAGIC:
                    continue
                if identify(path, roles).role == "selection":
                    candidates.append(path)
            except Exception:
                continue
        if len(candidates) < 2:
            return None
        import wx

        app = wx.App(False)
        dialog = wx.SingleChoiceDialog(
            None,
            "输入目录里有多个选品表格式的文件，请选择本批次要使用的那张表：",
            "选择选品表",
            [path.name for path in candidates],
            wx.CHOICEDLG_STYLE,
        )
        dialog.SetSelection(0)
        picked = dialog.ShowModal() == wx.ID_OK
        index = dialog.GetSelection()
        dialog.Destroy()
        try:
            app.Destroy()
        except Exception:
            pass
        if not picked:
            _write_utf8("已取消：未选择选品表，本次运行中止。\n")
            raise SystemExit(2)
        return candidates[index]
    except SystemExit:
        raise
    except Exception:
        # Picker is a convenience: on any failure fall back to the normal
        # strict identification, which reports the ambiguity itself.
        return None


def _write_utf8(text: str) -> None:
    """Write worker output as UTF-8 bytes straight to the OS pipe.

    The PyInstaller windowed bootloader defaults its std streams to the
    locale codepage (GBK), TextIOWrapper.reconfigure is not reliable there,
    and Gooey decodes our output as UTF-8 -- so encode explicitly and write
    past the wrapper's encoder.
    """
    for stream in (sys.stdout, sys.stderr):
        try:
            if stream is not None and hasattr(stream, "reconfigure"):
                stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
    try:
        buffer = sys.stdout.buffer
        buffer.write(text.encode("utf-8", errors="replace"))
        buffer.flush()
        return
    except Exception:
        pass
    try:
        sys.stdout.write(text)
    except Exception:
        pass


def _run_cli(argv: list[str]) -> int:
    """Run cli.main, keeping its output for Gooey's console pane and for the
    failure dialog while also passing it through unchanged."""
    global _LAST_OUTPUT
    captured = io.StringIO()
    try:
        with contextlib.redirect_stdout(captured), contextlib.redirect_stderr(captured):
            code = cli.main(argv)
    except Exception:
        import traceback

        traceback.print_exc(file=captured)
        code = 2
    text = captured.getvalue()
    _LAST_OUTPUT = text
    _write_utf8(text)
    return int(code)


def _show_error_dialog() -> None:
    """Show the real error output; Gooey's own failure modal carries no text."""
    try:
        import wx

        text = _LAST_OUTPUT.strip()
        if not text:
            return
        lines = text.splitlines()
        body = "\n".join(lines[-15:])
        app = wx.App(False)
        dialog = wx.MessageDialog(
            None, body, "运行失败", wx.OK | wx.ICON_ERROR | wx.STAY_ON_TOP
        )
        dialog.ShowModal()
        dialog.Destroy()
        try:
            app.Destroy()
        except Exception:
            pass
    except Exception:
        pass


@Gooey(
    program_name="沃尔玛上架助手",
    program_description=(
        "按工作表格式识别文件（无需关心文件名），自动生成目标表格，\n"
        "并按“月日+表格内容”规则命名（如 0908商品上架.xlsx）"
    ),
    default_size=(780, 640),
    language="walmart_zh",
    language_dir=str(_base_dir() / "config"),
    show_success_modal=True,
    show_failure_modal=False,
    sidebar_title="操作",
)
def main() -> None:
    parser = GooeyParser(description="请选择要执行的操作")
    sub = parser.add_subparsers(dest="command", required=True)

    run = sub.add_parser("run", prog="一键运行", help="一键运行：识别模板格式并生成目标文件")
    run_args = run.add_argument_group("参数")
    run_args.add_argument(
        "--input-dir", required=True, widget="DirChooser",
        help="你提供的模板/输入文件所在目录（选品表、EAN池、价格计算、上架/物流/自定义/排查模板）",
    )
    run_args.add_argument(
        "--job-dir", required=True, widget="DirChooser",
        help="任务工作目录（存放中间产物与最终输出）",
    )
    run_args.add_argument(
        "--profile", choices=_profile_choices(), default="",
        help="用户 profile（留空使用默认 XPY 配置）",
    )
    run_args.add_argument(
        "--run-date", help="输出前缀日期 MMDD（默认今天，如 0908）",
    )
    run_args.add_argument(
        "--content-source", widget="FileChooser", default="",
        help="内容源 JSON（选品表缺少英文文案时使用，可选）",
    )
    run_args.add_argument(
        "--yes", action="store_true",
        help="自动确认价格重算（需要本机已安装 Excel）",
    )
    run_args.add_argument(
        "--scan", action="store_true",
        help="进行违规词排查（不勾选则跳过排查，排查结果文件仅含标头）",
    )
    # Hidden flag: filled in by the selection picker (or advanced console
    # runs); never rendered as a widget.
    run_args.add_argument(
        "--selection-file", default="", gooey_options={"visible": False},
        help=argparse.SUPPRESS,
    )

    verify = sub.add_parser("verify", prog="校验批次", help="校验已完成批次（选品表 + 生成结果放在同一目录）")
    verify_args = verify.add_argument_group("参数")
    verify_args.add_argument(
        "directory", widget="DirChooser", help="批次目录",
    )

    identify = sub.add_parser("identify", prog="识别格式", help="识别目录中每个文件的格式角色")
    identify_args = identify.add_argument_group("参数")
    identify_args.add_argument(
        "target", widget="DirChooser", help="要识别的文件或目录",
    )

    args = parser.parse_args()
    in_gooey_worker = os.environ.get("GOOEY") == "1"
    argv = [args.command]
    if args.command == "run":
        argv += ["--input-dir", args.input_dir, "--job-dir", args.job_dir]
        if args.profile:
            argv += ["--profile", args.profile]
        if args.run_date:
            argv += ["--run-date", args.run_date]
        if args.content_source:
            argv += ["--content-source", args.content_source]
        if args.yes:
            argv += ["--yes"]
        argv += ["--scan"] if args.scan else ["--no-scan"]
        if args.selection_file:
            argv += ["--selection-file", args.selection_file]
        elif in_gooey_worker:
            chosen = _pick_selection(Path(args.input_dir))
            if chosen is not None:
                argv += ["--selection-file", str(chosen)]
    elif args.command == "verify":
        argv += [args.directory]
    elif args.command == "identify":
        argv += [args.target]
    code = _run_cli(argv)
    if code != 0 and in_gooey_worker:
        _show_error_dialog()
    raise SystemExit(code)


if __name__ == "__main__":
    multiprocessing.freeze_support()
    # Best effort: align the bootloader's std streams with UTF-8 before any
    # worker output (Gooey decodes the pipe as UTF-8).
    for _stream in (sys.stdout, sys.stderr):
        try:
            if _stream is not None and hasattr(_stream, "reconfigure"):
                _stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
    code = 0
    try:
        main()
    except SystemExit as exc:
        code = exc.code if isinstance(exc.code, int) else 0
    except Exception:
        import traceback

        code = 1
        base = (
            Path(sys.executable).resolve().parent
            if getattr(sys, "frozen", False)
            else Path(__file__).resolve().parents[2]
        )
        (base / "logs").mkdir(exist_ok=True)
        with (base / "logs" / "gui_error.log").open("w", encoding="utf-8") as handle:
            traceback.print_exc(file=handle)
    # The PyInstaller windowed bootloader hangs at interpreter exit when the
    # worker's stdout is a pipe (Gooey relaunches us with piped output), which
    # freezes Gooey's completion handling (its communicate() waits forever).
    # Flush everything and exit at the OS level: the OS closes the pipes, so
    # Gooey receives EOF and the process death it is waiting for.
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.flush()
        except Exception:
            pass
    os._exit(code)
