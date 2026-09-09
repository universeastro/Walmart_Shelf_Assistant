"""Directory-level auto-dispatch.

Identify every workbook in a directory by its worksheet format (never by file
name), determine which workflow stage the directory represents, and run the
corresponding commands with the identified files.  Local steps (prepare,
price recalculation, build, verify) run automatically; external steps
(ERP sensitive scan, content rewrite) stop with exact instructions instead.

Naming rule for generated files: ``MMDD`` + 表格内容, e.g. ``0809商品上架.xlsx``.
Names are hints only - identification stays format-based.
"""
from __future__ import annotations

import subprocess
from dataclasses import dataclass, field
from pathlib import Path

from walmart_xlsx_automation.errors import WorkflowBlockedError
from walmart_xlsx_automation.identification import identify_directory


@dataclass
class DirectoryInventory:
    directory: Path
    roles: dict[str, str]
    paths_by_role: dict[str, list[Path]] = field(default_factory=dict)

    @classmethod
    def scan(cls, directory: Path, roles: dict[str, dict]) -> "DirectoryInventory":
        return cls(directory, identify_directory(directory, roles))

    def __post_init__(self) -> None:
        for path, role in self.roles.items():
            self.paths_by_role.setdefault(role, []).append(path)

    def single(self, role: str) -> Path | None:
        paths = self.paths_by_role.get(role, [])
        if not paths:
            return None
        if len(paths) > 1:
            raise WorkflowBlockedError(
                f"{self.directory} 中有多个文件识别为角色 {role!r}: "
                + ", ".join(path.name for path in paths)
                + "；请移走多余的文件"
            )
        return paths[0]

    def require(self, role: str) -> Path:
        path = self.single(role)
        if path is None:
            raise WorkflowBlockedError(f"{self.directory} 中缺少角色 {role!r} 的文件")
        return path


class WorkflowDispatcher:
    def __init__(
        self,
        workflow,
        input_dir: str | Path,
        output_dir: str | Path,
        *,
        price_script: str | Path = "scripts/recalculate_price.ps1",
        prefix: str | None = None,
        scan: bool | None = None,
        selection_file: str | Path | None = None,
    ):
        self.workflow = workflow
        self.registry = workflow.registry
        self.input_dir = Path(input_dir)
        self.output_dir = Path(output_dir)
        self.price_script = Path(price_script)
        self.prefix = prefix or self._default_prefix()
        self.scan = scan
        self.input_inventory = DirectoryInventory.scan(self.input_dir, self.registry.roles)
        if selection_file is not None:
            self._apply_selection_override(Path(selection_file))
        self.output_inventory = (
            DirectoryInventory.scan(self.output_dir, self.registry.roles)
            if self.output_dir.exists()
            else DirectoryInventory(self.output_dir, {})
        )

    def _apply_selection_override(self, selection_file: Path) -> None:
        """Pin the selection role to one file (GUI picker for ambiguous dirs).

        The override must itself be a valid selection workbook; every other
        file that matched the selection role is removed from the inventory.
        """
        from walmart_xlsx_automation.identification import identify

        identify(selection_file, self.registry.roles, expected="selection")
        override = selection_file.resolve()
        new_roles: dict[Path, str] = {}
        for path, role in self.input_inventory.roles.items():
            if role == "selection" and path.resolve() != override:
                continue
            new_roles[path] = role
        new_roles[selection_file] = "selection"
        self.input_inventory.roles = new_roles
        self.input_inventory.paths_by_role = {}
        for path, role in new_roles.items():
            self.input_inventory.paths_by_role.setdefault(role, []).append(path)

    @staticmethod
    def _default_prefix() -> str:
        from datetime import date

        return date.today().strftime("%m%d")

    def scan_mode(self) -> bool:
        """Whether the sensitive scan is part of this run.

        Explicit --scan/--no-scan wins; otherwise auto: a scan_result.json in
        the job directory means a scan was performed and the gate applies.
        """
        if self.scan is not None:
            return self.scan
        return (self.workflow.job_dir / "scan_result.json").exists()

    # -- stage resolution -------------------------------------------------

    def stage(self) -> dict:
        """Describe the workflow stage this input directory is in."""
        input_roles = sorted(self.input_inventory.paths_by_role)
        scan_mode = self.scan_mode()
        scan_result = self.workflow.job_dir / "scan_result.json"
        price_result = self.output_inventory.single("price_workbook")
        prepared = (self.workflow.job_dir / "working" / "price_input.csv").exists()
        stage = {
            "input_roles": input_roles,
            "scan_mode": scan_mode,
            "scan_result_present": scan_result.exists(),
            "price_result_present": price_result is not None,
        }
        if scan_mode:
            stage["next"] = "build" if scan_result.exists() and price_result else "prepare"
        else:
            stage["next"] = "build" if prepared and price_result else "prepare"
        return stage

    # -- steps ------------------------------------------------------------

    def run_prepare(self, *, scan: bool = True) -> dict:
        """Create 违规词排查 upload (content only when scanning), price_input.csv and content.json."""
        selection = self.input_inventory.require("selection")
        artifacts = self.workflow.prepare(selection, scan_required=scan)
        # The evidence chain must bind the build to the exact content that was
        # submitted for scanning - the round content file, not the original source.
        self.workflow.content_source_path = Path(artifacts["round_content"])
        return artifacts

    def run_price_recalc(self, *, confirm: bool = False) -> Path | None:
        """Fill the user's 价格计算 template from price_input.csv via Excel.

        Runs scripts/recalculate_price.ps1 (Excel COM); returns the result
        path or None when confirmation is declined.
        """
        template = self.input_inventory.single("price_workbook")
        price_input = self.workflow.job_dir / "working" / "price_input.csv"
        if template is None:
            raise WorkflowBlockedError("输入目录缺少价格计算模板（price_workbook）")
        if not price_input.exists():
            raise WorkflowBlockedError("price_input.csv 不存在，请先执行 prepare")
        result = self.output_dir / f"{self.prefix}沃尔玛价格计算.xlsx"
        if result.exists():
            return result
        if not confirm:
            print(
                f"[待确认] 价格重算: {self.price_script} -TemplatePath {template} "
                f"-InputCsv {price_input} -OutputPath {result}"
            )
            return None
        self.output_dir.mkdir(parents=True, exist_ok=True)
        completed = subprocess.run(
            [
                "powershell",
                "-NoProfile",
                "-ExecutionPolicy",
                "Bypass",
                "-File",
                str(self.price_script),
                "-TemplatePath",
                str(template),
                "-InputCsv",
                str(price_input),
                "-OutputPath",
                str(result),
            ],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=600,
        )
        if completed.returncode != 0:
            output = (completed.stderr or completed.stdout).strip()
            raise WorkflowBlockedError(
                f"价格重算失败: {output}" if output else
                f"价格重算失败（退出码 {completed.returncode}）；请确认本机已安装 Excel 且模板文件未被其他程序占用"
            )
        if not result.exists():
            raise WorkflowBlockedError(
                f"价格重算脚本已退出但未生成 {result.name}；"
                "请确认本机 Excel 可用且未被其他程序占用"
            )
        return result

    def run_build(self, *, scan: bool = True) -> dict:
        """Build the outputs from scan result (or skip) + price result + EAN pool."""
        from walmart_xlsx_automation.pricing import PriceLookup

        selection = self.input_inventory.require("selection")
        ean_pool = self.input_inventory.require("ean_pool")
        price_result = self.output_inventory.single("price_workbook")
        if price_result is None:
            raise WorkflowBlockedError("输出目录缺少价格计算结果（price_workbook）")
        if not scan:
            return self.workflow.build(
                selection,
                None,
                PriceLookup.from_price_workbook(price_result),
                ean_pool,
                self.prefix,
                skip_scan=True,
            )
        import json

        scan_result = self.workflow.job_dir / "scan_result.json"
        if not scan_result.exists():
            raise WorkflowBlockedError(
                "缺少 scan_result.json：先执行 erp-scan 上传违规词排查文件并取得扫描结果"
            )
        # Bind the build content to the exact content in the scan evidence.
        evidence = json.loads(scan_result.read_text(encoding="utf-8"))
        self.workflow.content_source_path = Path(evidence["content_file"])
        return self.workflow.build(
            selection,
            scan_result,
            PriceLookup.from_price_workbook(price_result),
            ean_pool,
            self.prefix,
        )

    def run_verify(self, *, scan: bool = True) -> dict:
        """Cross-check generated outputs against the inputs by role."""
        from walmart_xlsx_automation.verification import verify_batch

        self.output_inventory = DirectoryInventory.scan(self.output_dir, self.registry.roles)
        return verify_batch(
            self.input_inventory,
            self.output_inventory,
            roles=self.registry.roles,
            settings=self.workflow.settings,
            scan_skipped=not scan,
        )

    # -- orchestration ----------------------------------------------------

    def dispatch(self, *, confirm_external: bool = False) -> dict:
        report = {"stage": self.stage(), "steps": []}
        scan = self.scan_mode()
        print(f"[识别] 输入目录: {self.input_dir}")
        for path, role in sorted(self.input_inventory.roles.items()):
            print(f"  {role:20s} <- {path.name}")
        if self.output_inventory.roles:
            print(f"[识别] 输出目录: {self.output_dir}")
            for path, role in sorted(self.output_inventory.roles.items()):
                print(f"  {role:20s} <- {path.name}")
        print(f"[违规词排查] {'执行' if scan else '跳过（排查文件内容为空，仅标头）'}")

        if self.stage()["next"] == "prepare":
            prepared = (self.workflow.job_dir / "working" / "price_input.csv").exists()
            if not prepared:
                artifacts = self.run_prepare(scan=scan)
                report["steps"].append("prepare")
                print("[完成] prepare 产物: " + ", ".join(str(v) for v in artifacts.values()))
            else:
                print("[提示] prepare 产物已存在，跳过")
            price_result = self.run_price_recalc(confirm=confirm_external)
            if price_result:
                report["steps"].append("price_recalc")
                print(f"[完成] 价格计算结果: {price_result}")
            if scan:
                print(
                    "[待办] 上传违规词排查文件到 ERP 完成扫描后，"
                    "将 scan_result.json 放入 job 目录并重新运行本命令完成 build"
                )
                return report
            if not price_result:
                print("[待办] 价格重算需确认后执行；重新运行本命令（勾选自动确认）完成 build")
                return report

        # The price recalc may have created the price result just now; the
        # inventory was scanned at construction time.
        self.output_inventory = DirectoryInventory.scan(self.output_dir, self.registry.roles)
        outputs = self.run_build(scan=scan)
        report["steps"].append("build")
        print("[完成] build 产物:")
        for name, path in outputs.items():
            print(f"  {name}: {path}")
        verify = self.run_verify(scan=scan)
        report["steps"].append("verify")
        report["verify"] = verify
        print("[校验] " + ("全部通过" if verify.get("all_passed") else "存在未通过项"))
        if not verify.get("all_passed"):
            for name, passed in sorted(verify.get("checks", {}).items()):
                if not passed:
                    print(f"  FAIL {name}")
        return report
