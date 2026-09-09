from __future__ import annotations

import csv
import json
import re
from pathlib import Path
from uuid import uuid4

from walmart_xlsx_automation.audit import AuditLog, write_preview_csv
from walmart_xlsx_automation.config import Settings
from walmart_xlsx_automation.content import (
    ContentLookup,
    ExistingContentProvider,
    GeneratedContent,
)
from walmart_xlsx_automation.ean import (
    EanRegistry,
    load_ean_pool,
    mark_ean_pool_copy,
    mark_ean_pool_source,
)
from walmart_xlsx_automation.errors import WorkflowBlockedError
from walmart_xlsx_automation.models import ProductRecord, WorkflowState
from walmart_xlsx_automation.ooxml import map_named_rows, write_template_copy
from walmart_xlsx_automation.pricing import PriceLookup
from walmart_xlsx_automation.rules import (
    classify_records,
    logistics_template_values,
    normalize_records,
    product_template_values,
)
from walmart_xlsx_automation.fingerprints import sha256_file
from walmart_xlsx_automation.sensitive import SensitiveScanGate, load_scan_result
from walmart_xlsx_automation.template_registry import TemplateRegistry
from walmart_xlsx_automation.validation import (
    assert_protected_parts_unchanged,
    assert_sheet_protected_columns_unchanged,
    assert_rows_equal,
    read_back_rows,
    scan_formula_errors,
)
from walmart_xlsx_automation.io.workbooks import read_records

SCAN_RESULT_HEADER = [
    "序号", "SKU", "自定义SKU", "标题", "长描述",
    "五点1", "五点2", "五点3", "五点4", "五点5",
    "命中词", "命中位置", "结果", "处理说明", "备注",
]


def write_scan_result_placeholder(path: str | Path) -> Path:
    """Header-only 违规词排查结果 workbook, used when the scan is skipped."""
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    import openpyxl

    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Sheet1"
    sheet.append(SCAN_RESULT_HEADER)
    workbook.create_sheet("Sheet2")
    workbook.create_sheet("Sheet3")
    workbook.save(path)
    return path


class WalmartWorkflow:
    def __init__(
        self,
        settings: Settings,
        registry: TemplateRegistry,
        template_dir: str | Path,
        job_dir: str | Path,
        task_id: str | None = None,
        content_lookup: ContentLookup | None = None,
        content_provider: object | None = None,
        content_source_path: str | Path | None = None,
        profile_id: str | None = None,
    ):
        self.settings = settings
        self.registry = registry
        self.template_dir = Path(template_dir)
        self.job_dir = Path(job_dir)
        self.job_dir.mkdir(parents=True, exist_ok=True)
        audit_path = self.job_dir / "audit.json"
        if audit_path.exists():
            self.audit = AuditLog.load(audit_path)
            if task_id and task_id != self.audit.task_id:
                raise ValueError(
                    f"Job directory belongs to task {self.audit.task_id}, not {task_id}"
                )
            if self.audit.profile_id:
                if not profile_id:
                    raise ValueError(
                        f"Job directory requires --profile {self.audit.profile_id}"
                    )
                if profile_id != self.audit.profile_id:
                    raise ValueError(
                        f"Job directory belongs to profile {self.audit.profile_id}, "
                        f"not {profile_id}"
                    )
            elif profile_id:
                raise ValueError(
                    "Existing job directory is not profile-bound; continue with its original "
                    "manual configuration or use a new job directory"
                )
            self.task_id = self.audit.task_id
        else:
            self.task_id = task_id or uuid4().hex[:12]
            self.audit = AuditLog(self.task_id, profile_id=profile_id or "")
        self.profile_id = self.audit.profile_id
        self.content_lookup = content_lookup
        self.content_provider = content_provider or ExistingContentProvider()
        self.content_source_path = Path(content_source_path) if content_source_path else None

    def load(self, input_path: str | Path) -> list[ProductRecord]:
        self.audit.add_input("selection", input_path)
        records = normalize_records(
            read_records(input_path),
            self.settings.batch_prefix,
            minimum_images=self.settings.minimum_images,
            require_english_content=self.settings.require_english_content,
            unique_variant_colors=self.settings.unique_variant_colors,
        )
        for record in records:
            if record.is_parent_placeholder:
                continue
            content = self.content_lookup.get(record.custom_sku) if self.content_lookup else None
            if content is None and not record.content_complete:
                content = self.content_provider.generate(record)
            if content is not None:
                record.product_name = content.product_name
                record.description = content.description
                record.bullets = content.bullets
        classify_records(
            records,
            minimum_images=self.settings.minimum_images,
            require_english_content=self.settings.require_english_content,
            unique_variant_colors=self.settings.unique_variant_colors,
        )
        self.audit.counts = {
            "input": len(records),
            "parent_placeholders": sum(item.is_parent_placeholder for item in records),
            "content_ready": sum(item.content_complete for item in records),
            "ready": sum(item.status == "READY" for item in records),
            "excluded": sum(item.status != "READY" for item in records),
        }
        self.audit.event("input_loaded", **self.audit.counts)
        return records

    def preview(self, input_path: str | Path) -> Path:
        records = self.load(input_path)
        preview_path = self.job_dir / "preview.csv"
        write_preview_csv(preview_path, records)
        self.audit.state = WorkflowState.PREVIEW_READY
        self.audit.add_output("preview", preview_path)
        self.audit.save(self.job_dir / "audit.json")
        return preview_path

    def prepare(self, input_path: str | Path, scan_round: int = 1, *, scan_required: bool = True) -> dict[str, Path]:
        if scan_round < 1 or scan_round > self.settings.max_rewrite_rounds:
            raise ValueError(
                f"scan_round must be between 1 and {self.settings.max_rewrite_rounds}"
            )
        if scan_round > 1 and self.content_lookup is None:
            raise WorkflowBlockedError("A JSON content source is required after scan round 1")
        records = self.load(input_path)
        ready = [record for record in records if record.status == "READY"]
        if not ready:
            raise WorkflowBlockedError("No records passed input and content validation")

        round_dir = self.job_dir / "scan_rounds" / f"round_{scan_round:02d}"
        custom_path = self._write_named_template(
            "custom_sku",
            self.job_dir / "working" / "自定义.xls",
            [{"source_sku": item.source_sku, "custom_sku": item.custom_sku} for item in records],
        )
        # When the sensitive scan is not required, the upload workbook keeps
        # its template structure but carries no content rows.
        scan_rows = (
            [
                {
                    "product_name": item.product_name,
                    "description": item.description,
                    "bullet_1": item.bullets[0],
                    "bullet_2": item.bullets[1],
                    "bullet_3": item.bullets[2],
                    "bullet_4": item.bullets[3],
                    "bullet_5": item.bullets[4],
                }
                for item in ready
            ]
            if scan_required
            else []
        )
        scan_path = self._write_named_template(
            "sensitive_scan",
            round_dir / "违规词排查.xlsx",
            scan_rows,
        )
        content = ContentLookup({
            item.custom_sku: GeneratedContent(
                item.product_name, item.description, list(item.bullets[:5])
            )
            for item in ready
        })
        content_path = self.job_dir / "working" / "content.json"
        round_content_path = round_dir / "content.json"
        content.save(str(content_path))
        content.save(str(round_content_path))

        scan_manifest_path = round_dir / "scan_manifest.json"
        scan_manifest = {
            "round_number": scan_round,
            "profile_id": self.profile_id or None,
            "scan_file": str(scan_path.resolve()),
            "scan_file_sha256": sha256_file(scan_path),
            "content_file": str(round_content_path.resolve()),
            "content_sha256": sha256_file(round_content_path),
            "rows": [
                {"row_number": index, "sku": item.custom_sku}
                for index, item in enumerate(ready, start=1)
            ],
        }
        scan_manifest_path.write_text(
            json.dumps(scan_manifest, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        price_input = self.job_dir / "working" / "price_input.csv"
        price_input.parent.mkdir(parents=True, exist_ok=True)
        with price_input.open("w", encoding="utf-8-sig", newline="") as handle:
            writer = csv.writer(handle)
            writer.writerow(["SKU", "CostCNY", "WeightG", "LengthCM", "WidthCM", "HeightCM", "ImageURL"])
            for item in ready:
                writer.writerow([
                    item.custom_sku, item.cost_cny, item.weight_g, item.length_cm,
                    item.width_cm, item.height_cm, item.images[0] if item.images else "",
                ])

        write_preview_csv(self.job_dir / "preview.csv", records)
        self.audit.state = WorkflowState.SCAN_FILE_CREATED
        artifacts = {
            "custom_sku": custom_path,
            "sensitive_scan": scan_path,
            "price_input": price_input,
            "content": content_path,
            "round_content": round_content_path,
            "scan_manifest": scan_manifest_path,
        }
        for name, path in artifacts.items():
            audit_name = (
                f"{name}_round_{scan_round:02d}"
                if name in {"sensitive_scan", "round_content", "scan_manifest"}
                else name
            )
            self.audit.add_output(audit_name, path)
        self.audit.event("scan_file_created", round_number=scan_round, count=len(ready))
        self.audit.save(self.job_dir / "audit.json")
        return artifacts

    def build(
        self,
        input_path: str | Path,
        scan_result_path: str | Path | None,
        price_lookup: PriceLookup,
        ean_pool_path: str | Path,
        output_prefix: str,
        *,
        skip_scan: bool = False,
    ) -> dict[str, Path]:
        if not re.fullmatch(r"[A-Za-z0-9._-]+", output_prefix):
            raise WorkflowBlockedError("output_prefix must contain only letters, numbers, dots, underscores, or hyphens")
        records = self.load(input_path)
        self.audit.add_input("ean_pool", ean_pool_path)

        if skip_scan:
            self.audit.event("sensitive_scan_skipped")
        else:
            if scan_result_path is None:
                raise WorkflowBlockedError("scan_result_path is required unless skip_scan is set")
            self.audit.add_input("scan_result", scan_result_path)
            gate = SensitiveScanGate(
                self.settings.risk_order,
                self.settings.risk_threshold,
                self.settings.max_rewrite_rounds,
            )
            findings, round_number, scan_evidence = load_scan_result(scan_result_path)
            self._validate_scan_evidence(scan_evidence)
            gate.scan_file_created()
            gate.scan_started(round_number)
            state = gate.apply_result(findings)
            gate.save(self.job_dir / "scan_gate.json")
            if state != WorkflowState.APPROVED:
                self.audit.state = state
                self.audit.event(
                    "sensitive_scan_blocked", state=state.value, round_number=round_number
                )
                self.audit.save(self.job_dir / "audit.json")
                raise WorkflowBlockedError(f"Sensitive scan gate is {state.value}")

        ready: list[ProductRecord] = []
        missing_price: list[str] = []
        for record in records:
            if record.status != "READY":
                continue
            price = price_lookup.get(record.custom_sku, record.source_sku)
            if not price:
                missing_price.append(record.custom_sku)
                continue
            record.selling_price, record.msrp, shipping_template = price
            record.shipping_template_id = shipping_template or self.settings.shipping_template_id
            ready.append(record)
        if missing_price:
            self.audit.event("missing_prices", count=len(missing_price), skus=missing_price)
            self.audit.save(self.job_dir / "audit.json")
            raise WorkflowBlockedError(f"Missing price results for {len(missing_price)} SKU(s)")

        ean_registry = EanRegistry(self.job_dir / "working" / "ean_registry.db")
        try:
            ean_registry.seed(load_ean_pool(ean_pool_path))
            for record in ready:
                record.ean = ean_registry.allocate(record.custom_sku, self.task_id)
        finally:
            ean_registry.close()

        output_dir = self.job_dir / "output"
        ean_pool_output = mark_ean_pool_copy(
            ean_pool_path,
            output_dir / f"{output_prefix}WAL_EAN分配.xlsx",
            [(item.ean, item.custom_sku) for item in ready],
        )
        product_rows = [product_template_values(item, self.settings) for item in ready]
        logistics_rows = [logistics_template_values(item, self.settings) for item in ready]
        custom_rows = [
            {"source_sku": item.source_sku, "custom_sku": item.custom_sku} for item in records
        ]

        product_path = self._write_named_template(
            "product", output_dir / f"{output_prefix}商品上架.xlsx", product_rows
        )
        logistics_path = self._write_named_template(
            "logistics", output_dir / f"{output_prefix}物流.xlsx", logistics_rows
        )
        custom_path = self._write_named_template(
            "custom_sku", output_dir / f"{output_prefix}自定义SKU.xlsx", custom_rows
        )

        mark_ean_pool_source(
            ean_pool_path,
            [(item.ean, item.custom_sku) for item in ready],
        )

        allocation_path = output_dir / "ean_allocation.csv"
        with allocation_path.open("w", encoding="utf-8-sig", newline="") as handle:
            writer = csv.writer(handle)
            writer.writerow(["SKU", "EAN"])
            writer.writerows((item.custom_sku, item.ean) for item in ready)

        scan_result_output: Path | None = None
        if skip_scan:
            # Scan skipped: ship a header-only 排查结果 so the batch folder
            # still carries the role's file (内容为空，只有标头).
            scan_result_output = write_scan_result_placeholder(
                output_dir / f"{output_prefix}违规词排查.xlsx"
            )

        manifest = {
            "task_id": self.task_id,
            "profile_id": self.profile_id or None,
            "state": WorkflowState.VALIDATED.value,
            "scan_skipped": skip_scan,
            "counts": {
                "input": len(records),
                "parent_placeholders": sum(item.is_parent_placeholder for item in records),
                "product": len(product_rows),
                "logistics": len(logistics_rows),
                "custom_sku": len(custom_rows),
            },
            "outputs": {
                "product": str(product_path),
                "logistics": str(logistics_path),
                "custom_sku": str(custom_path),
                "ean_allocation": str(allocation_path),
                "ean_pool": str(ean_pool_output),
                **({"scan_result": str(scan_result_output)} if scan_result_output else {}),
            },
        }
        manifest_path = output_dir / "manifest.json"
        manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")

        self.audit.state = WorkflowState.VALIDATED
        self.audit.counts.update(manifest["counts"])
        for name, path in {
            "product": product_path,
            "logistics": logistics_path,
            "custom_sku": custom_path,
            "ean_allocation": allocation_path,
            "ean_pool": ean_pool_output,
            "manifest": manifest_path,
            **({"scan_result": scan_result_output} if scan_result_output else {}),
        }.items():
            self.audit.add_output(name, path)
        self.audit.event("output_validated", count=len(ready))
        self.audit.save(self.job_dir / "audit.json")
        return {
            "product": product_path,
            "logistics": logistics_path,
            "custom_sku": custom_path,
            "ean_allocation": allocation_path,
            "ean_pool": ean_pool_output,
            "manifest": manifest_path,
            **({"scan_result": scan_result_output} if scan_result_output else {}),
        }

    def _validate_scan_evidence(self, evidence: dict) -> None:
        required = (
            "profile_id",
            "round_number",
            "scan_file",
            "scan_file_sha256",
            "content_file",
            "content_sha256",
        )
        missing = [name for name in required if not evidence.get(name)]
        if missing:
            raise WorkflowBlockedError(
                f"Scan evidence is incomplete; missing: {', '.join(missing)}"
            )
        evidence_profile = evidence.get("profile_id")
        if self.profile_id and evidence_profile != self.profile_id:
            raise WorkflowBlockedError(
                f"Scan evidence belongs to profile {evidence_profile or 'unbound'}, "
                f"not {self.profile_id}"
            )
        if evidence_profile and not self.profile_id:
            raise WorkflowBlockedError(
                f"Scan evidence requires profile {evidence_profile}"
            )
        scan_path = Path(evidence["scan_file"])
        if not scan_path.exists():
            raise WorkflowBlockedError("The scanned workbook no longer exists")
        from walmart_xlsx_automation.identification import identify

        scan_role = identify(scan_path, self.registry.roles).role
        if scan_role != "scan_upload":
            raise WorkflowBlockedError(
                f"Scan evidence must reference a 违规词排查 upload workbook "
                f"(identified as {scan_role!r})"
            )
        if sha256_file(scan_path) != evidence["scan_file_sha256"]:
            raise WorkflowBlockedError("The scanned workbook no longer matches its scan evidence")

        content_path = Path(evidence["content_file"])
        if not content_path.exists() or sha256_file(content_path) != evidence["content_sha256"]:
            raise WorkflowBlockedError("The scanned content no longer matches its scan evidence")
        if self.content_source_path is None:
            raise WorkflowBlockedError(
                "Build requires --content-source for hash-linked scan evidence"
            )
        if sha256_file(self.content_source_path) != evidence["content_sha256"]:
            raise WorkflowBlockedError(
                "The build content does not match the content submitted for sensitive scan"
            )

    def _write_named_template(
        self, template_id: str, output_path: Path, named_rows: list[dict]
    ) -> Path:
        spec = self.registry.get(template_id)
        template_path = self.registry.find_template_file(self.template_dir, template_id)
        self.registry.validate(template_id, template_path, strict_hash=True)
        expected = [
            {field: row.get(field) for field in spec.allowed_columns}
            for row in named_rows
        ]
        write_template_copy(
            template_path,
            output_path,
            spec.sheet,
            spec.first_data_row,
            spec.style_source_row,
            map_named_rows(expected, spec.allowed_columns),
            fixed_cells=spec.fixed_cells,
        )
        assert_protected_parts_unchanged(template_path, output_path, spec.sheet)
        assert_sheet_protected_columns_unchanged(template_path, output_path, spec, len(expected))
        actual = read_back_rows(output_path, spec, len(expected))
        assert_rows_equal(expected, actual)
        formula_errors = scan_formula_errors(output_path)
        if formula_errors:
            raise WorkflowBlockedError(f"Formula errors found in output: {formula_errors[:5]}")
        return output_path
