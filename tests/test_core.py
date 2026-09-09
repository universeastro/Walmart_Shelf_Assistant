from __future__ import annotations

import tempfile
import unittest
import json
from pathlib import Path

from walmart_xlsx_automation.content import ContentLookup, GeneratedContent, rewrite_findings
from walmart_xlsx_automation.ean import (
    EanRegistry,
    load_ean_pool,
    mark_ean_pool_copy,
    mark_ean_pool_source,
)
from walmart_xlsx_automation.errors import WorkflowBlockedError
from walmart_xlsx_automation.io.workbooks import iter_sheet_rows
from walmart_xlsx_automation.cli import _resolve_output_prefix
from walmart_xlsx_automation.models import ScanFinding, WorkflowState
from walmart_xlsx_automation.rules import g_to_lb, normalize_records
from walmart_xlsx_automation.sensitive import SensitiveScanGate, load_scan_result
from walmart_xlsx_automation.config import Settings
from walmart_xlsx_automation.template_registry import TemplateRegistry
from walmart_xlsx_automation.workflow import WalmartWorkflow


def raw_record(sku: str, parent: str = "", title: str = "Title") -> dict:
    return {
        "__source_row__": 2,
        "SKU": sku,
        "父SKU": parent,
        "标题": title,
        "长描述": "Description",
        "五点1": "One",
        "五点2": "Two",
        "五点3": "Three",
        "五点4": "Four",
        "五点5": "Five",
        "SKU价(￥)": 10,
        "重量(g)": 220,
        "小平台专用链接 1": "https://example.test/image-1.jpg",
        "小平台专用链接 2": "https://example.test/image-2.jpg",
        "小平台专用链接 3": "https://example.test/image-3.jpg",
    }


class RulesTests(unittest.TestCase):
    def test_parent_placeholder_and_prefix(self) -> None:
        records = normalize_records(
            [raw_record("PARENT"), raw_record("CHILD-A", "PARENT")], "XPY0907"
        )
        self.assertTrue(records[0].is_parent_placeholder)
        self.assertIn("PARENT_PLACEHOLDER", records[0].exclusion_reasons)
        self.assertEqual(records[1].custom_sku, "XPY0907CHILD-A")
        self.assertEqual(records[1].custom_parent_sku, "XPY0907PARENT")
        self.assertEqual(records[1].status, "READY")

    def test_business_weight_conversion(self) -> None:
        self.assertEqual(g_to_lb(220), 0.48)
        self.assertEqual(g_to_lb(425), 0.94)

    def test_invalid_prefix_is_rejected(self) -> None:
        with self.assertRaises(ValueError):
            normalize_records([raw_record("SKU")], "XPY 0907")

    def test_fewer_than_three_images_is_excluded(self) -> None:
        record = raw_record("SKU")
        del record["小平台专用链接 3"]
        normalized = normalize_records([record], "XPY0907")
        self.assertIn("INSUFFICIENT_IMAGES", normalized[0].exclusion_reasons)
        self.assertEqual(normalized[0].status, "EXCLUDED")

    def test_non_english_content_is_excluded(self) -> None:
        normalized = normalize_records([raw_record("SKU", title="中文标题")], "XPY0907")
        self.assertIn("NON_ENGLISH_CONTENT", normalized[0].exclusion_reasons)

    def test_variant_colors_must_be_unique_per_parent(self) -> None:
        records = normalize_records(
            [
                raw_record("PARENT"),
                {**raw_record("CHILD-A", "PARENT"), "颜色": "Red"},
                {**raw_record("CHILD-B", "PARENT"), "颜色": "Blue"},
                {**raw_record("CHILD-C", "PARENT"), "颜色": "red"},
            ],
            "XPY0907",
        )
        self.assertIn("DUPLICATE_VARIANT_COLOR", records[1].exclusion_reasons)
        self.assertNotIn("DUPLICATE_VARIANT_COLOR", records[2].exclusion_reasons)
        self.assertEqual(records[1].status, "EXCLUDED")
        self.assertEqual(records[2].status, "READY")
        self.assertIn("DUPLICATE_VARIANT_COLOR", records[3].exclusion_reasons)

    def test_output_prefix_defaults_to_run_date_and_allows_override(self) -> None:
        self.assertEqual(_resolve_output_prefix(None, "2026-09-08"), "0908")
        self.assertEqual(_resolve_output_prefix(None, "0908"), "0908")
        self.assertEqual(_resolve_output_prefix("custom", "2026-09-08"), "custom")


class EanTests(unittest.TestCase):
    def test_allocation_is_idempotent(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            registry = EanRegistry(Path(directory) / "ean.db")
            try:
                registry.seed([("1000000000001", ""), ("1000000000002", "EXISTING")])
                self.assertEqual(registry.allocate("NEW", "task-1"), "1000000000001")
                self.assertEqual(registry.allocate("NEW", "task-2"), "1000000000001")
                self.assertEqual(registry.allocate("EXISTING", "task-3"), "1000000000002")
            finally:
                registry.close()

    def test_seed_rejects_conflicting_ean_assignments(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            registry = EanRegistry(Path(directory) / "ean.db")
            try:
                registry.seed([("1000000000001", "SKU-A")])
                with self.assertRaisesRegex(WorkflowBlockedError, "assigned to both"):
                    registry.seed([("1000000000001", "SKU-B")])
                with self.assertRaisesRegex(WorkflowBlockedError, "multiple EANs"):
                    registry.seed([("1000000000002", "SKU-A")])
            finally:
                registry.close()

    def test_marked_copy_preserves_source_and_records_sku(self) -> None:
        root = Path(__file__).resolve().parents[1]
        source = next(root.glob("templates/WAL_EAN*.xlsx"))
        first_ean = next(
            str(row[0])
            for row in iter_sheet_rows(source, "WAL_EAN")
            if row and row[0] not in (None, "") and str(row[0]) != "EAN"
        )
        with tempfile.TemporaryDirectory() as directory:
            output = mark_ean_pool_copy(
                source,
                Path(directory) / "ean-marked.xlsx",
                [(first_ean, "XPY0907TEST")],
            )
            rows = list(iter_sheet_rows(output, "WAL_EAN", data_only=True))
            matching = [row for row in rows if row and str(row[0]) == first_ean]
            self.assertEqual(matching[0][1], "XPY0907TEST")
            self.assertNotEqual(source.read_bytes(), output.read_bytes())

    def test_source_pool_records_allocations_for_next_job(self) -> None:
        root = Path(__file__).resolve().parents[1]
        source_template = next(root.glob("templates/WAL_EAN*.xlsx"))
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "ean-pool.xlsx"
            source.write_bytes(source_template.read_bytes())
            first_ean = next(
                str(row[0])
                for index, row in enumerate(iter_sheet_rows(source, "WAL_EAN"))
                if index > 0 and row and row[0] not in (None, "")
                and (len(row) < 2 or row[1] in (None, ""))
            )
            mark_ean_pool_source(source, [(first_ean, "XPY0907TEST")])
            pool = load_ean_pool(source)
            self.assertEqual(dict(pool)[first_ean], "XPY0907TEST")
            registry = EanRegistry(Path(directory) / "next.db")
            try:
                registry.seed(pool)
                self.assertNotEqual(registry.allocate("XPY0907NEXT", "next-task"), first_ean)
            finally:
                registry.close()


class SensitiveGateTests(unittest.TestCase):
    def test_scan_evidence_requires_hash_linked_files(self) -> None:
        root = Path(__file__).resolve().parents[1]
        with tempfile.TemporaryDirectory() as directory:
            workflow = WalmartWorkflow(
                Settings.load(root / "config" / "default.json"),
                TemplateRegistry(root / "config" / "templates.json"),
                root / "templates",
                directory,
                profile_id="xpy",
            )
            with self.assertRaisesRegex(WorkflowBlockedError, "missing: scan_file"):
                workflow._validate_scan_evidence(
                    {"profile_id": "xpy", "round_number": 1, "findings": []}
                )

    def test_empty_result_approves(self) -> None:
        gate = SensitiveScanGate({"A": 1, "B": 2, "C": 3, "D": 4}, "C")
        gate.scan_file_created()
        gate.scan_started()
        self.assertEqual(gate.apply_result([]), WorkflowState.APPROVED)

    def test_above_threshold_blocks(self) -> None:
        gate = SensitiveScanGate({"A": 1, "B": 2, "C": 3, "D": 4}, "C")
        gate.scan_file_created()
        gate.scan_started()
        state = gate.apply_result([ScanFinding("SKU", "title", "term", "D")])
        self.assertEqual(state, WorkflowState.BLOCKED)

    def test_final_round_requires_manual_review(self) -> None:
        gate = SensitiveScanGate({"A": 1, "B": 2, "C": 3, "D": 4}, "C", max_rounds=3)
        gate.scan_file_created()
        gate.scan_started(3)
        state = gate.apply_result([ScanFinding("SKU", "product_name", "term", "D")])
        self.assertEqual(state, WorkflowState.MANUAL_REVIEW)

    def test_scan_result_preserves_explicit_round(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "scan.json"
            path.write_text(
                json.dumps({"round_number": 2, "findings": []}), encoding="utf-8"
            )
            findings, round_number, evidence = load_scan_result(path)
            self.assertEqual(findings, [])
            self.assertEqual(round_number, 2)
            self.assertEqual(evidence["round_number"], 2)


class ContentRewriteTests(unittest.TestCase):
    class Provider:
        def rewrite_text(self, original_text: str, term: str, field: str) -> str:
            return original_text.replace(term, "replacement")

    def test_rewrite_is_limited_to_resolved_content_field(self) -> None:
        original = ContentLookup({
            "SKU-1": GeneratedContent(
                "Risky title", "Unchanged description", ["One", "Two", "Three", "Four", "Five"]
            )
        })
        finding = ScanFinding("SKU-1", "title", "Risky", "D")
        rewritten = rewrite_findings(original, [finding], self.Provider())
        self.assertEqual(rewritten.get("SKU-1").product_name, "replacement title")
        self.assertEqual(rewritten.get("SKU-1").description, "Unchanged description")
        self.assertEqual(original.get("SKU-1").product_name, "Risky title")
        self.assertEqual(finding.field, "product_name")

    def test_missing_erp_coordinates_can_resolve_from_original_text(self) -> None:
        original = ContentLookup({
            "SKU-1": GeneratedContent(
                "Safe title", "Contains flagged claim", ["One", "Two", "Three", "Four", "Five"]
            )
        })
        finding = ScanFinding("", "", "flagged", "D", "Contains flagged claim 风险等级 D")
        rewritten = rewrite_findings(original, [finding], self.Provider())
        self.assertEqual(rewritten.get("SKU-1").description, "Contains replacement claim")
        self.assertEqual((finding.sku, finding.field), ("SKU-1", "description"))


if __name__ == "__main__":
    unittest.main()
