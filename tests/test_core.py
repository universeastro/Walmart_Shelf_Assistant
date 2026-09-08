from __future__ import annotations

import tempfile
import unittest
import json
from pathlib import Path

from walmart_xlsx_automation.content import ContentLookup, GeneratedContent, rewrite_findings
from walmart_xlsx_automation.ean import EanRegistry
from walmart_xlsx_automation.models import ScanFinding, WorkflowState
from walmart_xlsx_automation.rules import g_to_lb, normalize_records
from walmart_xlsx_automation.sensitive import SensitiveScanGate, load_scan_result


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
        "小平台专用链接 1": "https://example.test/image.jpg",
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


class SensitiveGateTests(unittest.TestCase):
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
