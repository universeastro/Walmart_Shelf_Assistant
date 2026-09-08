from __future__ import annotations

import json
import tempfile
import unittest
from dataclasses import replace
from pathlib import Path

from walmart_xlsx_automation.config import Settings
from walmart_xlsx_automation.content import ContentLookup
from walmart_xlsx_automation.io.workbooks import iter_sheet_rows
from walmart_xlsx_automation.pricing import PriceLookup
from walmart_xlsx_automation.template_registry import TemplateRegistry
from walmart_xlsx_automation.workflow import WalmartWorkflow


ROOT = Path(__file__).resolve().parents[1]
PRIVATE = ROOT / "fixtures" / "private" / "golden"


@unittest.skipUnless((PRIVATE / "9.7选品.xls").exists(), "private golden fixtures are unavailable")
class GoldenWorkflowTests(unittest.TestCase):
    def test_end_to_end_matches_golden_except_known_bad_urls(self) -> None:
        settings = replace(
            Settings.load(ROOT / "config" / "default.json"),
            unique_variant_colors=False,
        )
        registry = TemplateRegistry(ROOT / "config" / "templates.json")
        content = ContentLookup.from_walmart_product_result(
            str(PRIVATE / "9.7商品上架模板.xlsx")
        )
        prices = PriceLookup.from_walmart_product_result(
            PRIVATE / "9.7商品上架模板.xlsx"
        )
        with tempfile.TemporaryDirectory() as directory:
            workflow = WalmartWorkflow(
                settings,
                registry,
                ROOT / "templates",
                directory,
                "golden-test",
                content_lookup=content,
                profile_id="xpy",
            )
            prepared = workflow.prepare(PRIVATE / "9.7选品.xls", scan_round=1)
            self.assertTrue(prepared["content"].exists())
            self.assertTrue(prepared["scan_manifest"].exists())
            content_snapshot = json.loads(prepared["content"].read_text(encoding="utf-8"))
            self.assertEqual(len(content_snapshot), 306)
            scan_manifest = json.loads(
                prepared["scan_manifest"].read_text(encoding="utf-8")
            )
            self.assertEqual(scan_manifest["round_number"], 1)
            self.assertEqual(scan_manifest["profile_id"], "xpy")
            self.assertEqual(len(scan_manifest["rows"]), 306)
            scan_result = prepared["scan_manifest"].parent / "scan_result.json"
            scan_result.write_text(
                json.dumps({**scan_manifest, "findings": []}, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )
            scanned_content = ContentLookup.from_json(str(prepared["content"]))
            build_workflow = WalmartWorkflow(
                settings,
                registry,
                ROOT / "templates",
                directory,
                "golden-test",
                content_lookup=scanned_content,
                content_source_path=prepared["content"],
                profile_id="xpy",
            )
            outputs = build_workflow.build(
                PRIVATE / "9.7选品.xls",
                scan_result,
                prices,
                ROOT / "templates" / "WAL_EAN_50_1765753870741_44438888.xlsx",
                "9.7",
            )
            manifest = json.loads(outputs["manifest"].read_text(encoding="utf-8"))
            self.assertEqual(manifest["counts"]["input"], 372)
            self.assertEqual(manifest["profile_id"], "xpy")
            self.assertEqual(manifest["counts"]["parent_placeholders"], 61)
            self.assertEqual(manifest["counts"]["product"], 306)

            product_spec = registry.get("product")
            generated = self._data_rows(outputs["product"], product_spec.sheet, 7, 4)
            golden = self._data_rows(
                PRIVATE / "9.7商品上架模板.xlsx", product_spec.sheet, 7, 4
            )
            self.assertEqual(len(generated), len(golden))
            ignored = {(0, column) for column in range(35, 40)}
            for row_index, (left, right) in enumerate(zip(generated, golden)):
                for column in product_spec.allowed_columns.values():
                    if (row_index, column) in ignored:
                        continue
                    self.assertValuesEqual(left[column - 1], right[column - 1])

            logistics_spec = registry.get("logistics")
            generated_logistics = self._data_rows(
                outputs["logistics"], logistics_spec.sheet, 7, 4
            )
            golden_logistics = self._data_rows(
                PRIVATE / "9.7物流模板.xlsx", logistics_spec.sheet, 7, 4
            )
            self.assertEqual(generated_logistics, golden_logistics)

            custom_rows = list(iter_sheet_rows(outputs["custom_sku"], "Sheet1", data_only=True))
            self.assertEqual(custom_rows[0][1], "自定义")
            self.assertEqual(len([row for row in custom_rows[1:] if row[0] not in (None, "")]), 372)

            audit = json.loads((Path(directory) / "audit.json").read_text(encoding="utf-8"))
            event_types = [event["type"] for event in audit["events"]]
            self.assertIn("scan_file_created", event_types)
            self.assertIn("output_validated", event_types)
            self.assertIn("sensitive_scan_round_01", audit["outputs"])

    def assertValuesEqual(self, left: object, right: object) -> None:
        if isinstance(left, (int, float)) and isinstance(right, (int, float)):
            self.assertAlmostEqual(float(left), float(right), places=9)
        else:
            self.assertEqual(left, right)

    @staticmethod
    def _data_rows(path: Path, sheet: str, start: int, key_column: int) -> list[tuple]:
        rows = list(iter_sheet_rows(path, sheet, data_only=True))[start - 1 :]
        return [row for row in rows if len(row) >= key_column and row[key_column - 1] not in (None, "")]


if __name__ == "__main__":
    unittest.main()
