from __future__ import annotations

import json
import tempfile
import unittest
from collections import Counter
from pathlib import Path

from walmart_xlsx_automation.cli import _workflow, build_parser
from walmart_xlsx_automation.config import Settings
from walmart_xlsx_automation.io.workbooks import iter_sheet_rows
from walmart_xlsx_automation.models import ProductRecord
from walmart_xlsx_automation.rules import product_template_values
from walmart_xlsx_automation.template_registry import TemplateRegistry
from walmart_xlsx_automation.workflow import WalmartWorkflow


ROOT = Path(__file__).resolve().parents[1]
PRIVATE = ROOT / "fixtures" / "private" / "user_test_mzz_home"


class MzzHomeUserProfileTests(unittest.TestCase):
    def test_cli_can_override_batch_prefix(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            args = build_parser().parse_args([
                "preview",
                "--input",
                "unused.xlsx",
                "--settings",
                str(ROOT / "config" / "mzz_home.json"),
                "--registry",
                str(ROOT / "config" / "templates_mzz_home.json"),
                "--template-dir",
                str(ROOT / "templates" / "mzz"),
                "--job-dir",
                directory,
                "--batch-prefix",
                "MZZ0828",
            ])
            workflow = _workflow(args)
            self.assertEqual(workflow.settings.batch_prefix, "MZZ0828")
            self.assertEqual(workflow.settings.brand, "Koapqtx")

    def test_registered_template_writes_shifted_columns(self) -> None:
        settings = Settings.load(ROOT / "config" / "mzz_home.json")
        registry = TemplateRegistry(ROOT / "config" / "templates_mzz_home.json")
        template_dir = ROOT / "templates" / "mzz"
        for template_id in ("product", "logistics", "sensitive_scan", "custom_sku"):
            spec = registry.get(template_id)
            registry.validate(template_id, template_dir / spec.filename, strict_hash=True)

        record = ProductRecord(
            source_row=2,
            source_sku="TEST001",
            custom_sku="MZZ0820TEST001",
            product_name="Test product",
            description="Test description",
            bullets=["One", "Two", "Three", "Four", "Five"],
            color="Blue",
            cost_cny=10,
            weight_g=220,
            length_cm=15,
            width_cm=4,
            height_cm=5,
            images=["https://example.test/1.jpg", "https://example.test/2.jpg"],
            status="READY",
            ean="1000000000001",
            selling_price=19.99,
            msrp=29.99,
        )
        with tempfile.TemporaryDirectory() as directory:
            workflow = WalmartWorkflow(settings, registry, template_dir, directory, "mzz-test")
            output = workflow._write_named_template(
                "product",
                Path(directory) / "product.xlsx",
                [product_template_values(record, settings)],
            )
            row = list(iter_sheet_rows(output, "Product Content And Site Exp", data_only=True))[6]
            self.assertEqual(row[12], settings.fulfillment_center_id)
            self.assertEqual(row[13], "1000")
            self.assertEqual(row[15], "Test description")
            self.assertEqual(row[26], "New")
            self.assertAlmostEqual(row[39], 15 / 2.54, places=12)
            self.assertEqual(row[40], "in")
            self.assertEqual(row[43], 0.48)
            self.assertEqual(row[70], settings.warranty_text)
            self.assertEqual(row[72], record.custom_sku)
            self.assertEqual(row[84], "5")

    def test_three_manual_batches_are_structurally_comparable(self) -> None:
        expected = {
            "8.20": (260, "MZZ0820", "202603999003025029", 260),
            "8.28": (313, "MZZ0828", "202603999003025029", 313),
            "9.4": (194, "MZZ0904", None, 1),
        }
        report = {}
        for batch, (expected_rows, prefix, shipping_id, expected_logistics) in expected.items():
            directory = PRIVATE / batch
            product_path = next(directory.glob("*上架表*"))
            logistics_path = next(directory.glob("*运输*"))
            product = [
                row
                for row in list(iter_sheet_rows(product_path, "Product Content And Site Exp", data_only=True))[6:]
                if len(row) > 3 and row[3] not in (None, "")
            ]
            logistics = [
                row
                for row in list(iter_sheet_rows(logistics_path, "Precise Delivery", data_only=True))[6:]
                if len(row) > 3 and row[3] not in (None, "")
            ]
            product_skus = [str(row[3]).strip() for row in product]
            logistics_skus = [str(row[3]).strip() for row in logistics]
            shipping_ids = Counter(str(row[4]) for row in logistics if len(row) > 4)
            self.assertEqual(len(product), expected_rows)
            self.assertEqual(len(logistics), expected_logistics)
            self.assertEqual(len(set(product_skus)), expected_rows)
            self.assertTrue(all(sku.startswith(prefix) for sku in product_skus))
            if shipping_id:
                self.assertEqual(product_skus, logistics_skus)
                self.assertEqual(shipping_ids.most_common(1)[0][0], shipping_id)
            else:
                self.assertEqual(logistics_skus, ["test"])
                self.assertEqual(sum(sku in set(logistics_skus) for sku in product_skus), 0)
            report[batch] = {
                "product_rows": len(product),
                "logistics_rows": len(logistics),
                "shipping_ids": dict(shipping_ids),
                "logistics_sequence_matches_product": product_skus == logistics_skus,
            }

        self.assertFalse(report["9.4"]["logistics_sequence_matches_product"])
        self.assertEqual(report["8.20"]["logistics_rows"], report["8.20"]["product_rows"])
        self.assertEqual(report["8.28"]["logistics_rows"], report["8.28"]["product_rows"])


if __name__ == "__main__":
    unittest.main()
