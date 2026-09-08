from __future__ import annotations

import tempfile
import unittest
from argparse import Namespace
from pathlib import Path

from walmart_xlsx_automation.cli import _workflow
from walmart_xlsx_automation.audit import AuditLog
from walmart_xlsx_automation.cli import _validate_audit_profile
from walmart_xlsx_automation.config import Settings
from walmart_xlsx_automation.io.workbooks import iter_sheet_rows
from walmart_xlsx_automation.models import ProductRecord
from walmart_xlsx_automation.rules import product_template_values
from walmart_xlsx_automation.template_registry import TemplateRegistry
from walmart_xlsx_automation.workflow import WalmartWorkflow
from walmart_xlsx_automation.profiles import ProfileCatalog


ROOT = Path(__file__).resolve().parents[1]


class BhfUserProfileTests(unittest.TestCase):
    def test_catalog_validates_all_three_user_profiles(self) -> None:
        catalog = ProfileCatalog(ROOT / "config" / "profiles.json")
        self.assertEqual(set(catalog.profiles), {"xpy", "bhf0907", "mzz_home"})
        for profile_id in catalog.profiles:
            self.assertEqual(catalog.validate(profile_id).profile_id, profile_id)

    def test_profile_selects_settings_registry_and_template_directory_together(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            args = Namespace(
                profile="bhf0907",
                profiles_file=str(ROOT / "config" / "profiles.json"),
                settings=None,
                registry=None,
                template_dir=None,
                job_dir=directory,
                task_id="profile-selection-test",
                batch_prefix=None,
                content_source=None,
                content_format="product-result",
                content_provider="existing",
                model="gpt-5-mini",
            )
            workflow = _workflow(args)
            self.assertEqual(workflow.profile_id, "bhf0907")
            self.assertEqual(workflow.settings.brand, "Dxjnfcn")
            self.assertEqual(workflow.registry.get("product").sha256[:12], "11bc2c48c8cd")
            self.assertEqual(workflow.template_dir, ROOT / "templates" / "bhf0907")

    def test_profile_cannot_be_mixed_with_manual_template_paths(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            args = Namespace(
                profile="xpy",
                profiles_file=str(ROOT / "config" / "profiles.json"),
                settings=None,
                registry=str(ROOT / "config" / "templates_bhf0907.json"),
                template_dir=None,
                job_dir=directory,
                task_id=None,
                batch_prefix=None,
                content_source=None,
                content_format="product-result",
                content_provider="existing",
                model="gpt-5-mini",
            )
            with self.assertRaisesRegex(ValueError, "cannot be combined"):
                _workflow(args)

    def test_job_directory_rejects_a_different_profile(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            first = WalmartWorkflow(
                Settings.load(ROOT / "config" / "default.json"),
                TemplateRegistry(ROOT / "config" / "templates.json"),
                ROOT / "templates",
                directory,
                "profile-lock-test",
                profile_id="xpy",
            )
            first.audit.save(Path(directory) / "audit.json")
            with self.assertRaisesRegex(ValueError, "belongs to profile xpy"):
                WalmartWorkflow(
                    Settings.load(ROOT / "config" / "bhf0907.json"),
                    TemplateRegistry(ROOT / "config" / "templates_bhf0907.json"),
                    ROOT / "templates" / "bhf0907",
                    directory,
                    "profile-lock-test",
                    profile_id="bhf0907",
                )

    def test_profile_job_cannot_resume_without_its_profile(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            first = WalmartWorkflow(
                Settings.load(ROOT / "config" / "default.json"),
                TemplateRegistry(ROOT / "config" / "templates.json"),
                ROOT / "templates",
                directory,
                "profile-lock-test",
                profile_id="xpy",
            )
            first.audit.save(Path(directory) / "audit.json")
            with self.assertRaisesRegex(ValueError, "requires --profile xpy"):
                WalmartWorkflow(
                    Settings.load(ROOT / "config" / "default.json"),
                    TemplateRegistry(ROOT / "config" / "templates.json"),
                    ROOT / "templates",
                    directory,
                    "profile-lock-test",
                )

    def test_rewrite_stage_enforces_the_job_profile(self) -> None:
        audit = AuditLog("profile-lock-test", profile_id="mzz_home")
        _validate_audit_profile(audit, "mzz_home")
        with self.assertRaisesRegex(ValueError, "requires --profile mzz_home"):
            _validate_audit_profile(audit, "xpy")

    def test_registered_templates_and_shifted_columns(self) -> None:
        settings = Settings.load(ROOT / "config" / "bhf0907.json")
        registry = TemplateRegistry(ROOT / "config" / "templates_bhf0907.json")
        template_dir = ROOT / "templates" / "bhf0907"
        for template_id in ("product", "logistics", "sensitive_scan", "custom_sku"):
            spec = registry.get(template_id)
            registry.validate(template_id, template_dir / spec.filename, strict_hash=True)

        record = ProductRecord(
            source_row=2,
            source_sku="TEST001",
            custom_sku="BHF0907TEST001",
            product_name="Test product",
            description="Test description",
            bullets=["One", "Two", "Three", "Four", "Five"],
            color="Blue",
            cost_cny=10,
            weight_g=220,
            length_cm=25.4,
            width_cm=12.7,
            height_cm=5.08,
            images=["https://example.test/1.jpg", "https://example.test/2.jpg"],
            status="READY",
            ean="1000000000001",
            selling_price=19.99,
            msrp=29.99,
        )
        with tempfile.TemporaryDirectory() as directory:
            workflow = WalmartWorkflow(
                settings,
                registry,
                template_dir,
                directory,
                "bhf-profile-test",
            )
            output = workflow._write_named_template(
                "product",
                Path(directory) / "product.xlsx",
                [product_template_values(record, settings)],
            )
            row = list(
                iter_sheet_rows(output, "Product Content And Site Exp", data_only=True)
            )[6]
            self.assertEqual(row[40], 10)
            self.assertEqual(row[47], "in")
            self.assertEqual(row[71], settings.warranty_text)
            self.assertEqual(row[73], record.custom_sku)
            self.assertEqual(row[84], "5")


if __name__ == "__main__":
    unittest.main()
