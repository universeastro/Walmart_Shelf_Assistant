"""Role-based cross-checks between generated outputs and their inputs.

Files are located by identified role (see identification.py), not by name.
Row counts are dynamic; column positions are resolved from header labels so
both the old and the 2026-08 template versions verify correctly.  Per-SKU
checks are keyed by SKU (dicts), not row order, because the EAN snapshot
keeps pool order while the other outputs keep selection order.
"""
from __future__ import annotations

import math
from typing import Iterable

from walmart_xlsx_automation.ean import is_valid_ean13
from walmart_xlsx_automation.errors import TemplateMismatchError
from walmart_xlsx_automation.io.workbooks import iter_sheet_rows


def read_sheet(path, sheet: str | None = None, *, data_only: bool = True) -> list[tuple]:
    # Verification reads computed values; formula cells yield their cached
    # results (files saved by Excel carry them, files written by openpyxl
    # carry literal values).
    return list(iter_sheet_rows(path, sheet, data_only=data_only))


def first_non_empty_row(rows: Iterable[tuple]) -> tuple:
    return next((row for row in rows if any(v not in (None, "") for v in row)), ())


def find_column(header: tuple, aliases: list[str]) -> int | None:
    """1-based column index of the first header cell matching any alias."""
    for index, value in enumerate(header, 1):
        text = "" if value is None else str(value).strip()
        if any(alias.casefold() in text.casefold() for alias in aliases):
            return index
    return None


def non_empty(rows: Iterable[tuple], start_row: int) -> list[tuple]:
    return [row for row in list(rows)[start_row - 1 :] if any(v not in (None, "") for v in row)]


def cell(row: tuple, column: int) -> str:
    return str(row[column - 1]).strip() if column <= len(row) and row[column - 1] not in (None, "") else ""


def _close(actual: str, expected: float) -> bool:
    try:
        return math.isclose(float(actual), expected, abs_tol=0.001)
    except (ValueError, TypeError):
        return False


class BatchVerifier:
    def __init__(self, input_inventory, output_inventory, *, settings=None, roles=None, scan_skipped: bool = False):
        self.input_inventory = input_inventory
        self.output_inventory = output_inventory
        self.settings = settings
        self.roles = roles
        self.scan_skipped = scan_skipped
        self.checks: dict[str, bool] = {}
        self.details: dict[str, str] = {}
        self.prefix = (settings.batch_prefix if settings else "").strip()

    def record(self, name: str, passed: bool, detail: str = "") -> None:
        self.checks[name] = passed
        if not passed and detail:
            self.details[name] = detail

    # -- input extraction -----------------------------------------------------

    def selection_rows(self) -> list[tuple]:
        path = self.input_inventory.single("selection")
        if path is None:
            raise TemplateMismatchError("输入目录缺少选品表（selection）")
        return non_empty(read_sheet(path), 2)

    def source_data(self) -> tuple[list[str], dict[str, str]]:
        """(ordered source skus, {source sku: parent sku})."""
        rows = self.selection_rows()
        skus = [cell(row, 1) for row in rows]
        parents = {cell(row, 1): cell(row, 2) for row in rows}
        return skus, parents

    def platform_skus(self, source: list[str]) -> list[str]:
        return [f"{self.prefix}{sku}" if sku else "" for sku in source]

    # -- per-role checks --------------------------------------------------------

    def check_custom(self, source: list[str], platform: list[str]) -> None:
        path = self.output_inventory.single("custom_workbook")
        if path is None:
            self.record("custom_mapping", False, "缺少自定义SKU输出")
            return
        rows = non_empty(read_sheet(path, "Sheet1"), 2)
        actual_source = [cell(row, 1) for row in rows]
        actual_platform = [cell(row, 2) for row in rows]
        self.record(
            "custom_mapping",
            len(rows) == len(source) and actual_source == source and actual_platform == platform,
            f"行数 {len(rows)}/{len(source)}",
        )

    def check_ean(self, platform: list[str]) -> dict[str, str]:
        """Verify the EAN snapshot (subset or full-pool copy); return {sku: ean}."""
        path = self.output_inventory.single("ean_allocation") or self.output_inventory.single("ean_pool")
        if path is None:
            self.record("ean_allocation", False, "缺少 EAN 分配表")
            return {}
        rows = non_empty(read_sheet(path, "WAL_EAN"), 2)
        ean_by_sku: dict[str, str] = {}
        for index, row in enumerate(rows, 2):
            ean = cell(row, 1)
            sku = cell(row, 2)
            if not ean:
                continue
            if not is_valid_ean13(ean):
                self.record("ean_allocation", False, f"第 {index} 行 EAN 校验失败: {ean}")
                return {}
            if sku and sku in ean_by_sku and ean_by_sku[sku] != ean:
                self.record("ean_allocation", False, f"SKU {sku} 分配了多个 EAN")
                return {}
            if sku:
                ean_by_sku[sku] = ean
        missing = [sku for sku in platform if sku not in ean_by_sku]
        self.record("ean_allocation", not missing, f"缺失 {len(missing)} 个 SKU 的 EAN")
        return ean_by_sku

    def check_price(self, platform: list[str]) -> tuple[list[str], dict[str, float]]:
        """(ordered ready skus, {sku: price, sku|msrp: msrp})."""
        path = self.output_inventory.single("price_workbook")
        if path is None:
            self.record("price", False, "缺少价格计算结果")
            return [], {}
        rows = read_sheet(path, "价格")
        header = first_non_empty_row(rows)
        sku_col = find_column(header, ["SKU"])
        price_col = find_column(header, ["上架表价格", "上架价格"])
        msrp_col = find_column(header, ["MSRP"])
        if None in (sku_col, price_col, msrp_col):
            self.record("price", False, f"价格表表头列定位失败: {header[:12]!r}")
            return [], {}
        data = non_empty(rows, 2)
        result: dict[str, float] = {}
        numeric_ok = True
        seen: list[str] = []
        prefix_key = self.prefix.casefold() if self.prefix else ""
        for row in data:
            sku = cell(row, sku_col)
            if not sku:
                continue
            if prefix_key:
                if not sku.casefold().startswith(prefix_key):
                    # Template formula rows beyond the batch cache 0/#N/A and
                    # stale sample rows carry old batch prefixes - skip them.
                    continue
            elif sku in ("0", "#N/A", "0.0"):
                continue
            seen.append(sku)
            price_text = cell(row, price_col)
            msrp_text = cell(row, msrp_col)
            try:
                price_value = float(price_text)
                msrp_value = float(msrp_text)
            except ValueError:
                numeric_ok = False
                continue
            if price_value <= 0 or msrp_value <= 0:
                numeric_ok = False
            result[sku] = price_value
            result[f"{sku}|msrp"] = msrp_value
        # Batch rows are the READY subset of the selection; require every
        # seen SKU to belong to the batch and appear in selection order.
        positions = [platform.index(sku) for sku in seen if sku in platform]
        ordered = len(positions) == len(seen) and positions == sorted(positions)
        ok = bool(seen) and ordered
        self.record(
            "price",
            ok and numeric_ok,
            f"行数 {len(seen)}/{len(platform)} 数值 {numeric_ok} 有序 {ordered}",
        )
        return seen, result

    def check_product(
        self,
        platform: list[str],
        ean_by_sku: dict[str, str],
        price_result: dict[str, float],
        parents: dict[str, str],
    ) -> None:
        path = self.output_inventory.single("product_workbook")
        if path is None:
            self.record("product", False, "缺少商品上架输出")
            return
        rows = read_sheet(path, "Product Content And Site Exp")
        if len(rows) < 4:
            self.record("product", False, "商品上架表不足 4 行")
            return
        header = rows[3]  # row 4 = header row
        msrp_col = find_column(header, ["MSRP"])
        variant_col = find_column(header, ["Variant Group ID"])
        data = non_empty(rows, 7)
        by_sku: dict[str, tuple] = {}
        for row in data:
            sku = cell(row, 4)
            if sku:
                by_sku[sku] = row
        ean_ok, price_ok, msrp_ok, variant_ok = True, True, True, True
        for sku in platform:
            row = by_sku.get(sku)
            if row is None:
                ean_ok = price_ok = msrp_ok = variant_ok = False
                break
            if cell(row, 7) != ean_by_sku.get(sku, ""):
                ean_ok = False
            if not _close(cell(row, 10), price_result.get(sku, 0.0)):
                price_ok = False
            if msrp_col and not _close(cell(row, msrp_col), price_result.get(f"{sku}|msrp", 0.0)):
                msrp_ok = False
            if variant_col:
                source_sku = sku[len(self.prefix) :] if sku.startswith(self.prefix) else sku
                parent = parents.get(source_sku, "")
                expected = f"{self.prefix}{parent}" if parent else sku
                if cell(row, variant_col) != expected:
                    variant_ok = False
        self.record("product", all(sku in by_sku for sku in platform), f"行数 {len(data)}/{len(platform)}")
        self.record("product_ean", ean_ok)
        self.record("product_price", price_ok)
        self.record("product_msrp", msrp_ok)
        self.record("variant_groups", variant_ok)

    def check_logistics(self, platform: list[str]) -> None:
        path = self.output_inventory.single("logistics_workbook")
        if path is None:
            self.record("logistics", False, "缺少物流输出")
            return
        data = non_empty(read_sheet(path, "Precise Delivery"), 7)
        by_sku = {cell(row, 4): row for row in data}
        template_id = self.settings.shipping_template_id if self.settings else ""
        center_id = self.settings.fulfillment_center_id if self.settings else ""
        constants_ok = all(
            sku in by_sku
            and cell(by_sku[sku], 5) == str(template_id)
            and cell(by_sku[sku], 6) == str(center_id)
            and cell(by_sku[sku], 7) == "Add"
            for sku in platform
        )
        self.record("logistics", all(sku in by_sku for sku in platform), f"行数 {len(data)}/{len(platform)}")
        self.record("logistics_constants", constants_ok)

    def check_scan_result(self, platform: list[str]) -> None:
        path = self.output_inventory.single("scan_result")
        if path is None:
            self.record("scan_result", False, "缺少违规词排查结果")
            return
        if self.scan_skipped:
            # Scan was not performed: a header-only placeholder is expected.
            header = first_non_empty_row(read_sheet(path, "Sheet1"))
            self.record("scan_result", bool(header), "跳过排查（仅标头）")
            return
        header = first_non_empty_row(read_sheet(path, "Sheet1"))
        sku_col = find_column(header, ["平台SKU", "自定义SKU"])
        status_col = find_column(header, ["排查结果", "结果"])
        if sku_col is None or status_col is None:
            self.record("scan_result", False, f"排查结果表头定位失败: {header[:15]!r}")
            return
        rows = non_empty(read_sheet(path, "Sheet1"), 2)
        by_sku = {cell(row, sku_col): row for row in rows}
        passed = all(sku in by_sku and cell(by_sku[sku], status_col) == "通过" for sku in platform)
        self.record("scan_result", passed, f"行数 {len(rows)}/{len(platform)}")

    # -- driver -----------------------------------------------------------------

    def verify(self) -> dict:
        source, parents = self.source_data()
        platform_all = self.platform_skus(source)
        self.record("source_loaded", bool(source), f"选品行数 {len(source)}")
        self.check_custom(source, platform_all)
        ready_platform, price_result = self.check_price(platform_all)
        ean_by_sku = self.check_ean(ready_platform)
        self.check_product(ready_platform, ean_by_sku, price_result, parents)
        self.check_logistics(ready_platform)
        self.check_scan_result(ready_platform)
        return {
            "all_passed": all(self.checks.values()),
            "checks": self.checks,
            "details": self.details,
            "source_rows": len(source),
            "ready_rows": len(ready_platform),
        }


def verify_batch(input_inventory, output_inventory, *, settings=None, roles=None, scan_skipped: bool = False) -> dict:
    return BatchVerifier(
        input_inventory, output_inventory, settings=settings, roles=roles,
        scan_skipped=scan_skipped,
    ).verify()
