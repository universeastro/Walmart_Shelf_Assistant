"""Format-based identification tests: names are irrelevant, fail-closed."""
from __future__ import annotations

import contextlib
import io
import tempfile
import unittest
import zipfile
from pathlib import Path

import openpyxl

from walmart_xlsx_automation.errors import NotAWorkbookError, TemplateMismatchError
from walmart_xlsx_automation.identification import identify, identify_directory
from walmart_xlsx_automation.template_registry import TemplateRegistry


def make_ean13(number: int) -> str:
    body = f"{number:012d}"
    checksum = (10 - sum(int(d) * (1 if i % 2 == 0 else 3) for i, d in enumerate(body)) % 10) % 10
    return body + str(checksum)


def workbook(path: Path, build):
    wb = openpyxl.Workbook()
    build(wb)
    wb.save(path)


def synth_selection(path: Path) -> None:
    def build(wb):
        ws = wb.active
        ws.title = "Sheet1"
        ws.append(["SKU", "父SKU", "产品缩略图", "产品类型", "产品标题", "产品名称", "亚马逊描述",
                   "特性标签", "颜色", "尺寸", "尺寸1", "尺寸2", "尺寸(inch)", "面料成分", "面料名称", "英文材质"])
        ws.append(["S1", "", "", "普通产品", "English Title", "中文名", "desc", "tag", "red", "1cm", "", "", "0.39IN", "cattail", "蒲草", "cattail"])

    workbook(path, build)


def synth_custom(path: Path) -> None:
    def build(wb):
        ws = wb.active
        ws.title = "Sheet1"
        ws.append(["SKU", "平台SKU"])
        ws.append(["S1", "XPY0907S1"])
        wb.create_sheet("Sheet2")
        wb.create_sheet("Sheet3")

    workbook(path, build)


def synth_scan_template(path: Path) -> None:
    def build(wb):
        wb.active.title = "Sheet1"
        wb.create_sheet("Sheet2")
        wb.create_sheet("Sheet3")

    workbook(path, build)


def synth_scan_upload(path: Path) -> None:
    def build(wb):
        ws = wb.active
        ws.title = "Sheet1"
        ws.append(["English product title one", "Description text one", "B1", "B2", "B3", "B4", "B5"])
        ws.append(["English product title two", "Description text two", "C1", "C2", "C3", "C4", "C5"])
        ws.append(["English product title three", "Description text three", "D1", "D2", "D3", "D4", "D5"])
        wb.create_sheet("Sheet2")
        wb.create_sheet("Sheet3")

    workbook(path, build)


def synth_scan_result(path: Path) -> None:
    def build(wb):
        ws = wb.active
        ws.title = "Sheet1"
        ws.append(["序号", "原始SKU", "平台SKU", "商品标题", "商品描述", "卖点1", "卖点2", "卖点3",
                   "卖点4", "卖点5", "原文命中词", "成品命中词", "排查结果", "处理说明", "备注"])
        ws.append(["1", "S1", "XPY0907S1", "Title", "Desc", "a", "b", "c", "d", "e", "", "", "通过", "自动", "自动"])
        wb.create_sheet("Sheet2")
        wb.create_sheet("Sheet3")

    workbook(path, build)


def synth_ean(path: Path, rows: int) -> None:
    def build(wb):
        ws = wb.active
        ws.title = "WAL_EAN"
        ws.append(["EAN编码", ""])
        for number in range(1, rows + 1):
            ws.append([make_ean13(3888817000 + number), ""])

    workbook(path, build)


def fake_docx(path: Path) -> None:
    """A ZIP whose magic looks like xlsx but holds no workbook part."""
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr("word/document.xml", "<document/>")


def synth_price(path: Path) -> None:
    def build(wb):
        ws = wb.active
        ws.title = "价格"
        ws.append(["SKU(直接从sheet 1导入）", "SKU价(￥)", "重量取整", "运费1", "运费2", "运费3",
                   "实际价格 包括运费", "优惠原价 提价45%", "上架表价格", "运费模板", "运费", "运费模板ID", "", "利润率", "", "", "商户MSRP（公式： +10"])
        ws.append(["XPY0907S1", "10", "100", "25", "28", "30", "12", "14.5", "10.0", "202609999003334741", "0", "202609999003334741", "", "", "", "", "15.0"])
        ws2 = wb.create_sheet("导入 单位转换")
        ws2.append(["SKU", "SKU价(￥)", "重量(g)", "重量(lb)", "重量(lb)两位小数"])
        ws2.append(["XPY0907S1", "10", "100", "0.22", "0.22"])
        wb.create_sheet("运费表（公式数据，不动）")

    workbook(path, build)


def synth_product(path: Path) -> None:
    def build(wb):
        hidden = wb.active
        hidden.title = "Hidden_product_content_and_sit"
        hidden.sheet_state = "hidden"
        ws = wb.create_sheet("Product Content And Site Exp")
        ws.append(["Version=5.0.20260703-18_22_27,MP_ITEM,product_content_and_site_exp,en,external,Product Content And Site Exp,0,0"])
        ws.append(["", "", "", "SKU", "Spec Product Type", "Required to sell on Walmart website"])
        ws.append(["", "", "", "", "Product Identifiers (productIdentifiers)"])
        header = [""] * 96
        for column, label in {4: "SKU", 5: "Spec Product Type", 6: "Product ID Type", 7: "Product ID",
                              8: "Product Name", 10: "Selling Price", 17: "Site Description"}.items():
            header[column - 1] = label
        ws.append(header)
        wb.create_sheet("Instructions and Examples")
        wb.create_sheet("Data Definitions")

    workbook(path, build)


def synth_logistics(path: Path) -> None:
    def build(wb):
        hidden = wb.active
        hidden.title = "Hidden_precise_delivery"
        hidden.sheet_state = "hidden"
        ws = wb.create_sheet("Precise Delivery")
        ws.append(["Version=1.0,precisedelivery,precise_delivery,en,external,Precise Delivery"])
        ws.append(["", "", "", "SKU", "Required for SKU to Shipping Template Mapping"])
        ws.append([])
        ws.append(["", "", "", "", "Shipping Template ID", "Fulfillment Center ID", "Action Type"])

    workbook(path, build)


class IdentificationTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.roles = TemplateRegistry("config/templates.json").roles

    def identify(self, path: Path) -> str:
        return identify(path, self.roles).role

    def test_all_roles_identified_under_random_names(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            cases = [
                ("selection", synth_selection, "a1b2c3.xlsx"),
                ("custom_workbook", synth_custom, "qqqq.xls"),
                ("scan_template", synth_scan_template, "zzz9.xlsx"),
                ("scan_upload", synth_scan_upload, "file01.xlsx"),
                ("scan_result", synth_scan_result, "rnd99.xlsx"),
                ("ean_pool", lambda p: synth_ean(p, 1200), "pool.xlsx"),
                ("ean_allocation", lambda p: synth_ean(p, 50), "alloc.xlsx"),
                ("price_workbook", synth_price, "cost.xlsx"),
                ("product_workbook", synth_product, "up.xlsx"),
                ("logistics_workbook", synth_logistics, "ship.xlsx"),
            ]
            for expected, builder, name in cases:
                path = base / name
                builder(path)
                self.assertEqual(self.identify(path), expected, name)

    def test_fresh_empty_custom_template_is_custom_workbook(self) -> None:
        # A never-used 自定义 template has the header but no sample data rows
        # (mzz profile style); it must still identify as custom_workbook.
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "fresh.xlsx"
            def build(wb):
                ws = wb.active
                ws.title = "Sheet1"
                ws.append(["SKU", "平台SKU"])
                wb.create_sheet("Sheet2")
                wb.create_sheet("Sheet3")

            workbook(path, build)
            self.assertEqual(self.identify(path), "custom_workbook")

    def test_directory_identification_ignores_names(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            synth_selection(base / "file-0001.xlsx")
            synth_custom(base / "file-0002.xlsx")
            synth_scan_template(base / "file-0003.xlsx")
            found = identify_directory(base, self.roles)
            roles = {role for role in found.values()}
            self.assertEqual(roles, {"selection", "custom_workbook", "scan_template"})

    def test_non_workbook_zip_raises_chinese_error(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "补充文档.docx"
            fake_docx(path)
            with self.assertRaises(NotAWorkbookError) as caught:
                self.identify(path)
            self.assertIn("无法作为 Excel 工作簿读取", str(caught.exception))

    def test_directory_scan_skips_non_workbook_files_with_warning(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            synth_selection(base / "sel.xlsx")
            fake_docx(base / "补充文档.docx")
            warning = io.StringIO()
            with contextlib.redirect_stderr(warning):
                found = identify_directory(base, self.roles)
            self.assertEqual(list(found.values()), ["selection"])
            self.assertIn("跳过非 Excel 文件: 补充文档.docx", warning.getvalue())

    def test_tampered_file_fails_closed(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "fake.xlsx"
            def build(wb):
                ws = wb.active
                ws.title = "WAL_EAN"
                ws.append(["EAN编码", ""])
                ws.append(["0000000000000", "XPY0907S1"])  # invalid EAN-13 checksum

            workbook(path, build)
            with self.assertRaises(TemplateMismatchError):
                self.identify(path)

    def test_expected_role_gate_rejects_wrong_role(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "custom.xlsx"
            synth_custom(path)
            with self.assertRaises(TemplateMismatchError):
                identify(path, self.roles, expected="ean_pool")

    def test_ambiguous_signatures_fail_closed(self) -> None:
        overlapping = {
            "role_a": {"sheets": ["Sheet1"], "probes": [{"type": "data_rows", "sheet": "Sheet1", "min": 1}]},
            "role_b": {"sheets": ["Sheet1"], "probes": [{"type": "data_rows", "sheet": "Sheet1", "min": 1}]},
        }
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "amb.xlsx"
            def build(wb):
                wb.active.title = "Sheet1"
                wb.active.append(["x"])

            workbook(path, build)
            with self.assertRaises(TemplateMismatchError) as caught:
                identify(path, overlapping)
            self.assertIn("歧义", str(caught.exception))

    def test_find_template_file_by_format(self) -> None:
        registry = TemplateRegistry("config/templates.json")
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            synth_product(base / "completely-random-name.xlsx")
            found = registry.find_template_file(base, "product")
            self.assertEqual(found, base / "completely-random-name.xlsx")
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            synth_logistics(base / "any-name-here.xlsx")
            found = registry.find_template_file(base, "logistics")
            self.assertEqual(found, base / "any-name-here.xlsx")

    def test_find_template_file_missing_fails_closed(self) -> None:
        registry = TemplateRegistry("config/templates.json")
        with tempfile.TemporaryDirectory() as tmp:
            with self.assertRaises(TemplateMismatchError):
                registry.find_template_file(Path(tmp), "product")


if __name__ == "__main__":
    unittest.main()
