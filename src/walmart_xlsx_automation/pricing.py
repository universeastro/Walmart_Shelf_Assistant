from __future__ import annotations

from pathlib import Path

from walmart_xlsx_automation.io.workbooks import iter_sheet_rows


def _key(value: object) -> str:
    return str(value).strip().upper() if value not in (None, "") else ""


class PriceLookup:
    def __init__(self, values: dict[str, tuple[float, float | None, str]]):
        self.values = values

    @classmethod
    def from_walmart_product_result(cls, path: str | Path) -> "PriceLookup":
        rows = list(iter_sheet_rows(path, "Product Content And Site Exp", data_only=True))
        values: dict[str, tuple[float, float | None, str]] = {}
        for row in rows[6:]:
            if len(row) < 10 or row[3] in (None, "") or row[9] in (None, ""):
                continue
            sku = _key(row[3])
            price = float(row[9])
            msrp = float(row[95]) if len(row) > 95 and row[95] not in (None, "") else None
            values[sku] = (price, msrp, "")
        return cls(values)

    @classmethod
    def from_price_workbook(cls, path: str | Path) -> "PriceLookup":
        values: dict[str, tuple[float, float | None, str]] = {}
        for index, row in enumerate(iter_sheet_rows(path, "价格", data_only=True)):
            if index == 0 or len(row) < 10 or row[0] in (None, ""):
                continue
            try:
                price = float(row[8])
            except (TypeError, ValueError):
                continue
            msrp = float(row[16]) if len(row) > 16 and row[16] not in (None, "") else None
            shipping = str(row[9]).strip() if row[9] not in (None, "") else ""
            values[_key(row[0])] = (price, msrp, shipping)
        return cls(values)

    def get(self, custom_sku: str, source_sku: str = "") -> tuple[float, float | None, str] | None:
        direct = self.values.get(_key(custom_sku))
        if direct:
            return direct
        suffix = _key(source_sku)
        candidates = [value for key, value in self.values.items() if suffix and key.endswith(suffix)]
        return candidates[0] if len(candidates) == 1 else None

