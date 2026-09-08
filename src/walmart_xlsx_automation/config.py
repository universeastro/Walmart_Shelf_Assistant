from __future__ import annotations

import json
from dataclasses import dataclass
from pathlib import Path
from typing import Any


@dataclass(frozen=True, slots=True)
class Settings:
    batch_prefix: str
    brand: str
    spec_product_type: str
    country_of_origin: str
    condition: str
    fulfillment_center_id: str
    inventory_quantity: int
    shipping_template_id: str
    shipping_action: str
    fulfillment_lag_time: str
    risk_threshold: str
    risk_order: dict[str, int]
    max_rewrite_rounds: int
    erp_url: str
    warranty_text: str
    minimum_images: int = 3
    require_english_content: bool = True
    unique_variant_colors: bool = True

    @classmethod
    def load(cls, path: str | Path) -> "Settings":
        with Path(path).open("r", encoding="utf-8") as handle:
            data = json.load(handle)
        return cls(**data)


def load_json(path: str | Path) -> dict[str, Any]:
    with Path(path).open("r", encoding="utf-8") as handle:
        return json.load(handle)
