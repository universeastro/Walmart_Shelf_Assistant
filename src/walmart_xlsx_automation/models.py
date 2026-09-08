from __future__ import annotations

from dataclasses import asdict, dataclass, field
from enum import Enum
from typing import Any


class WorkflowState(str, Enum):
    IMPORTED = "IMPORTED"
    PREVIEW_READY = "PREVIEW_READY"
    CONTENT_READY = "CONTENT_READY"
    SCAN_FILE_CREATED = "SCAN_FILE_CREATED"
    SCAN_PENDING = "SCAN_PENDING"
    SCANNING = "SCANNING"
    BLOCKED = "BLOCKED"
    REWRITING = "REWRITING"
    APPROVED = "APPROVED"
    MANUAL_REVIEW = "MANUAL_REVIEW"
    OUTPUT_WRITTEN = "OUTPUT_WRITTEN"
    VALIDATED = "VALIDATED"


@dataclass(slots=True)
class ProductRecord:
    source_row: int
    source_sku: str
    parent_sku: str = ""
    custom_sku: str = ""
    custom_parent_sku: str = ""
    product_type: str = ""
    source_title: str = ""
    source_name: str = ""
    source_description: str = ""
    product_name: str = ""
    description: str = ""
    bullets: list[str] = field(default_factory=list)
    color: str = ""
    size: str = ""
    material: str = ""
    cost_cny: float | None = None
    weight_g: float | None = None
    length_cm: float | None = None
    width_cm: float | None = None
    height_cm: float | None = None
    images: list[str] = field(default_factory=list)
    swatch_image: str = ""
    package_contents: str = ""
    is_parent_placeholder: bool = False
    status: str = "PENDING"
    exclusion_reasons: list[str] = field(default_factory=list)
    ean: str = ""
    selling_price: float | None = None
    msrp: float | None = None
    shipping_template_id: str = ""

    @property
    def content_complete(self) -> bool:
        return bool(self.product_name and self.description and len(self.bullets) >= 5)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass(slots=True)
class ScanFinding:
    sku: str
    field: str
    term: str
    risk_level: str
    original_text: str = ""
    rewritten_text: str = ""
    round_number: int = 0


@dataclass(slots=True)
class ValidationIssue:
    code: str
    message: str
    severity: str = "ERROR"
    sku: str = ""
    source_row: int | None = None

