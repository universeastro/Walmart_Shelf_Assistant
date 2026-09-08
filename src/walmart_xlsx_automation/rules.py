from __future__ import annotations

import math
import re
from collections import Counter
from typing import Any, Iterable

from walmart_xlsx_automation.models import ProductRecord, ValidationIssue


FIELD_ALIASES: dict[str, tuple[str, ...]] = {
    "sku": ("SKU",),
    "parent_sku": ("父SKU",),
    "product_type": ("产品类型",),
    "source_title": ("产品标题",),
    "source_name": ("产品名称",),
    "source_description": ("亚马逊描述",),
    "product_name": ("标题",),
    "description": ("长描述",),
    "color": ("颜色",),
    "size": ("尺寸", "尺寸(inch)"),
    "material": ("英文材质", "面料成分"),
    "cost_cny": ("SKU价(￥)", "人民币SKU价"),
    "weight_g": ("重量(g)",),
    "length_cm": ("长",),
    "width_cm": ("宽",),
    "height_cm": ("高",),
    "swatch_image": ("代理链接100*100缩率图",),
    "package_contents": ("包含",),
}


def _text(value: Any) -> str:
    if value in (None, ""):
        return ""
    return str(value).strip()


def _number(value: Any) -> float | None:
    if value in (None, ""):
        return None
    try:
        number = float(value)
    except (TypeError, ValueError):
        return None
    return number if math.isfinite(number) else None


def _get(record: dict[str, Any], field: str) -> Any:
    for name in FIELD_ALIASES[field]:
        if name in record and record[name] not in (None, ""):
            return record[name]
    return None


def _images(record: dict[str, Any]) -> list[str]:
    result: list[str] = []
    for index in range(1, 10):
        value = _text(record.get(f"小平台专用链接 {index}"))
        if value and value not in result:
            result.append(value)
    return result


def _bullets(record: dict[str, Any]) -> list[str]:
    return [_text(record.get(f"五点{index}")) for index in range(1, 6)]


def normalize_records(raw_records: Iterable[dict[str, Any]], batch_prefix: str) -> list[ProductRecord]:
    prefix = batch_prefix.strip()
    # Prefixes are identifiers. Whitespace and path separators are never valid.
    if not re.fullmatch(r"[A-Za-z0-9_-]+", prefix):
        raise ValueError("batch_prefix must contain only letters, numbers, underscores, or hyphens")

    result: list[ProductRecord] = []
    for raw in raw_records:
        sku = _text(_get(raw, "sku"))
        parent = _text(_get(raw, "parent_sku"))
        custom_sku = f"{prefix}{sku}" if sku else ""
        custom_parent = f"{prefix}{parent}" if parent else ""
        result.append(
            ProductRecord(
                source_row=int(raw.get("__source_row__", 0) or 0),
                source_sku=sku,
                parent_sku=parent,
                custom_sku=custom_sku,
                custom_parent_sku=custom_parent,
                product_type=_text(_get(raw, "product_type")),
                source_title=_text(_get(raw, "source_title")),
                source_name=_text(_get(raw, "source_name")),
                source_description=_text(_get(raw, "source_description")),
                product_name=_text(_get(raw, "product_name")),
                description=_text(_get(raw, "description")),
                bullets=_bullets(raw),
                color=_text(_get(raw, "color")),
                size=_text(_get(raw, "size")),
                material=_text(_get(raw, "material")),
                cost_cny=_number(_get(raw, "cost_cny")),
                weight_g=_number(_get(raw, "weight_g")),
                length_cm=_number(_get(raw, "length_cm")),
                width_cm=_number(_get(raw, "width_cm")),
                height_cm=_number(_get(raw, "height_cm")),
                images=_images(raw),
                swatch_image=_text(_get(raw, "swatch_image")),
                package_contents=_text(_get(raw, "package_contents")),
            )
        )
    classify_records(result)
    return result


def classify_records(records: list[ProductRecord]) -> list[ValidationIssue]:
    issues: list[ValidationIssue] = []
    counts = Counter(record.source_sku for record in records if record.source_sku)
    referenced_parents = {
        record.parent_sku
        for record in records
        if record.parent_sku and record.parent_sku != record.source_sku
    }
    for record in records:
        record.is_parent_placeholder = record.source_sku in referenced_parents
        reasons: list[str] = []
        if not record.source_sku:
            reasons.append("MISSING_SKU")
        elif counts[record.source_sku] > 1:
            reasons.append("DUPLICATE_SKU")
        if record.is_parent_placeholder:
            reasons.append("PARENT_PLACEHOLDER")
        if not record.content_complete and not record.is_parent_placeholder:
            reasons.append("CONTENT_INCOMPLETE")
        if record.cost_cny is None or record.cost_cny <= 0:
            reasons.append("INVALID_COST")
        if record.weight_g is None or record.weight_g <= 0:
            reasons.append("INVALID_WEIGHT")
        if not record.images:
            reasons.append("MISSING_IMAGES")
        record.exclusion_reasons = reasons
        record.status = "READY" if not reasons else "EXCLUDED"
        for reason in reasons:
            severity = "INFO" if reason == "PARENT_PLACEHOLDER" else "ERROR"
            issues.append(
                ValidationIssue(
                    code=reason,
                    message=f"Record is not ready: {reason}",
                    severity=severity,
                    sku=record.source_sku,
                    source_row=record.source_row,
                )
            )
    return issues


def cm_to_in(value: float | None) -> float | None:
    return None if value is None else value / 2.54


def g_to_lb(value: float | None) -> float | None:
    # This matches the existing business workbook's 1 g = 0.0022 lb convention.
    return None if value is None else round(value * 0.0022, 2)


def product_template_values(record: ProductRecord, settings: Any) -> dict[str, Any]:
    if record.status != "READY":
        raise ValueError(f"Record is not ready: {record.custom_sku}")
    images = record.images
    main_image = images[1] if len(images) > 1 else images[0]
    extra_images = {f"image_{index + 2}": value for index, value in enumerate(images[:8])}
    variant_group = record.custom_parent_sku or record.custom_sku
    values: dict[str, Any] = {
        "sku": record.custom_sku,
        "spec_product_type": settings.spec_product_type,
        "product_id_type": "EAN",
        "product_id": record.ean,
        "product_name": record.product_name,
        "brand": settings.brand,
        "selling_price": record.selling_price,
        "shipping_weight_lb": g_to_lb(record.weight_g),
        "country_of_origin": settings.country_of_origin,
        "condition": settings.condition,
        "fulfillment_center_id": settings.fulfillment_center_id,
        "inventory_quantity": str(settings.inventory_quantity),
        "description": record.description,
        "bullet_1": record.bullets[0],
        "bullet_2": record.bullets[1],
        "bullet_3": record.bullets[2],
        "bullet_4": record.bullets[3],
        "bullet_5": record.bullets[4],
        "main_image": main_image,
        "count_per_pack": "1",
        "multipack_quantity": "1",
        "prop65_required": "No",
        "color": record.color,
        "has_written_warranty": "Yes - Warranty Text",
        "net_content_unit": "Inch",
        "net_content_measure": 1,
        "additional_features": "Non-Slip",
        "depth_in": cm_to_in(record.length_cm),
        "depth_unit": "in",
        "height_in": cm_to_in(record.height_cm),
        "height_unit": "in",
        "weight_lb": g_to_lb(record.weight_g),
        "weight_unit": "lb",
        "width_in": cm_to_in(record.width_cm),
        "width_unit": "in",
        "prop65_text": "none",
        "warranty_text": settings.warranty_text,
        "variant_group_id": variant_group,
        "variant_attribute_1": "color",
        "variant_attribute_2": "size",
        "swatch_attribute": "color",
        "swatch_image": record.swatch_image,
        "fulfillment_lag_time": settings.fulfillment_lag_time,
        "ships_in_original_packaging": "No",
        "must_ship_alone": "No",
        "msrp": record.msrp,
    }
    values.update(extra_images)
    return values


def logistics_template_values(record: ProductRecord, settings: Any) -> dict[str, Any]:
    return {
        "sku": record.custom_sku,
        "shipping_template_id": record.shipping_template_id or settings.shipping_template_id,
        "fulfillment_center_id": (
            int(settings.fulfillment_center_id)
            if str(settings.fulfillment_center_id).isdigit()
            else settings.fulfillment_center_id
        ),
        "action_type": settings.shipping_action,
    }
