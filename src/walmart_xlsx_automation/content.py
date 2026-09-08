from __future__ import annotations

import json
import os
import urllib.error
import urllib.request
from copy import deepcopy
from dataclasses import dataclass
from pathlib import Path
from typing import Protocol

from walmart_xlsx_automation.models import ProductRecord
from walmart_xlsx_automation.io.workbooks import iter_sheet_rows


@dataclass(slots=True)
class GeneratedContent:
    product_name: str
    description: str
    bullets: list[str]


class ExistingContentProvider:
    def generate(self, record: ProductRecord) -> GeneratedContent:
        return GeneratedContent(record.product_name, record.description, record.bullets)


class ContentLookup:
    def __init__(self, values: dict[str, GeneratedContent]):
        self.values = values

    @classmethod
    def from_walmart_product_result(cls, path: str) -> "ContentLookup":
        values: dict[str, GeneratedContent] = {}
        rows = list(iter_sheet_rows(path, "Product Content And Site Exp", data_only=True))
        for row in rows[6:]:
            if len(row) < 22 or row[3] in (None, ""):
                continue
            sku = str(row[3]).strip().upper()
            values[sku] = GeneratedContent(
                product_name=str(row[7] or "").strip(),
                description=str(row[16] or "").strip(),
                bullets=[str(row[index] or "").strip() for index in range(17, 22)],
            )
        return cls(values)

    def get(self, custom_sku: str) -> GeneratedContent | None:
        return self.values.get(custom_sku.strip().upper())

    @classmethod
    def from_json(cls, path: str) -> "ContentLookup":
        raw = json.loads(Path(path).read_text(encoding="utf-8"))
        values = {
            sku.strip().upper(): GeneratedContent(
                data["product_name"], data["description"], list(data["bullets"])
            )
            for sku, data in raw.items()
        }
        return cls(values)

    def overlay(self, other: "ContentLookup") -> "ContentLookup":
        return ContentLookup(deepcopy({**self.values, **other.values}))

    def save(self, path: str) -> None:
        payload = {
            sku: {
                "product_name": content.product_name,
                "description": content.description,
                "bullets": content.bullets,
            }
            for sku, content in self.values.items()
        }
        output_path = Path(path)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        with output_path.open("w", encoding="utf-8") as handle:
            json.dump(payload, handle, ensure_ascii=False, indent=2)


class RewriteProvider(Protocol):
    def rewrite_text(self, original_text: str, term: str, field: str) -> str: ...


class OpenAIContentProvider:
    """Optional content provider; deterministic listing fields are excluded."""

    def __init__(self, model: str = "gpt-5-mini", api_key: str | None = None):
        self.model = model
        self.api_key = api_key or os.environ.get("OPENAI_API_KEY", "")
        if not self.api_key:
            raise ValueError("OPENAI_API_KEY is required for the openai content provider")

    def generate(self, record: ProductRecord) -> GeneratedContent:
        facts = {
            "source_title": record.source_title,
            "source_name": record.source_name,
            "source_description": record.source_description,
            "color": record.color,
            "size": record.size,
            "material": record.material,
            "package_contents": record.package_contents,
        }
        prompt = (
            "Create factual US-English Walmart listing content using only supplied facts. "
            "Do not invent certifications, safety claims, materials, dimensions, quantities, or brand claims. "
            "Return JSON with product_name, description, and exactly five bullets. "
            f"Facts: {json.dumps(facts, ensure_ascii=False)}"
        )
        schema = {
            "type": "object",
            "properties": {
                "product_name": {"type": "string"},
                "description": {"type": "string"},
                "bullets": {"type": "array", "items": {"type": "string"}, "minItems": 5, "maxItems": 5},
            },
            "required": ["product_name", "description", "bullets"],
            "additionalProperties": False,
        }
        data = self._request_json(prompt, "listing_content", schema)
        return GeneratedContent(data["product_name"], data["description"], list(data["bullets"]))

    def rewrite_text(self, original_text: str, term: str, field: str) -> str:
        prompt = (
            f"Rewrite this Walmart {field} to remove the flagged term or risky claim while preserving "
            "all factual meaning. Do not add certifications, safety claims, dimensions, materials, "
            "quantities, or capabilities. Return only the rewritten text in the schema. "
            f"Flagged term: {term!r}. Original text: {original_text}"
        )
        schema = {
            "type": "object",
            "properties": {"rewritten_text": {"type": "string"}},
            "required": ["rewritten_text"],
            "additionalProperties": False,
        }
        return str(self._request_json(prompt, "rewritten_listing_text", schema)["rewritten_text"])

    def _request_json(self, prompt: str, name: str, schema: dict) -> dict:
        body = json.dumps({
            "model": self.model,
            "input": prompt,
            "text": {"format": {
                "type": "json_schema", "name": name, "strict": True, "schema": schema,
            }},
        }, ensure_ascii=False).encode("utf-8")
        request = urllib.request.Request(
            "https://api.openai.com/v1/responses", data=body,
            headers={"Authorization": f"Bearer {self.api_key}", "Content-Type": "application/json"},
            method="POST",
        )
        try:
            with urllib.request.urlopen(request, timeout=120) as response:
                payload = json.load(response)
        except urllib.error.HTTPError as exc:
            detail = exc.read().decode("utf-8", errors="replace")[:1000]
            raise RuntimeError(f"OpenAI request failed with HTTP {exc.code}: {detail}") from exc
        except urllib.error.URLError as exc:
            raise RuntimeError(f"OpenAI request failed: {exc.reason}") from exc
        if payload.get("status") not in (None, "completed"):
            raise RuntimeError(f"OpenAI response did not complete: {payload.get('status')}")
        text = payload.get("output_text")
        if not text:
            for item in payload.get("output", []):
                for content in item.get("content", []):
                    if content.get("type") == "refusal":
                        raise RuntimeError(f"OpenAI refused content generation: {content.get('refusal')}")
                    if content.get("type") == "output_text":
                        text = content.get("text")
                        break
        if not text:
            raise RuntimeError("OpenAI response contained no structured output")
        return json.loads(text)


def rewrite_findings(
    lookup: ContentLookup,
    findings: list,
    provider: RewriteProvider,
) -> ContentLookup:
    values = deepcopy(lookup.values)
    for finding in findings:
        sku, field = _resolve_finding(values, finding)
        content = values.get(sku)
        if content is None:
            raise ValueError(f"Finding SKU is absent from content: {finding.sku}")
        if field == "product_name":
            content.product_name = provider.rewrite_text(content.product_name, finding.term, field)
            finding.rewritten_text = content.product_name
        elif field == "description":
            content.description = provider.rewrite_text(content.description, finding.term, field)
            finding.rewritten_text = content.description
        elif field.startswith("bullet_") and field[-1:].isdigit():
            index = int(field[-1]) - 1
            if index not in range(5):
                raise ValueError(f"Unsupported finding field: {finding.field}")
            content.bullets[index] = provider.rewrite_text(content.bullets[index], finding.term, field)
            finding.rewritten_text = content.bullets[index]
        else:
            raise ValueError(f"Unsupported finding field: {finding.field}")
        finding.sku = sku
        finding.field = field
    return ContentLookup(values)


def _resolve_finding(
    values: dict[str, GeneratedContent], finding: object
) -> tuple[str, str]:
    sku = str(getattr(finding, "sku", "") or "").strip().upper()
    field = _normalize_field(str(getattr(finding, "field", "") or ""))
    term = str(getattr(finding, "term", "") or "").strip().casefold()
    evidence = str(getattr(finding, "original_text", "") or "").casefold()

    candidates: list[tuple[str, str]] = []
    for candidate_sku, content in values.items():
        if sku and candidate_sku != sku:
            continue
        for candidate_field, text in _content_fields(content).items():
            if field and candidate_field != field:
                continue
            folded = text.casefold()
            if evidence and folded and folded in evidence:
                candidates.append((candidate_sku, candidate_field))
            elif term and term in folded:
                candidates.append((candidate_sku, candidate_field))
            elif sku and field:
                candidates.append((candidate_sku, candidate_field))

    unique = list(dict.fromkeys(candidates))
    if len(unique) == 1:
        return unique[0]
    if not unique:
        raise ValueError(
            "Cannot map ERP finding to a listing field. Add sku and field to scan_result.json."
        )
    raise ValueError(
        "ERP finding matches multiple listing fields. Add explicit sku and field before rewriting."
    )


def _normalize_field(field: str) -> str:
    aliases = {
        "title": "product_name",
        "name": "product_name",
        "product name": "product_name",
        "product_name": "product_name",
        "long description": "description",
        "description": "description",
    }
    normalized = field.strip().lower()
    if normalized in aliases:
        return aliases[normalized]
    if normalized.startswith("bullet_") and normalized[7:].isdigit():
        return normalized
    return normalized


def _content_fields(content: GeneratedContent) -> dict[str, str]:
    fields = {
        "product_name": content.product_name,
        "description": content.description,
    }
    fields.update({f"bullet_{index + 1}": text for index, text in enumerate(content.bullets[:5])})
    return fields
