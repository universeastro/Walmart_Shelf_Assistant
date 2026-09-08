from __future__ import annotations

import csv
import json
from dataclasses import asdict, dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from walmart_xlsx_automation.fingerprints import sha256_file
from walmart_xlsx_automation.models import ProductRecord, WorkflowState


@dataclass(slots=True)
class AuditLog:
    task_id: str
    state: WorkflowState = WorkflowState.IMPORTED
    created_at: str = field(default_factory=lambda: datetime.now(timezone.utc).isoformat())
    inputs: dict[str, dict[str, Any]] = field(default_factory=dict)
    outputs: dict[str, dict[str, Any]] = field(default_factory=dict)
    counts: dict[str, int] = field(default_factory=dict)
    events: list[dict[str, Any]] = field(default_factory=list)
    profile_id: str = ""

    @classmethod
    def load(cls, path: str | Path) -> "AuditLog":
        payload = json.loads(Path(path).read_text(encoding="utf-8"))
        return cls(
            task_id=payload["task_id"],
            profile_id=payload.get("profile_id", ""),
            state=WorkflowState(payload.get("state", WorkflowState.IMPORTED.value)),
            created_at=payload.get("created_at", datetime.now(timezone.utc).isoformat()),
            inputs=payload.get("inputs", {}),
            outputs=payload.get("outputs", {}),
            counts=payload.get("counts", {}),
            events=payload.get("events", []),
        )

    def add_input(self, name: str, path: str | Path) -> None:
        path = Path(path)
        self.inputs[name] = {"path": str(path.resolve()), "sha256": sha256_file(path)}

    def add_output(self, name: str, path: str | Path) -> None:
        path = Path(path)
        self.outputs[name] = {
            "path": str(path.resolve()), "sha256": sha256_file(path), "size": path.stat().st_size,
        }

    def event(self, event_type: str, **details: Any) -> None:
        self.events.append({
            "at": datetime.now(timezone.utc).isoformat(), "type": event_type, **details,
        })

    def save(self, path: str | Path) -> None:
        payload = asdict(self)
        payload["state"] = self.state.value
        Path(path).write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def write_preview_csv(path: str | Path, records: list[ProductRecord]) -> None:
    fields = [
        "source_row", "source_sku", "parent_sku", "custom_sku", "custom_parent_sku",
        "is_parent_placeholder", "content_complete", "status", "exclusion_reasons",
    ]
    with Path(path).open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=fields)
        writer.writeheader()
        for record in records:
            writer.writerow({
                "source_row": record.source_row,
                "source_sku": record.source_sku,
                "parent_sku": record.parent_sku,
                "custom_sku": record.custom_sku,
                "custom_parent_sku": record.custom_parent_sku,
                "is_parent_placeholder": record.is_parent_placeholder,
                "content_complete": record.content_complete,
                "status": record.status,
                "exclusion_reasons": ",".join(record.exclusion_reasons),
            })
